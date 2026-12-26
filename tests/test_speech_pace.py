import shutil
from pathlib import Path
import sys

import numpy as np
import pytest

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'plugins/academic-presentation-studio/tools'))
import speech_pace
from narration import resolve_voice
from rehearsal_cache import SegmentCache


def test_context_uses_slower_scientific_delivery():
    voice=resolve_voice({}, {'language':'vi-VN'})
    simple={'text':'Xin chào các anh chị.', 'prosody':{'purpose':'opening'}, 'spans':[]}
    result={'text':'Có hai nhóm được so sánh.', 'prosody':{'purpose':'opening'}, 'spans':[]}
    chart={**simple,'prosody':{'purpose':'figure'}}
    assert speech_pace.planned(voice,simple)['rate']==.80
    assert speech_pace.planned(voice,result)['rate']==.80
    assert speech_pace.planned(voice,chart)['rate']==.80
    assert speech_pace.planned({**voice,'pace':1.0},chart)['rate']==1.0
    assert speech_pace.planned({'backend':'korva'},chart) is None
    with pytest.raises(ValueError,match='delivery pace'):
        resolve_voice({'voice':{'pace':.6}},{'language':'vi-VN'})


@pytest.mark.skipif(not shutil.which('ffmpeg'),reason='Requires FFmpeg for PCM stretching')
def test_pitch_and_cache_follow_pace_without_rewriting_source(tmp_path):
    time=np.arange(3*48_000)/48_000
    source=(np.sin(2*np.pi*191*time)*1400).astype('<i2').tobytes()
    cache=SegmentCache(tmp_path/'cache')
    native=speech_pace.stretch(source,1.0,tmp_path,cache)
    assert source==native
    slow=speech_pace.stretch(source,.85,tmp_path,cache)
    fast=speech_pace.stretch(source,.90,tmp_path,cache)
    assert slow==speech_pace.stretch(source,.85,tmp_path,cache)
    assert cache.counts['pace_rendered']==2 and cache.counts['pace_reused']==1
    for pace,pcm in ((.85,slow),(.90,fast)):
        observed=np.frombuffer(pcm,dtype='<i2')
        assert abs(len(observed)/48_000-3/pace)<.06
        freq=np.fft.rfftfreq(len(observed),1/48_000)
        peak=freq[np.argmax(np.abs(np.fft.rfft(observed)))]
        assert abs(peak-191)<1


def test_overlays_intersect_native_units_and_remap_to_delivered_frames():
    assert speech_pace.overlay_interval(40,70,0,50,59)==(47,59)
    assert speech_pace.overlay_interval(40,70,50,60,70)==(0,23)
    assert speech_pace.overlay_interval(8,10,50,60,70) is None


def test_short_atempo_tail_allows_two_frames_but_rejects_truncation(tmp_path, monkeypatch):
    original = bytes(2 * 61_440)
    output_samples = 74_833
    def measured_output(*args):
        Path(args[-1]).write_bytes(bytes(2 * output_samples))
    monkeypatch.setattr(speech_pace.media, 'ffmpeg', measured_output)
    assert len(speech_pace.stretch(original, .8, tmp_path)) == 2 * 74_833
    output_samples = 69_000
    with pytest.raises(ValueError, match='Measured output duration'):
        speech_pace.stretch(original, .8, tmp_path)
