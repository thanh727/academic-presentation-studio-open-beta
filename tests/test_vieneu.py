from pathlib import Path
import sys

import pytest

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'plugins/academic-presentation-studio/tools'))
from narration import resolve_voice
import speech_backend
import speech_engine
from speech_review import Review
import speech_vieneu
from test_speech_review import APPROVED, Decoder, row, signal


def test_owner_default_for_vietnamese_only():
    assert resolve_voice({}, {'language':'vi-VN'})=={'provider':'aps-sse','backend':'vieneu',
        'name':'truc_ly','language':'vi-VN','track_language':'vie'}
    kab={'provider':'aps-sse','backend':'kokoro','name':'diem_trinh','language':'vi-VN','track_language':'vie'}
    assert resolve_voice({'voice':kab},{'language':'vi-VN'})==kab
    assert resolve_voice({'voice':{'backend':'vieneu'}},{'language':'vi-VN'})['name']=='truc_ly'
    eng={'provider':'aps-sse','backend':'korva','name':'khanh_vy','language':'en-US','track_language':'eng'}
    assert resolve_voice({'voice':eng},{'language':'en-US'})==eng
    with pytest.raises(ValueError,match='execution profile'):
        resolve_voice({}, {'language':'en-US'})
    with pytest.raises(ValueError,match='native speaking rate'):
        resolve_voice({'voice':{'backend':'vieneu','speed':1.2}}, {'language':'vi-VN'})


def test_vieneu_manifest_discloses_pinned_resources(tmp_path,monkeypatch):
    monkeypatch.setattr(speech_vieneu,'validate_platform',lambda:None)
    resources=speech_backend.download_terms('vieneu')
    assert resources['model_and_voice_download_bytes']>292_000_000
    assert resources['license']=='Apache-2.0'
    assert not (tmp_path/'cache').exists()
    with pytest.raises(ValueError,match='requires approval'):
        speech_backend.provision(tmp_path/'cache','vieneu')
    assert not (tmp_path/'cache').exists()


def test_vieneu_reviewer_keeps_pcm_on_asr_disagreement_alone():
    pcm=signal()
    decoder=Decoder(lambda _:row(APPROVED.replace('forty two','thirty two')))
    assessment=Review(decoder,acoustic_required_for_retakes=True)
    unit={'id':'1.1.1','text':APPROVED,'language':'en'}
    def unwanted(*_):
        pytest.fail('A recognition discrepancy alone is not a reason to record the sentence again.')
    assert assessment.unit(unit,pcm,unwanted)==pcm
    receipt=assessment.receipt()
    assert receipt['units'][0]['attempts']==[]
    assert receipt['units'][0]['optimization_stop']=='retained_without_corroborating_acoustic_evidence'
    assert receipt['outcome']=='CORRECTION_REQUIRED'


def test_vieneu_reviewer_rechecks_measured_gap_after_repair():
    pcm=signal(1)+bytes(4*48000)+signal(1)
    decoder=Decoder(lambda _:row(APPROVED))
    assessment=Review(decoder,acoustic_required_for_retakes=True)
    unit={'id':'1.1.1','text':APPROVED,'language':'en'}
    fixed=assessment.unit(unit,pcm,lambda *_:pytest.fail('Safe acoustic repair must run first.'))
    assert len(fixed)<len(pcm)
    assert assessment.records[0]['attempts'][0]['accepted']
    assert decoder.seen[-1][0]==fixed


def test_vieneu_prefetch_cache_misses_and_retake_keep_speaker(tmp_path,monkeypatch):
    from rehearsal_cache import SegmentCache
    cache=SegmentCache(tmp_path/'cache')
    a,b=({'id':key,'text':key} for key in ('first','second'))
    session=object.__new__(speech_engine.Session)
    session.identity={'configuration':speech_vieneu.APPROVED}
    session.initial_clips=None
    session.units={'x':[a,b]}
    session.voice={}
    session.folder=session.python=session.scratch=tmp_path
    cache.materialize('audio',session.audio_fields(a,None),tmp_path/'a.pcm',lambda p:p.write_bytes(b'existing'))
    generated=[]
    def batch(folder,python,units,scratch,*,seed=32158):
        generated.append(([u['id'] for u in units],seed))
        return {u['id']:(b'new',{'speaker':'truc_ly'}) for u in units},1.0
    monkeypatch.setattr(speech_vieneu,'batch',batch)
    assert session.vieneu_audio(b,cache,None)[1]['speaker']=='truc_ly'
    assert session.vieneu_audio(b,cache,(1,'regenerate'))[1]['speaker']=='truc_ly'
    assert generated==[(['second'],32158),(['second'],32159)]
