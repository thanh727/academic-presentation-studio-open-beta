"""Focused evidence, gate and cache regressions for APS speech review."""
from array import array
import json
import math
from pathlib import Path
import sys

import pytest

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'plugins/academic-presentation-studio/tools'))
import speech_review as review
from rehearsal_cache import SegmentCache

RATE=48_000
APPROVED='The observed fraction was forty two percent last week.'


def signal(seconds=2.4, frequency=240):
    return array('h',(int(3000*math.sin(i*math.tau*frequency/RATE))
                      for i in range(round(seconds*RATE)))).tobytes()


def row(text, confidence=.94):
    return [{'text':text,'start':0,'end':2.4,'confidence':confidence}]


class Decoder:
    unavailable_reason=None

    def __init__(self, hypothesis):
        self.hypothesis=hypothesis
        self.seen=[]

    def decode(self, pcm, language):
        self.seen.append((pcm,language))
        return self.hypothesis(pcm)


def unit(name='1.1.1'):
    return {'id':name,'language':'en','text':APPROVED}


@pytest.mark.parametrize(('locale','phrase','numbers'),[
    ('vi','âm không phẩy không năm phần trăm trên bốn mươi hai mẫu',['-0.05%','42']),
    ('en','negative .05 percent out of forty two samples',['-0.05%','42']),
    ('en','plus twelve point zero to minus thirteen point five',['+12.0','-13.5']),
    ('vi','bốn mươi bốn trên một trăm linh bảy',['44/','107']),
    ('vi','một trên biểu đồ',['1']),
])
def test_signed_decimal_percent_and_denominator(locale,phrase,numbers):
    assert review.numeric(review.canonical(phrase,locale))==numbers


def test_findings_distinguish_signal_and_asr_uncertainty():
    source='In this population there were thirty seven out of ninety two accepted samples.'
    pcm=signal()
    conflicts=review.compare(pcm,source,'en',row('In this population there were 38 out of 92 accepted samples.'))
    finding=next(f for f in conflicts['findings'] if f['issue']=='numeric_reading_disagreement')
    assert finding['status']=='SUSPECTED' and finding['severity']=='critical'
    missing=review.compare(pcm,source,'en',row('In this population there were 37 out of 92.'))
    assert any(f['issue']=='possible_truncated_speech' for f in missing['findings'])
    cut=review.compare(bytes(2*RATE),source,'en',None)
    assert [(f['issue'],f['status']) for f in cut['findings']]==[
        ('missing_or_silent_audio','VERIFIED'),('speech_content_unobserved','NOT_ASSESSABLE')]


def test_correction_keeps_only_independently_better_pcm_and_preserves_expected_text():
    initial=signal(frequency=180)
    failed=signal(frequency=240)
    fixed=signal(frequency=290)
    decoder=Decoder(lambda clip:row(APPROVED if clip==fixed else APPROVED.replace('forty two','thirty two')))
    assessment=review.Review(decoder)
    calls=[]
    def retake(attempt, action):
        calls.append((attempt,action))
        return [failed,fixed][attempt-1]
    assert assessment.unit(unit(),initial,retake)==fixed
    assert [i for i,_ in calls]==[1,2]
    subject=assessment.receipt()['units'][0]
    assert [a['accepted'] for a in subject['attempts']]==[False,True]
    assert subject['expected_text']==APPROVED
    assert subject['initial']['findings'][0]['verification_after_correction']=='not_reobserved'
    assert assessment.receipt()['outcome']=='AUTOMATED_QA_PASSED'
    assert assessment.receipt()['subjective_status']=='NOT_ASSESSABLE'
    assert [pcm for pcm,_ in decoder.seen]==[initial,failed,fixed]
    assert assessment.unit(unit('2.1.1'),fixed,retake)==fixed
    assert len(calls)==2


def test_unresolved_error_and_unavailable_content_are_reported():
    pcm=signal()
    assessment=review.Review(Decoder(lambda _:row(APPROVED.replace('forty two','thirty two'))))
    assert assessment.unit(unit(),pcm,lambda *args:pcm)==pcm
    assert assessment.receipt()['outcome']=='CORRECTION_REQUIRED'
    assert len(assessment.records[0]['attempts'])==review.MAX_RETAKES
    pcm_only=review.Review(Decoder(lambda _:None))
    pcm_only.unit(unit(),pcm)
    assert pcm_only.receipt()['outcome']=='PARTIALLY_VERIFIED'
    with pytest.raises(ValueError,match='unusable audio'):
        pcm_only.unit(unit(),bytes(RATE),lambda *_:bytes(RATE))
    assert pcm_only.receipt()['outcome']=='CRITICAL_DEFECT_UNRESOLVED'


def test_trim_reassesses_actual_audio_without_rewriting_scientific_content():
    PCM=signal(1.1)+bytes(4*RATE)+signal(1.1)
    decoder=Decoder(lambda _:row(APPROVED))
    assessment=review.Review(decoder)
    def unexpected_synthesis(*_):
        pytest.fail('A safe silence trim requires no regeneration.')
    revised=assessment.unit(unit(),PCM,unexpected_synthesis)
    assert len(revised)<len(PCM)
    assert decoder.seen==[(PCM,'en'),(revised,'en')]
    assert assessment.records[0]['attempts'][0]['accepted']
    assert assessment.records[0]['attempts'][0]['action']=='trim_quiet_intervals'


def test_transcript_cache_keys_actual_pcm_and_language(tmp_path,monkeypatch):
    model=tmp_path/'model'
    work=tmp_path/'work'
    work.mkdir()
    monkeypatch.setattr(review.speech_asr,'details',lambda p:{'ready':True})
    monkeypatch.setattr(review.speech_asr,'verified_model',lambda p:None)
    cache=SegmentCache(tmp_path/'cache')
    class Writer:
        def write(self, data):
            self.payload=json.loads(data)
        def flush(self):
            pass
    decoder=review.LocalASR(model,work,cache)
    writer=Writer()
    decoder.process=type('Process',(),{'stdin':writer})()
    response=lambda:{'segments':row(writer.payload['language'])}
    monkeypatch.setattr(decoder,'receive',response)
    first,changed=signal(),signal(frequency=365)
    assert decoder.decode(first,'en')==decoder.decode(first,'en')
    assert decoder.decode(first,'vi')==row('vi')
    assert decoder.decode(changed,'en')==row('en')
    assert cache.counts['asr_reused']==1 and cache.counts['asr_rendered']==3
