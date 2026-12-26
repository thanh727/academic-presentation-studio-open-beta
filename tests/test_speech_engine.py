import json
from hashlib import sha256
from pathlib import Path
import shutil
import subprocess
import sys

import pytest

from test_narration import setup, write
import narration
import speech_backend
import speech_engine
import speech_language as language


def test_context_aware_do_and_original_offsets():
    text='Bệnh do vi khuẩn gây ra. Câu “What do the data show?” là tiếng Anh.'
    units=language.plan(text,'vi-VN',language.lexical_files())
    terms=[s for u in units for s in u['spans'] if s['raw']=='do']
    assert [s['language'] for s in terms]==['vi','en']
    assert terms[0]['entry']['backends']['kokoro_ipa']=='zˈɔ'
    assert 'kokoro_ipa' not in terms[1]['entry'].get('backends',{})
    assert all(u['text']==text[u['start']:u['end']] for u in units)


def test_semantic_units_keep_scientific_terms_and_expressions():
    text=('Streptococcus suis là tên minh họa ở nồng độ 0.5 μg/mL; '
          'câu này chỉ minh họa cách đọc 10⁵ CFU/mL. ')*4
    units=language.plan(text,'vi-VN',language.lexical_files())
    assert len(units)==4
    for unit in units:
        assert unit['text'].startswith('Streptococcus suis')
        assert any(s.get('unit')=='μg/mL' for s in unit['spans'])
        assert any(s.get('value')=='10' and s.get('exponent')=='5' for s in unit['spans'])


def test_signed_values_precision_ratios_and_ambiguity():
    text='AUC = 0.93. p = 0.001. Khoảng −0,25–+0,40. n = 1,725. 27/62. 95%.'
    entries=language.lexical_files()
    for rule in ({},{'1,725':'1724'}):
        with pytest.raises(ValueError,match='Ambiguous number'):
            language.plan(text,'vi-VN',entries,rule)
    units=language.plan(text,'vi-VN',entries,{'1,725':'1725'})
    assert [s['value'] for u in units for s in u['spans'] if s['kind']=='number']==[
        '0.93','0.001','-0.25','+0.40','1725','27','62','95']
    assert 'âm không phẩy hai năm đến dương không phẩy bốn không' in language.synthesis_text(units[2],'korva')


def test_lexicon_exact_match_and_numeric_override_denied():
    user={'schema':1,'entries':[{'term':'do','language':'vi','context':'vi','pronunciation':'do',
              'backends':{'kokoro_ipa':'jˈɔ'},'version':'personal-1','source':'owner','status':'approved'}]}
    spans=language.unit_plan('do doanh nghiệp dùng mô phỏng','vi',language.lexical_files(user),{})
    assert [r['raw'] for r in spans if r['kind']=='term']==['do']
    assert spans[0]['entry']['backends']['kokoro_ipa']=='jˈɔ'
    for term in ('37','mg/L','hai mươi bảy'):
        user['entries'][0]['term']=term
        with pytest.raises(ValueError,match='cannot replace'):
            language.lexical_files(user)


def test_model_checksum_rejects_changed_assets(tmp_path):
    path=tmp_path/'demo.bin'
    source=b'synthetic model bytes'
    spec={'files':{'demo.bin':{'size':len(source),'sha256':sha256(source).hexdigest()}}}
    with pytest.raises(ValueError,match='Missing or incomplete'):
        speech_backend.check_files(tmp_path,spec)
    path.write_bytes(source)
    assert speech_backend.check_files(tmp_path,spec)
    path.write_bytes(b'x'*len(source))
    with pytest.raises(ValueError,match='fingerprint'):
        speech_backend.check_files(tmp_path,spec)


def test_offline_guard_and_no_legacy_runtime_import(tmp_path):
    tools=Path(speech_backend.__file__).parent
    result=subprocess.run([sys.executable,'-c',
        'import sys,socket; import speech_backend; speech_backend.synthesis_guard(); '
        'assert not any("test2speak" in k.lower() for k in sys.modules); socket.socket()'],
        env={'PYTHONPATH':str(tools),'PATH':'/usr/bin:/bin'},cwd=tmp_path,capture_output=True,text=True)
    assert result.returncode and 'network and subprocess disabled' in result.stderr


def test_validate_unsupported_language_online_or_cloning():
    voice={'backend':'kokoro','provider':'aps-sse','name':'diem_trinh','language':'vi-VN','track_language':'vie'}
    speech_engine.validate(voice)
    with pytest.raises(ValueError,match='script language'):
        speech_engine.validate(dict(voice,language='en-US'))
    for flag in ('allow_network','voice_clone','reference_audio'):
        with pytest.raises(ValueError,match='offline'):
            speech_engine.validate(dict(voice,**{flag:True}))


def test_qc_refuses_silent_audio_and_unmeasured_phrase():
    with pytest.raises(ValueError,match='silent'):
        speech_engine.technical_qc(bytes(48_000))
    unit={'text':' This is the start of the measured sentence.'}
    assert speech_engine.phrase_for_unit(unit,'This is the start')
    assert not speech_engine.phrase_for_unit(unit,'the measured sentence')


@pytest.mark.skipif(not all(shutil.which(x) for x in ('ffmpeg','ffprobe')),reason='Requires local media tools')
def test_synthesis_receipt_and_targeted_cache_invalidation(tmp_path, setup, monkeypatch):
    monkeypatch.setenv('APS_SPEECH_REVIEW_CACHE',str(tmp_path/'unprovisioned-review-model'))
    delivery,legacy=setup
    spec=dict(legacy,voice={'provider':'aps-sse','name':'khanh_vy','backend':'korva',
                          'language':'en-US','track_language':'eng'})
    path=tmp_path/'spec.json'
    write(path,spec)
    monkeypatch.setattr(speech_backend,'locate',lambda cache,key:
                       (tmp_path,speech_backend.specification(key),{'synthetic':'fixture'}))
    monkeypatch.setattr(speech_backend,'check_files',lambda folder,spec:{})
    monkeypatch.setenv('APS_SSE_PYTHON',sys.executable)
    engine_log=[]
    class Input:
        def write(self,value):
            self.request=json.loads(value)
        def flush(self):
            pass
        def close(self):
            pass
    class Output:
        def close(self):
            pass
    class Worker:
        stdin=Input()
        stdout=Output()
        def wait(self,timeout):
            return 0
    def start(session):
        session.process=Worker()
        session.status={'status':'ready'}
    def receive(session):
        request=session.process.stdin.request
        shutil.copyfile(tmp_path/'test-signal.wav',request['output'])
        engine_log.append(request['unit']['id'])
        return {'status':'ok'}
    monkeypatch.setattr(speech_engine.Session,'start',start)
    monkeypatch.setattr(speech_engine.Session,'receive',receive)
    first=tmp_path/'first'
    narration.export(delivery,path,first,audio_only=True)
    assert engine_log==['1.1.1','2.1.1']
    qa=json.loads((first/'Speech-QA.json').read_text())
    assert qa['pronunciation']=='owner_listening_pending'
    spec['voice']['regenerate']={'2.1.1':'owner-request-1'}
    write(path,spec)
    second=tmp_path/'second'
    narration.export(delivery,path,second,audio_only=True)
    assert engine_log==['1.1.1','2.1.1','2.1.1']
    timing=json.loads((second/'Narration-Timing.json').read_text())
    assert timing['reuse']=={'audio_reused':1,'audio_rendered':1}
    assert [c['text'] for c in timing['captions']]==['Open the simulated example.','The synthetic demonstration is complete.']
    (second/'Synthesis-Script.json').write_text('{}')
    with pytest.raises(ValueError,match='fingerprint'):
        narration.verify(second)


def test_first_use_discloses_download_and_leaves_cache_untouched(tmp_path):
    cache=tmp_path/'unprovisioned'
    with pytest.raises(ValueError,match='model_download_bytes') as error:
        speech_backend.provision(cache,'korva')
    message=str(error.value)
    assert 'Apache-2.0' in message and 'recommended_memory' in message and 'requires approval' in message
    assert not cache.exists()
