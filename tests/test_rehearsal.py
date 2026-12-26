import json
import shutil

import pytest

from test_aps import invoke
from test_narration import setup, write
import audience
from director import rehearsal_policy, sha
import rehearsal


@pytest.mark.parametrize('workflow,expected',[
    ({'mode':'create','scope':'complete'},'planned'),
    ({'mode':'refine','scope':'substantive'},'planned'),
    ({'mode':'update','scope':'substantive'},'planned'),
    ({'mode':'update','scope':'minor'},'skipped'),
    ({'mode':'decorate','scope':'complete'},'skipped'),
    ({'mode':'create','rehearsal':False},'skipped'),
])
def test_rehearsal_policy(workflow, expected, tmp_path):
    policy=rehearsal_policy(workflow)
    assert policy['status']==expected
    if expected=='skipped':
        plan=tmp_path/'director.json'
        write(plan,{'status':'ready_for_draft','rehearsal':policy})
        result=rehearsal.run(tmp_path,plan,'missing','missing','missing','out')
        assert result['status']=='skipped' and not (tmp_path/'out').exists()


@pytest.mark.skipif(not all(shutil.which(x) for x in ('ffmpeg','ffprobe','pdftoppm')) or
                    not any(shutil.which(x) for x in ('libreoffice','soffice')), reason='Requires media and slide render tools')
def test_bound_rehearsal_cache_and_blind_review(tmp_path, setup, monkeypatch):
    monkeypatch.setenv('APS_SPEECH_REVIEW_CACHE',str(tmp_path/'unprovisioned-review-model'))
    delivery,spec=setup
    rendered=tmp_path/'rendered'
    invoke('render','--deck',delivery/'presentation.pptx','--out',rendered,'--evidence')
    spec_file=tmp_path/'execution.json'
    plan=tmp_path/'director.json'
    write(plan,{'status':'ready_for_draft','rehearsal':rehearsal_policy(),'evidence_ledger':[{'id':'synthetic'}]})
    write(spec_file,spec)
    first=rehearsal.run(tmp_path,plan,delivery,spec_file,rendered,'draft')
    second=rehearsal.run(tmp_path,plan,delivery,spec_file,rendered,'repeat')
    assert first['reuse']=={'video_rendered':3,'audio_rendered':2}
    assert second['reuse']=={'video_reused':3,'audio_reused':2}
    record,timing=rehearsal.read_rehearsal(tmp_path/'draft')
    assert timing['events'][0]['slide']==1 and timing['captions'][-1]['segment']==1
    profile=tmp_path/'profile.json'
    write(profile,{'role':'cross-disciplinary','duration_minutes':1,'background':'Students','venue':'Local classroom',
                   'expected_answer':'KEEP OUT'})
    proofs=tmp_path/'observed.txt'
    proofs.write_text('Synthetic image probe observed frame order.',encoding='utf-8')
    capabilities=tmp_path/'capabilities.json'
    write(capabilities,{'context':'fixture','probes':{'frames':{'status':'verified','observed':'verified image',
                                  'evidence':proofs.name,'sha256':sha(proofs)}}})
    transcript=tmp_path/'transcript.json'
    write(transcript,{'source':'independent_audio_transcription','audio_sha256':record['files']['Narration.m4a'],
                       'method':'test fixture for transcript schema',
                       'cues':[{'start_seconds':0,'end_seconds':.2,'text':'Observed opening.'}]})
    result=audience.packet(tmp_path,rendered,profile,'review',delivery/'presenter.json',playback='draft',
                           capabilities=capabilities,transcript=transcript,targets=[1])
    assert result['modality']==rehearsal.TRANSCRIPT
    packet=tmp_path/'review/audience.json'
    p=json.loads(packet.read_text())
    assert len(p['slides'])==1 and 'KEEP OUT' not in packet.read_text()
    spec['presenter_sha256']='0'*64
    write(spec_file,spec)
    with pytest.raises(ValueError,match='different script or PowerPoint'):
        rehearsal.run(tmp_path,plan,delivery,spec_file,rendered,'stale')
    spec['presenter_sha256']=sha(delivery/'presenter.json')
    spec['voice']['provider']='remote-tts'
    write(spec_file,spec)
    with pytest.raises(ValueError,match='limited to a local voice'):
        rehearsal.run(tmp_path,plan,delivery,spec_file,rendered,'remote')
    feedback={'reviewed_rehearsal':{'packet_sha256':sha(packet),'rehearsal_sha256':p['experience']['rehearsal_sha256'],
                'modality':rehearsal.DIRECT,'reviewer_context':'fixture'}}
    bindings={'packet':packet,'rehearsal':'draft/Rehearsal.json'}
    with pytest.raises(ValueError,match='Claimed reviewer modality'):
        audience.review_evidence(tmp_path,bindings,feedback,delivery/'presenter.json')
    feedback['reviewed_rehearsal'].update(modality=rehearsal.TRANSCRIPT,
        consumed=list(p['experience']['files']))
    audience.review_evidence(tmp_path,bindings,feedback,delivery/'presenter.json')
    (tmp_path/'draft/playback/Narration-Timing.json').write_text('{}',encoding='utf-8')
    with pytest.raises(ValueError,match='Stale rehearsal artifact'):
        audience.review_evidence(tmp_path,bindings,feedback,delivery/'presenter.json')


def test_timestamp_connected_to_real_slide():
    timing={'fps':25,'duration_seconds':2,'events':[{'slide':1,'state':1,'segment':1,'start_frame':0,'end_frame':25}]}
    issue={'slide':1,'state':1,'component':'pointer','start_seconds':.2,'end_seconds':.9}
    audience.validate_issue(issue,timing)
    with pytest.raises(ValueError,match='timestamp does not match'):
        audience.validate_issue({**issue,'state':2},timing)


def test_segment_cache_invalidates_edit_and_corruption(tmp_path):
    from rehearsal_cache import SegmentCache
    if not shutil.which('ffmpeg'):
        pytest.skip('Requires FFmpeg')
    cache=SegmentCache(tmp_path/'cache')
    result=tmp_path/'target'
    cache.materialize('audio',{'text':'draft'},result,lambda p:p.write_bytes(b'draft'))
    cache.materialize('audio',{'text':'revised'},result,lambda p:p.write_bytes(b'revised'))
    assert result.read_bytes()==b'revised' and cache.counts['audio_rendered']==2
    for data in (tmp_path/'cache').glob('*/segment'):
        data.write_bytes(b'broken')
    cache.materialize('audio',{'text':'draft'},result,lambda p:p.write_bytes(b'draft'))
    assert result.read_bytes()==b'draft' and cache.counts['audio_reused']==0


@pytest.mark.skipif(not shutil.which('pdftoppm') or not any(shutil.which(x) for x in ('libreoffice','soffice')),
                    reason='Requires local slide render tools')
def test_render_reuse_requires_identical_visible_package(tmp_path, setup):
    import presenter
    from pptx import Presentation

    delivery,_=setup
    previous=delivery/'presentation.pptx'
    bundled=tmp_path/'rendered'
    invoke('render','--deck',previous,'--out',bundled,'--evidence')
    source=tmp_path/'source.pptx'
    spec={'deck_sha256':sha(source),'brief':{'language':'en-US','audience':'Students','expertise':'Mixed',
          'speaking_style':'Direct','duration_minutes':1},'slides':[
            {'slide':1,'title':'Introduction','segments':[{'speech':'The revised opening.','purpose':'opening'}]},
            {'slide':2,'title':'Closing','segments':[{'speech':'The closing is revised.','purpose':'closing'}]}]}
    revised=tmp_path/'revised'
    presenter.export(source,spec,revised)
    rebound=tmp_path/'rebound'
    assert rehearsal.reuse_render(previous,revised/'presentation.pptx',bundled,rebound)['slides']==2
    assert sha(bundled/'slide-1.png')==sha(rebound/'slide-1.png')
    deck=Presentation(revised/'presentation.pptx')
    deck.slides[0].shapes.title.text='Changed visible result'
    modified=tmp_path/'modified.pptx'
    deck.save(modified)
    with pytest.raises(ValueError,match='visible PowerPoint package part changed'):
        rehearsal.reuse_render(previous,modified,bundled,tmp_path/'bad-rebind')
