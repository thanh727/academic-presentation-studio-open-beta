"""APS-019 acceptance scenarios. All study inputs and SEB fixtures are synthetic."""
import json
import math
import os
from pathlib import Path
import struct
import wave
import shutil
from zipfile import ZipFile

from pptx import Presentation
from pptx.util import Inches
import pytest

from test_aps import invoke
from test_narration import write
import director
import narration
import presenter
import pursuit
import rehearsal
import refinement


def route(root, mode='create', *, expert=False, missing=False, practice=False, edrp=False, **options):
    (root/'request.txt').write_text('Explain the synthetic counts at a local methods seminar.')
    (root/'counts.csv').write_text('group,observed,total\nA,6,10\nB,8,10\n')
    observations = {
        'purpose':'Explain observed group fractions and the limitation of the sample',
        'audience':'Methods learners','duration_minutes':1,'slide_language':'en-US',
        'branding':'free',
    }
    if missing:
        del observations['duration_minutes']
    brief={'mode':mode,'observations':[{'field':k,'value':v,'source':'request','confidence':'explicit'}
                                       for k,v in observations.items()]}
    if missing:
        brief['required_fields']=['duration_minutes']
    write(root/'brief.json',brief)
    full = mode in ('create','refine')
    spec={'original_request':'request.txt','brief_context':'brief.json','sources':['counts.csv'],
          'objective':observations['purpose'],'rehearsal':practice,
          'deliverables':{'powerpoint':'delivery' if full else 'slides','pdf':'projection'}, **options}
    if full:
        spec['deliverables']['presenter_script']='delivery'
    if expert:
        spec['external']={'seb':{'job':'Synthetic-SEB-fixture','authorization':'Offline acceptance fixture only'}}
    current = pursuit.start(root,'goal',spec)
    if not edrp:
        # Native media and briefing fixtures also exercise legacy checkpoint compatibility.
        import json
        path = root/'goal'/'Goal.json'
        if not path.exists():
            path = root/'goal'/'state.json'
        state = json.loads(path.read_text())
        state.pop('edrp_journal')
        path.write_text(json.dumps(state))
    return current


def advance(root, action, **event):
    current = pursuit.status(root,'goal')
    return pursuit.advance(root,'goal',{'revision':current['revision'],'action':action,**event})


def claim(root, stage):
    return advance(root,'claim',stage=stage,host='acceptance-driver')['stages'][stage]['lease']['token']


def checkpoint(root, stage, lease, evidence, artifacts, *, passed=True, reason='Checked against the synthetic source.'):
    state = pursuit.status(root,'goal')
    gates={item:{'outcome':'pass' if passed else 'fail','evidence':[str(evidence)],'reason':reason}
           for item in state['stages'][stage]['checks']}
    return advance(root,'checkpoint',stage=stage,lease=lease,gates=gates,
                   artifacts={key:str(path) for key,path in artifacts.items()})


def record(root, stage, evidence, **artifacts):
    return checkpoint(root,stage,claim(root,stage),evidence,artifacts or {'receipt':evidence})


def deck(root, name='draft.pptx', wrong=False):
    path = root/name
    file = Presentation()
    file.slide_width,file.slide_height=Inches(13.333),Inches(7.5)
    contents = (('Observed group fractions','A: 6/10 observations. B: 8/10 observations.'),
                ('What the sample shows','A is lower in this synthetic sample.'))
    for title,body in contents:
        slide = file.slides.add_slide(file.slide_layouts[5])
        slide.shapes.title.text = title
        box=slide.shapes.add_textbox(Inches(1.2),Inches(2.2),Inches(9.5),Inches(.8))
        box.text = body.replace('8/10','8/12') if wrong else body
        for paragraph in box.text_frame.paragraphs:
            from pptx.util import Pt
            paragraph.font.size=Pt(25)
        slide.notes_slide.notes_text_frame.text='Synthetic acceptance demonstration.'
    file.save(path)
    return path


def evidence_plan(root, source, mode, practice):
    record(root,'evidence','counts.csv')
    state=pursuit.status(root,'goal')
    context={'briefing':state['brief']['path'],'workflow':{'mode':mode,'scope':'complete','rehearsal':practice},
             'claims':[{'id':'counts','text':'A has 6/10 and B 8/10 observations in the synthetic fixture.',
                        'kind':'existing_result','source':'counts.csv','locator':'Rows A and B'}],
             'slides':[{'id':'observed','title':'Observed group fractions','purpose':'result','claims':['counts']},
                       {'id':'scope','title':'What the sample shows','purpose':'summary'}],
             'evidence_selection':[{'claim':'counts','placement':'essential','reason':'Central comparison'}]}
    plan=director.plan(context,root,root/'no-remote-catalog')
    assert plan['status']=='ready_for_draft'
    write(root/'plan.json',plan)
    record(root,'plan','plan.json')
    if source:
        record(root,'slides','counts.csv',deck=source.name)


def script(root, source, mode, *, reviewed=False):
    phrase='Group A has six of ten observations; group B has eight of ten.'
    if reviewed:
        phrase='In group A, six of ten observations met the example criterion. In group B, eight of ten did.'
    data={'deck_sha256':director.sha(source),'brief':{'language':'en-US','audience':'Methods learners',
            'expertise':'foundational','speaking_style':'Plain','duration_minutes':1,
            'mode':'create' if mode=='create' else 'refine','context_plan_sha256':director.sha(root/'plan.json')},
          'slides':[{'slide':1,'title':'Observed group fractions','segments':[{'speech':phrase,'purpose':'opening'}]},
                    {'slide':2,'title':'What the sample shows','segments':[{'speech':'These two samples only support a descriptive comparison.',
                                                                          'purpose':'closing'}]}]}
    path=root/('Synthetic-SEB-fixture/Presenter-Script-revised.json' if reviewed else 'draft-script.json')
    write(path,data)
    if not reviewed:
        record(root,'script',path.name,script_input=path.name)
    return path


def projection(root, source, directory='render'):
    invoke('render','--deck',source,'--out',root/directory,'--evidence')
    manifest=root/directory/'render-manifest.json'
    return record(root,'projection',manifest,render_manifest=manifest,pdf=root/directory/'preview.pdf')


def finalize(root, source, spec, *, practice=False, review=True):
    delivery=root/'delivery'
    presenter.export(source,json.loads(spec.read_text()),delivery)
    record(root,'delivery',delivery/'presenter.json',presenter_manifest=delivery/'presenter.json',
           powerpoint=delivery/'presentation.pptx',presenter_script=delivery/'Presenter-Script.md')
    if pursuit.status(root,'goal')['stages']['projection']['status']!='passed':
        projection(root,source)
    if practice:
        rehearsal.reuse_render(source,delivery/'presentation.pptx',root/'render',root/'rehearsal-render')
        clips={}
        recorded=os.environ.get('APS019_TEST_SPEECH')
        if not recorded:
            tone=root/'synthetic-timing-fixture.wav'
            with wave.open(str(tone),'wb') as fixture:
                fixture.setparams((1,2,48000,0,'NONE',''))
                fixture.writeframes(b''.join(struct.pack('<h',int(4000*math.sin(i/48000*440*math.tau)))
                                             for i in range(24000)))
        for slide in json.loads(spec.read_text())['slides']:
            index=slide['slide']
            text=slide['segments'][0]['speech']
            if recorded:
                tone=root/f'local-fixture-{index}.aiff'
                shutil.copyfile(Path(recorded)/f'clip-{index}.aiff',tone)
            clips[f'{index}.1.1']={'path':tone.name,'sha256':director.sha(tone),'text_sha256':narration.text_hash(text)}
        execution={'presenter_sha256':director.sha(delivery/'presenter.json'),
                   'deck_sha256':director.sha(delivery/'presentation.pptx'),
                   'voice':{'provider':'recorded','name':'Synthetic acceptance fixture','language':'en-US',
                            'track_language':'eng','clips':clips}}
        write(root/'execution.json',execution)
        result=rehearsal.run(root,'plan.json','delivery','execution.json','rehearsal-render','rehearsal')
        assert 0 < result['duration_seconds'] < 60
        record(root,'rehearsal','rehearsal/playback/Narration-Timing.json',rehearsal_record='rehearsal/Rehearsal.json')
    if review:
        rendered=(root/'render/preview.pdf')
        final=Presentation(delivery/'presentation.pptx')
        assert '6/10' in final.slides[0].shapes[1].text and '8/10' in final.slides[0].shapes[1].text
        assert 'descriptive comparison' in final.slides[1].notes_slide.notes_text_frame.text
        assert len(final.slides)==2 and rendered.stat().st_size>1000
        record(root,'review',delivery/'presenter.json')
    return advance(root,'finish',outcome='COMPLETED',reason='Reviewed the exact deck, script and requested preview.')


def test_a_fully_specified_to_actual_handoff(tmp_path, monkeypatch):
    monkeypatch.setenv('APS_SPEECH_REVIEW_CACHE',str(tmp_path/'no-asr-download'))
    result=route(tmp_path,practice=True)
    assert result['next_action']=='claim' and not result['brief_questions']
    source=deck(tmp_path)
    evidence_plan(tmp_path,source,'create',True)
    target=finalize(tmp_path,source,script(tmp_path,source,'create'),practice=True)
    assert target['handoff_valid'] and target['owner_interruptions']==0
    assert set(target['handoff']['deliverables'])=={'powerpoint','presenter_script','pdf'}
    assert target['handoff']['owner_acceptance']=='not_requested'


def test_b_one_initial_question_then_delivery(tmp_path):
    state=route(tmp_path,missing=True)
    assert state['next_action']=='consolidate_brief'
    assert [item['field'] for item in state['brief_questions']]==['duration_minutes']
    advance(tmp_path,'interrupt',reason='Consolidated briefing: confirmed event duration.')
    with pytest.raises(ValueError,match='existing request'):
        advance(tmp_path,'interrupt',reason='Repeat the same question in different words.')
    brief=json.loads((tmp_path/'brief.json').read_text())
    brief['observations'].append({'field':'duration_minutes','value':1,'source':'request','confidence':'explicit'})
    write(tmp_path/'answered.json',brief)
    assert advance(tmp_path,'brief',context='answered.json')['next_action']=='claim'
    source=deck(tmp_path)
    evidence_plan(tmp_path,source,'create',False)
    final=finalize(tmp_path,source,script(tmp_path,source,'create'))
    assert final['handoff_valid'] and final['owner_interruptions']==1


def replace_in_deck(root, source, before, after, name):
    draft=Presentation(source)
    page=draft.slides[0]
    specification={'deck_sha256':director.sha(source),'edits':[{'slide_id':page.slide_id,'target':'text',
                         'shape_id':page.shapes[1].shape_id,'before':before,'after':after}]}
    target=root/name
    refinement.refine(source,specification,target)
    return target


def test_c_f_substantive_refine_corrects_detected_material_defect(tmp_path):
    route(tmp_path,mode='refine')
    original=deck(tmp_path,'existing.pptx',wrong=True)
    before=director.sha(original)
    evidence_plan(tmp_path,None,'refine',False)
    draft=replace_in_deck(tmp_path,original,'B: 8/12','Group B: 8/12','candidate.pptx')
    record(tmp_path,'slides','counts.csv',deck=draft.name)
    assert '8/12' in Presentation(draft).slides[0].shapes[1].text
    lease=claim(tmp_path,'projection')
    failed=checkpoint(tmp_path,'projection',lease,'counts.csv',{},passed=False,
                      reason='The draft still shows denominator 12. Source has 10.')
    assert failed['next_action']=='correct'
    fixed=advance(tmp_path,'correct',stage='slides',reason='Correct the visible denominator from the bound source.')
    assert fixed['stages']['evidence']['status']=='passed' and fixed['stages']['plan']['status']=='passed'
    revised=replace_in_deck(tmp_path,draft,'8/12','8/10','revised.pptx')
    with ZipFile(draft) as old, ZipFile(revised) as new:
        assert old.read('ppt/slides/slide2.xml')==new.read('ppt/slides/slide2.xml')
    record(tmp_path,'slides','counts.csv',deck=revised.name)
    end=finalize(tmp_path,revised,script(tmp_path,revised,'refine'))
    assert end['handoff_valid'] and end['corrections']==1 and end['owner_interruptions']==0
    assert director.sha(original)==before


def test_unavailable_consultation_cannot_complete(tmp_path):
    route(tmp_path,expert=True)
    source=deck(tmp_path)
    evidence_plan(tmp_path,source,'create',False)
    reviewed=script(tmp_path,source,'create')
    stage=claim(tmp_path,'seb')
    with pytest.raises(ValueError,match='consultation is unavailable'):
        checkpoint(tmp_path,'seb',stage,reviewed.name,{'reviewed_script':reviewed})
    assert pursuit.status(tmp_path,'goal')['running']=='seb'


def test_e_resume_new_codex_process_without_repeating_valid_stages(tmp_path):
    route(tmp_path,mode='decorate')
    source=deck(tmp_path)
    record(tmp_path,'inspect',source.name)
    lease=claim(tmp_path,'slides')
    seen=invoke('goal-status','--workspace',tmp_path,'--goal','goal')
    assert seen['running']=='slides' and seen['stages']['inspect']['status']=='passed'
    with pytest.raises(ValueError,match='ongoing claim'):
        claim(tmp_path,'slides')
    with pytest.raises(ValueError,match='worker has stopped'):
        advance(tmp_path,'recover',stage='slides',lease=lease,reason='The interruption is being checked.')
    write(tmp_path/'resume.json',{'action':'recover','revision':seen['revision'],'stage':'slides','lease':lease,
                                  'prior_worker_stopped':True,'reason':'The prior local shell process stopped.'})
    resumed=invoke('goal-advance','--workspace',tmp_path,'--goal','goal','--event','resume.json')
    assert resumed['runnable']==['slides'] and resumed['stages']['inspect']['status']=='passed'
    with pytest.raises(ValueError,match='advanced'):
        pursuit.advance(tmp_path,'goal',{'action':'claim','stage':'slides','host':'stale','revision':seen['revision']})
    complete_decorate(tmp_path,source)


def test_g_authorization_blocks_only_dependent_work(tmp_path):
    route(tmp_path,expert=True)
    source=deck(tmp_path)
    evidence_plan(tmp_path,source,'create',False)
    script(tmp_path,source,'create')
    lease=claim(tmp_path,'seb')
    paused=advance(tmp_path,'block',stage='seb',lease=lease,kind='authorization',
                   reason='The evidence transfer is awaiting consent.',
                   alternatives='Local deck projection can proceed with the existing aggregate evidence.')
    assert 'projection' in paused['runnable'] and not paused['owner_attention']
    with pytest.raises(ValueError,match='Continue eligible work'):
        advance(tmp_path,'interrupt',reason='Ask about transfer before finishing independent projection.')
    projection(tmp_path,source)
    assert pursuit.status(tmp_path,'goal')['owner_attention']==['stage:seb:authorization']
    advance(tmp_path,'interrupt',reason='One question about access authorization.')
    with pytest.raises(ValueError,match='existing request'):
        advance(tmp_path,'interrupt',reason='Repeat authorization even though the condition did not change.')
    stopped=advance(tmp_path,'finish',outcome='PARTIALLY_COMPLETED',reason='Projection passed. Review needs consent.')
    assert stopped['handoff']['deliverables'].keys()=={'pdf'}
    assert stopped['owner_interruptions']==1 and 'seb' in stopped['handoff']['open_stages']


def complete_decorate(root, source):
    target=root/'harmonized.pptx'
    result=invoke('decorate','--deck',source,'--out',target,'--skip-render')
    assert result['deck']
    record(root,'slides',target.name,powerpoint=target.name)
    projection(root,target)
    original=Presentation(source)
    revised=Presentation(target)
    for before, after in zip(original.slides,revised.slides,strict=True):
        assert [item.text for item in before.shapes if item.has_text_frame]==[item.text for item in after.shapes if item.has_text_frame]
        assert before.notes_slide.notes_text_frame.text==after.notes_slide.notes_text_frame.text
    record(root,'review','render/render-manifest.json')
    final=advance(root,'finish',outcome='COMPLETED',reason='Verified slide content, notes and preview.')
    assert final['handoff_valid'] and final['owner_interruptions']==0
    return final


def test_h_decorate_does_not_expand_scope(tmp_path):
    state=route(tmp_path,mode='decorate')
    assert set(state['stages'])=={'inspect','slides','projection','review'}
    source=deck(tmp_path)
    record(tmp_path,'inspect',source.name)
    complete_decorate(tmp_path,source)


def test_edrp_review_requires_exact_candidate(tmp_path):
    from edrp import SCHEMA, reference
    import hashlib
    deck = tmp_path / 'deck.pptx'
    deck.write_bytes(b'the exact sealed fixture')
    check = tmp_path / 'review.json'
    check.write_text('independent fixture check')
    state = {'deliverables':{'powerpoint':'slides'}, 'edrp_journal':'journal.json',
             'stages':{'slides':{'artifacts':{'powerpoint':pursuit.bind(tmp_path, deck)}}},
             'corrections':0}
    step = {'checks':['final_requirements']}
    event = {'gates':{'final_requirements':{'reason':'checked','outcome':'pass','evidence':['review.json']}}}
    with pytest.raises(FileNotFoundError):
        pursuit.checkpoint(tmp_path, state, 'review', step, event)
    policy = {'gates':['review'],'reviewers':['reviewer'],'specialists':{'slides':['editor']}}
    write(tmp_path/'journal.json', {'schema':SCHEMA,'policy':policy,'events':[
        {'type':'pass','reviewer':'reviewer','gate':'review','proof':reference(tmp_path,'review.json'),
         'artifacts':[reference(tmp_path,'deck.pptx')|{'id':'deck','version':'1'}]}]})
    pursuit.checkpoint(tmp_path, state, 'review', step, event)
    state['stages']['slides']['artifacts']['powerpoint']['sha256'] = hashlib.sha256(b'other').hexdigest()
    with pytest.raises(ValueError, match='exact candidate'):
        pursuit.checkpoint(tmp_path, state, 'review', step, event)
