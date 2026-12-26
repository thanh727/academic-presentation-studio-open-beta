from copy import deepcopy
from pathlib import Path
import json
from zipfile import ZipFile

import pytest
from pptx import Presentation

from test_aps import heterogeneous_pptx, invoke
from examples.context_template_demo import put_logo, template
import aps
import briefing
import director
import institution


def request(**values):
    context={'purpose':'Explain an estimate','audience':'Methods learners','prior_knowledge':'Can read axes',
             'event':'Local synthetic event','outcome':'Read the interval','duration_minutes':2,
             'slide_language':'en-US','spoken_language':'vi-VN','branding':'free','expertise':'foundational',
             'message':'Estimate and uncertainty','source_scope':'One authorized fixture'}
    context.update(values)
    return {'observations':[{'field':k,'value':v,'source':'request','confidence':'explicit'}
                            for k,v in context.items() if v is not None]}


def test_brief_defaults_unstated_branding_and_protects_a_confirmed_rule(tmp_path):
    ready=briefing.resolve(tmp_path,request())
    assert ready['status']=='ready' and not ready['questions']
    assert ready['provenance']['default']['preferences']=='delegate'
    assert ready['values']['slide_language']=='en-US' and ready['values']['spoken_language']=='vi-VN'
    missing=briefing.resolve(tmp_path,request(branding=None))
    assert missing['status']=='ready' and missing['questions']==[]
    assert missing['provenance']['default']['branding']=='free'
    locked=request(branding=None)
    locked['required_fields']=['branding']
    controlled=briefing.resolve(tmp_path,locked)
    assert [q['field'] for q in controlled['questions']]==['branding']
    assert controlled['questions'][0]['question']==briefing.TEMPLATE_QUESTION
    assert 'branding' not in controlled['values']
    existing=tmp_path/'example.txt'
    existing.write_text('The deck uses a logo.')
    observed=request(branding=None)
    observed['observations'].append({'field':'branding','value':'mandatory_template','source':'existing_deck',
                                      'confidence':'explicit','path':'example.txt','locator':'Artwork'})
    result=briefing.resolve(tmp_path,observed)
    assert result['provenance']['inferred']['branding']=='mandatory_template'
    assert result['status']=='ready' and result['values']['branding']=='free'
    assert result['institution'] is None
    assert briefing.resolve(tmp_path,{'mode':'decorate'})['values']['branding']=='preserve_existing'
    update=request(branding=None)
    update['mode']='update'
    assert briefing.resolve(tmp_path,update)['values']['branding']=='preserve_existing'



def test_default_duration_and_explicit_preferences_take_priority(tmp_path):
    file=tmp_path/'prior.txt'
    file.write_text('Previously approved style and meeting length.')
    brief=request(duration_minutes=None,preferences='Use the new high contrast style.')
    brief['observations'].append({'field':'preferences','value':'Previously approved style.',
                                  'source':'approved_profile','confidence':'explicit',
                                  'path':file.name,'locator':'Style note'})
    resolved=briefing.resolve(tmp_path,brief)
    assert resolved['status']=='ready' and resolved['questions']==[]
    assert resolved['provenance']['default']['duration_minutes']==8
    assert resolved['values']['preferences']=='Use the new high contrast style.'
    brief['required_fields']=['duration_minutes']
    assert [item['field'] for item in briefing.resolve(tmp_path,brief)['questions']]==['duration_minutes']


def test_strategy_and_ledger_change_with_expertise_and_protect_limits(tmp_path):
    a=briefing.resolve(tmp_path,request(expertise='advanced',objective_type='evaluate_contribution'))
    b=briefing.resolve(tmp_path,request(expertise='introductory',objective_type='inform_decision'))
    assert a['strategy']['speaking_rate']>b['strategy']['speaking_rate']
    assert 'individual contribution' in a['strategy']['review_criteria'][-1]
    assert 'gaps remain' in b['strategy']['review_criteria'][-1]
    raw=tmp_path/'synthetic.csv'
    raw.write_text('Value\n0.71\n')
    brief=tmp_path/'brief.json'
    director.write_new(brief,a)
    claims=[{'id':'estimate','text':'Reported estimate','kind':'existing_result','source':raw.name,'locator':'Row 1'},
            {'id':'limitation','text':'Simulated only','kind':'existing_result','source':raw.name,'locator':'Fixture',
             'material_limitation':True},
            {'id':'minor','text':'Supporting definition','kind':'existing_result'}]
    plan={'briefing':brief.name,'claims':claims,
          'slides':[{'id':'finding','title':'Estimate and interpretation','purpose':'result',
                     'claims':['estimate','limitation']}],
          'evidence_selection':[{'claim':'estimate','placement':'essential','reason':'Central to the question'},
                                {'claim':'limitation','placement':'limitation','reason':'Controls interpretation'},
                                {'claim':'minor','placement':'omit','reason':'The audience already knows it'}]}
    outcome=director.plan(plan,tmp_path,tmp_path/'cache')
    assert outcome['status']=='ready_for_draft'
    assert outcome['evidence_ledger'][-1]['status']=='omitted'
    plan['slides'][0]['claims']=['estimate']
    with pytest.raises(ValueError,match='material limitations'):
        director.plan(plan,tmp_path,tmp_path/'cache')


def test_rectangular_capacity_counts_overlap_once():
    report=institution.capacity([0,0,10,10],[[1,1,3,4],[2,2,4,3]])
    assert report['reserved_union_inches2']==18
    assert report['usable_area_inches2']==82
    assert report['largest_clear_box_inches']==[0,5,10,5]


@pytest.fixture
def native(tmp_path):
    logo=tmp_path/'logo.png'
    put_logo(logo)
    source=tmp_path/'cedar.pptx'
    potx=tmp_path/'cedar.potx'
    wide,narrow=template(source,potx,logo)
    return logo,source,potx,wide,narrow


def rule(path,logo,layout,policy='mandatory_template'):
    return {'policy':policy,'event':'Local synthetic event','approval':'confirmed','confirmed_by':'Fixture owner',
            'template':path.name,'layouts':{layout:{'content_area':[.65,1.50,9.70,5.20]}},
            'typography':{'primary':'#184F53','font':'Liberation Sans'},'logos':[{'path':logo.name,'alt':'Cedar logo'}]}


def test_native_potx_inspection_layout_capacity_and_precedence(tmp_path,native):
    logo,source,potx,wide,narrow=native
    inv=institution.inspect(potx)
    assert inv['format']=='potx' and inv['themes'] and inv['layouts'][narrow]['title']['box_inches']
    assert any(item['image_sha256']==director.sha(logo) for item in inv['layouts'][wide]['fixed'] if 'image_sha256' in item)
    full=institution.profile(tmp_path,rule(potx,logo,wide))
    tight_rule=rule(source,logo,narrow,'flexible_template')
    tight_rule['layouts'][narrow]['protected_regions']=[{'box':[.70,1.55,.50,3.00],'reason':'Approved clear zone'}]
    tight=institution.profile(tmp_path,tight_rule)
    assert tight['capacity'][narrow]['usable_area_inches2']<full['capacity'][wide]['usable_area_inches2']
    assert institution.effective({'primary':'#803040','font':'DejaVu Serif'},full)=={'primary':'#184F53','font':'Liberation Sans'}
    with pytest.raises(ValueError,match='applies to this event'):
        institution.applicable(tmp_path,full,'Different event')
    tight_rule['layouts'][narrow]['protected_regions']=[{'box':[.65,1.50,9.70,5.20],'reason':'Required image zone'}]
    bound=institution.profile(tmp_path,tight_rule)
    assert bound['capacity'][narrow]['usable_area_inches2']==0
    with pytest.raises(ValueError,match='intersects protected branding'):
        institution.constrain({'slides':[slide_for(narrow)]},bound)


def slide_for(key):
    return {'institutional_layout':key,'blocks':[
        {'type':'text','role':'title','text':'A visible title','x':.63,'y':.42,'w':10.68,'h':.84},
        {'type':'text','role':'body','text':'The synthetic body text.','x':.8,'y':1.7,'w':6.5,'h':2},
    ],'notes':'Source: prepared synthetic data. Native note.'}


def args_for(tmp_path,spec,record,name):
    design=tmp_path/'style.json'
    aps.dump(design,aps.read_json(aps.DEFAULT))
    specfile=tmp_path/'spec.json'
    aps.dump(specfile,spec)
    p=tmp_path/'institution.json'
    aps.dump(p,record)
    return ('build','--workspace',tmp_path,'--profile',design,'--spec',specfile,
            '--institution-profile',p,'--event',record['event'],'--out',tmp_path/name)


def test_logo_only_build_and_default_decoration_preserve_logo(tmp_path,native):
    logo,*_=native
    p=institution.profile(tmp_path,{'policy':'logo_required','approval':'confirmed','event':'Local synthetic event',
        'confirmed_by':'Fixture owner','logos':[{'path':logo.name,'alt':'Cedar logo','box':[11.65,.22,1.32,.44],'clear_space':.09}]})
    spec={'language':'en-US','slides':[slide_for('logo')]}
    spec['slides'][0]['blocks'][0].update(w=10)
    result=invoke(*args_for(tmp_path,spec,p,'branded.pptx'))
    assert result['institution']['slides'][0]['logos']==[director.sha(logo)]
    deck=tmp_path/'branded.pptx'
    final=tmp_path/'decorated.pptx'
    invoke('decorate','--deck',deck,'--out',final,'--skip-render')
    assert institution.audit(tmp_path,final,p)['status']=='verified'
    rules=request(branding='logo_required')
    result=briefing.resolve(tmp_path,rules)
    assert [q['field'] for q in result['questions']]==['institution']


def test_native_chart_table_notes_links_timing_and_master_parts_remain(tmp_path,heterogeneous_pptx):
    existing=heterogeneous_pptx
    before=director.sha(existing)
    key=str(Presentation(existing).slide_layouts[5].part.partname).lstrip('/')
    rules={'policy':'mandatory_template','approval':'confirmed','event':'Local synthetic event','confirmed_by':'Fixture owner',
           'template':existing.name,'seed_slides':'retain','layouts':{key:{'content_area':[.60,1.5,9.8,5.05]}}}
    record=institution.profile(tmp_path,rules)
    spec={'language':'en-US','slides':[slide_for(key)]}
    output=tmp_path/'native-composed.pptx'
    result=invoke(*args_for(tmp_path,spec,record,output.name))
    assert result['institution']['original_slides_preserved']==3
    assert director.sha(existing)==before
    with ZipFile(existing) as x,ZipFile(output) as y:
        preserved={n for n in x.namelist() if not n.endswith('/') and n not in institution.PACKAGE_EDITS}
        assert all(x.read(n)==y.read(n) for n in preserved)
        assert any(n.startswith('ppt/charts/chart') for n in preserved)
        assert any(n.startswith('ppt/embeddings/') for n in preserved)
        assert b'p:timing' in y.read('ppt/slides/slide3.xml')
    deck=Presentation(output)
    assert deck.slides[0].shapes[2].has_chart and deck.slides[1].shapes[2].has_table
    assert len(deck.slides)==4 and deck.slides[3].shapes.title.text=='A visible title'
    assert 'Native note' in deck.slides[3].notes_slide.notes_text_frame.text
    edited=tmp_path/'protected-decorated.pptx'
    invoke('decorate','--deck',output,'--out',edited,'--skip-render','--workspace',tmp_path,
           '--institution-profile',tmp_path/'institution.json','--event',record['event'])
    assert institution.audit(tmp_path,edited,record)['original_slides_preserved']==3


def test_potx_build_preserves_native_delivery_states(tmp_path,native):
    logo,_,potx,wide,_=native
    record=institution.profile(tmp_path,rule(potx,logo,wide))
    a=slide_for(wide)
    a['blocks'].append({'type':'text','role':'caption','text':'Second state reveals this note.',
                        'x':.8,'y':4,'w':5.5,'h':.7})
    a['delivery_steps']=[{'show':[1,2],'narration':'Introduction.'},{'show':[1,2,3],'narration':'The conclusion is visible.'}]
    spec={'language':'en-US','slides':[a]}
    invoke(*args_for(tmp_path,spec,record,'static.pptx'))
    progressive=aps.presentation_features.progressive_spec(deepcopy(spec))
    invoke(*args_for(tmp_path,progressive,record,'progressive.pptx'))
    static=tmp_path/'static.pptx'
    prog=tmp_path/'progressive.pptx'
    prefix={'deck_sha256':director.sha(static),'progressive_sha256':director.sha(prog)}
    script={**prefix,'brief':{'language':'en-US','audience':'Synthetic','expertise':'Introductory',
                              'speaking_style':'Direct','duration_minutes':1},
            'slides':[{'slide':1,'title':'A visible title','segments':[{'speech':'Opening statement.','purpose':'opening','state':1},
                                                                      {'speech':'Closing statement.','purpose':'closing','state':2}]}]}
    path=tmp_path/'script.json'
    aps.dump(path,script)
    delivery=tmp_path/'delivery'
    invoke('presenter','--deck',static,'--progressive',prog,'--script',path,'--out',delivery)
    assert institution.audit(tmp_path,delivery/'progressive-presentation.pptx',record)['authored_layouts']==[wide,wide]
    from lxml import etree
    with ZipFile(delivery/'progressive-presentation.pptx') as z:
        root=etree.fromstring(z.read('ppt/presentation.xml'))
        tags=[etree.QName(node).localname for node in root]
        assert tags.index('notesMasterIdLst') < tags.index('sldIdLst')
        master=etree.fromstring(z.read('ppt/slideMasters/slideMaster1.xml'))
        assert max(int(node.get('id')) for node in master.xpath('.//*[local-name()="cNvPr"]')) < 2**31


def test_confirmed_event_brand_rule_conflicts_and_stale_source(tmp_path):
    event=tmp_path/'guidance.txt'
    event.write_text('Institutional template use is mandatory.')
    draft=request(branding='free')
    draft['observations'].append({'field':'branding','value':'mandatory_template','source':'event_guidance',
                                  'confidence':'explicit','path':event.name,'locator':'Branding requirement'})
    result=briefing.resolve(tmp_path,draft)
    assert result['status']=='needs_input' and result['conflicts'][0]['field']=='branding'
    free=request()
    free['observations'].append({'field':'event','value':'Local synthetic event','source':'event_guidance',
                                 'confidence':'explicit','path':event.name,'locator':'Event title'})
    record=briefing.resolve(tmp_path,free)
    path=tmp_path/'brief.json'
    director.write_new(path,record)
    assert briefing.verified(tmp_path,path)['status']=='ready'
    event.write_text('Changed institutional guidance.')
    with pytest.raises(ValueError,match='source changed'):
        briefing.verified(tmp_path,path)


def test_placement_and_clear_space_enforced(tmp_path,native):
    logo,*_=native
    rules={'policy':'logo_required','event':'Local synthetic event','approval':'confirmed','confirmed_by':'Fixture',
           'logos':[{'path':logo.name,'alt':'Logo','box':[11.65,.22,1.32,.44],'clear_space':.11}]}
    profile=institution.profile(tmp_path,rules)
    slide=slide_for('logo')
    slide['blocks'][0]['w']=11.15
    with pytest.raises(ValueError,match='protected branding'):
        institution.constrain({'slides':[slide]},profile)
    rules['logos'][0]['box'][2]=1.0
    with pytest.raises(ValueError,match='aspect ratio'):
        institution.profile(tmp_path,rules)
