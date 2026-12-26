"""Bilingual presentation requests exercised through briefing, PowerPoint and rendered review."""
from copy import deepcopy
import json
from pathlib import Path
import shutil

import pytest
from pptx import Presentation

from test_aps import PLUGIN, invoke
from director import sha
from presenter import title
from requirements import explicit_bounds, grouping, interpret

PROFILE = PLUGIN/'profiles/default.json'
VI = {
    'introduction': ('Đặt vấn đề', 'Cần đánh giá lớp phủ trong cùng điều kiện chiếu sáng.'),
    'methods': ('Phương pháp nghiên cứu', 'So sánh hai loại lớp phủ qua cùng phép đo phản xạ.'),
    'results_discussion': ('Kết quả và bàn luận', 'Lớp B phản xạ ít hơn. Kết quả chỉ phản ánh một góc chiếu.'),
    'results': ('Kết quả', 'Lớp B phản xạ ít hơn trong phép đo mô phỏng.'),
    'discussion': ('Bàn luận', 'Một điều kiện chiếu sáng chưa đủ để suy rộng.'),
    'conclusion': ('Kết luận', 'Lặp lại phép đo ở nhiều góc chiếu trước khi chọn lớp phủ.'),
    'acknowledgments': ('Lời cảm ơn', 'Cảm ơn quý vị đã theo dõi.'),
}
EN = {
    'introduction': ('Introduction', 'We compared coatings under one lighting condition.'),
    'methods': ('Methods', 'Both coatings were measured using the same reflectance setup.'),
    'results_discussion': ('Results and Discussion', 'Coating B reflected less light. This comparison covers one lighting angle.'),
    'results': ('Results', 'Coating B reflected less light in the simulation.'),
    'discussion': ('Discussion', 'One lighting condition limits the comparison.'),
    'conclusion': ('Conclusion', 'Repeat the comparison across lighting angles.'),
    'acknowledgments': ('Acknowledgments', 'Thank you for listening.'),
}
INTEGRATED = ('introduction','methods','results_discussion','conclusion')
SEPARATE = ('introduction','methods','results','discussion','conclusion')
# The only source used here is the simulated coating exercise.
CASES = {
    'vi-four-plus-thanks': ('Thiết kế bài thuyết trình với 4 nội dung: đặt vấn đề, phương pháp nghiên cứu, kết quả và bàn luận, kết luận, lời cảm ơn.',
                            (*INTEGRATED,'acknowledgments'), [('scientific_sections','exact',4,'4 nội dung')]),
    'en-integrated': ('I want introduction, methods, results and discussion, conclusion. Discuss each finding where it is shown.',
                      INTEGRATED, []),
    'en-separate': ('Cover introduction, methods, results, discussion, conclusion in exactly five slides.',
                    SEPARATE, [('physical_slides','exact',5,'exactly five slides')]),
    'vi-sections-free-slides': ('Tổ chức đúng 3 phần khoa học: đặt vấn đề, phương pháp nghiên cứu, và kết quả. Tự phân bổ số slide.',
                                ('introduction','methods','results'), [('scientific_sections','exact',3,'đúng 3 phần khoa học')]),
    'en-maximum': ('For this short briefing, use no more than six slides. Cover introduction, results, and conclusion.',
                   ('introduction','results','conclusion'), [('physical_slides','maximum',6,'no more than six slides')]),
    'en-slide-outline': ('Follow this outline. Slide 1: The question. Slide 2: How we measured. Slide 3: What the result means.',
                         (), []),
    'en-refine': ('Reorder my existing slides to introduction, methods, results, discussion, conclusion, acknowledgments. Keep the existing wording.',
                  (*SEPARATE,'acknowledgments'), []),
    'mixed-design': ('Cho học viên mới xem slide tiếng Anh, dùng lời thoại tiếng Việt, trong 5 phút. Giữ bố cục thoáng, không dùng hiệu ứng hoặc bảng dày. '
                     'Thiết kế đặt vấn đề, phương pháp nghiên cứu, kết quả và bàn luận, kết luận.',
                     INTEGRATED, []),
    'vi-resolve-context': ('Bài này có 4 nội dung chính gồm đặt vấn đề, phương pháp nghiên cứu, kết quả và bàn luận, kết luận, '
                           'sau đó kết thúc bằng lời cảm ơn.',
                           (*INTEGRATED,'acknowledgments'), [('scientific_sections','exact',4,'4 nội dung chính')]),
}
OUTLINE = ('The question','How we measured','What the result means')


def write(path, payload):
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
    return path


def request_fixture(name):
    raw, roles, bounds = CASES[name]
    words = VI if name.startswith('vi') or name=='mixed-design' else EN
    sections=[]
    for role in roles:
        heading, purpose=words[role]
        quote = heading if heading in raw else heading.lower()
        sections.append({'id':role, 'title':heading, 'role':role, 'purpose':purpose,
                         'quote':quote, 'strength':'required'})
    constraints=[{'field':field,'relation':relation,'value':count,'quote':quote,'strength':'required'}
                 for field,relation,count,quote in bounds]
    extras={
        'en-refine': [('retain_from_original','existing wording','Keep the existing wording','required')],
        'mixed-design': [('slide_language','en-US','slide tiếng Anh','required'),
                         ('spoken_language','vi-VN','lời thoại tiếng Việt','required'),
                         ('duration_minutes',5,'5 phút','required'),('audience','học viên mới','học viên mới','required'),
                         ('style','Bố cục thoáng','bố cục thoáng','preferred'),
                         ('animation','none','không dùng hiệu ứng','required'),
                         ('prohibited_content','Dense tables','hoặc bảng dày','required')],
    }
    for field,value,quote,strength in extras.get(name,()):
        constraints.append(dict(field=field,value=value,quote=quote,strength=strength))
    outline=([{'slide':i,'title':title,'quote':f'Slide {i}: {title}'} for i,title in enumerate(OUTLINE,1)]
             if name=='en-slide-outline' else [])
    return raw, {'sections':sections,'constraints':constraints,'outline':outline}, words


def observed_context(intent, language):
    values={'purpose':'Explain the coating comparison','audience':'Academic learners','prior_knowledge':'New to the method',
            'expertise':'foundational','outcome':'Interpret the comparison','duration_minutes':4,
            'slide_language':language,'spoken_language':language,'message':'Reflectance in one simulated condition',
            'source_scope':'The local simulated report'}
    explicit={row['field'] for row in intent['constraints'] if row['strength']=='required'}
    return [{'field':k,'value':v,'source':'request','confidence':'inferred'}
            for k,v in values.items() if k not in explicit]


def box(role, text, y):
    return {'type':'text','role':role,'text':text,'x':.65,'y':y,'w':12,'h':.9}


def planned_content(name, intent, words, language):
    sections=[s['role'] for s in intent['sections']]
    if name in ('vi-four-plus-thanks','vi-sections-free-slides','vi-resolve-context'):
        finding=next(x for x in sections if x.startswith('results'))
        sections.insert(sections.index(finding)+1,finding)
    if not sections:
        sections=['introduction','methods','results_discussion']
    draft, build = [], []
    for i, role in enumerate(sections):
        heading, sentence = (EN if language=='en-US' else words)[role]
        if sections[:i].count(role):
            heading = 'Điều kiện áp dụng'
            sentence = 'Một điều kiện chiếu sáng chưa đủ để suy rộng.'
        if intent['outline']:
            heading = intent['outline'][i]['title']
        kind = 'result' if role.startswith('results') else 'methods' if role=='methods' else 'context'
        identifier=f'slide-{i+1}'
        row={'id':identifier,'title':heading,'purpose':kind,'claims':['source']}
        if intent['sections']:
            row['section_id']=role
        draft.append(row)
        build.append({'plan_slide':identifier, 'notes':'Simulated report · Demonstration',
                      'blocks':[box('title',heading,.4),box('body',sentence,2)],
                      'review':{'section':'main','kind':kind,
                                'sources':[{'source':'Simulated report','locator':'Demonstration'}],
                                'evidence':[{'label':'Displayed finding','display':sentence}] if kind=='result' else []}})
    return draft, {'slides':build,'language':language}


def run_case(name, work):
    raw, intent, words=request_fixture(name)
    source=work/'Request.txt'
    source.write_text(raw,encoding='utf-8')
    evidence=work/'Simulated.txt'
    evidence.write_text('Demonstration. Coating B reflected less in a simulation conducted under one lighting condition.')
    language = 'vi-VN' if name.startswith('vi-') else 'en-US'
    mode='refine' if name=='en-refine' else 'create'
    briefing=write(work/'Brief-Input.json',{'original_request':source.name,'intent':intent,'mode':mode,
                                           'observations':observed_context(intent,language)})
    brief=work/'Brief.json'
    state=invoke('brief','--workspace',work,'--context',briefing,'--out',brief)
    assert state['status']=='ready', state
    slides, spec=planned_content(name,intent,words,language)
    context={'briefing':brief.name,'slides':slides,'workflow':{'mode':mode},
             'claims':[{'id':'source','kind':'existing_result','text':'Comparison in one simulated condition.',
                        'source':evidence.name,'locator':'Demonstration'}],
             'evidence_selection':[{'claim':'source','placement':'essential','reason':'Authorized demonstration'}]}
    write(work/'Context.json',context)
    plan=work/'Director.json'
    # The direct command writes the plan without printing its contents.
    import director
    director.write_new(plan,director.plan(context,work,work/'unused-cache'))
    design=write(work/'Spec.json',spec)
    deck=work/'Presentation.pptx'
    build=('build','--workspace',work,'--profile',PROFILE)
    if mode=='refine':
        original=work/'Original.pptx'
        original_spec=deepcopy(spec)
        original_spec['slides'][1:4]=reversed(original_spec['slides'][1:4])
        invoke(*build,'--spec',write(work/'Original-Spec.json',original_spec),'--out',original)
        current={title(s):s.slide_id for s in Presentation(original).slides}
        edits={'deck_sha256':sha(original),'order':[current[s['title']] for s in slides]}
        receipt=invoke('refine','--deck',original,'--spec',write(work/'Refine.json',edits),'--out',deck,
                       '--workspace',work,'--director-plan',plan.name)
        assert receipt['changed_parts']==['ppt/presentation.xml']
        assert sha(original)==receipt['original_sha256']
    else:
        invoke(*build,'--spec',design,'--out',deck,'--director-plan',plan.name)
    if name=='mixed-design':
        script={'deck_sha256':sha(deck),'brief':{'language':'vi-VN','speaking_style':'Rõ ràng','mode':mode},
                'slides':[{'slide':i,'title':row['title'], 'segments':[{'purpose':'opening' if i==1 else 'closing' if i==len(slides) else 'explanation',
                          'speech':words[row['section_id']][1]}]}
                          for i,row in enumerate(slides,1)]}
        path=write(work/'Script.json',script)
        delivery=work/'delivery'
        invoke('presenter','--deck',deck,'--script',path,'--out',delivery,'--workspace',work,'--director-plan',plan.name)
        report=json.loads((delivery/'presenter.json').read_text())
        assert report['brief']['language']=='vi-VN'
        assert report['budget_seconds']==300
        assert report['brief']['animation_requirement']=='none'
        assert report['brief']['request_sha256']==sha(source)
        deck=delivery/'presentation.pptx'
    render=work/'preview'
    invoke('render','--deck',deck,'--out',render,'--evidence')
    entered=Presentation(deck)
    titles=[title(slide) for slide in entered.slides]
    assert titles==[r['title'] for r in slides]
    assert len(list(render.glob('slide-*.png')))==len(titles)
    if 'acknowledgments' in [s['role'] for s in intent['sections']]:
        assert titles[-1] in ('Acknowledgments','Lời cảm ơn')
    if name=='vi-four-plus-thanks':
        assert len(titles)==6
    if name=='en-maximum':
        assert len(titles)==3
    # Capture the second reading and actual slide observations for the integrated review.
    findings={}
    for entry in (*intent['sections'], *intent['constraints'], *intent['outline']):
        quote=entry['quote']
        positions=[i for i,s in enumerate(slides,1) if s.get('section_id')==entry.get('id')] if 'id' in entry else []
        if 'slide' in entry:
            positions=[entry['slide']]
        if not positions:
            positions=list(range(1,len(titles)+1))
        observed=' | '.join(titles[i-1] for i in positions)
        findings[quote]={'quote':quote,'status':'pass','evidence':f'Rendered slides: {observed}','slides':positions}
    reread={'request_sha256':sha(source),'deck_sha256':sha(deck),
            'render_sha256':sha(render/'render-manifest.json'),'interpretation':intent,
            'findings':list(findings.values())}
    if name=='mixed-design':
        manifest=delivery/'presenter.json'
        reread['presenter']={'path':str(manifest.relative_to(work)),'sha256':sha(manifest)}
    receipt=write(work/'Request-Review.json',reread)
    args=('review','--workspace',work,'--deck',deck,'--profile',PROFILE,'--spec',design,
          '--render-dir',render,'--director-plan',plan.name,'--strict')
    result=invoke(*args,'--request-review',receipt.name,'--out',work/'Review.json')
    assert result['requirements']['status']=='requirements_verified', result
    if name=='mixed-design':
        wrong = deepcopy(reread)
        wrong.pop('presenter')
        path = write(work/'Missing-Script-Review.json',wrong)
        assert 'final Presenter Script manifest' in invoke(*args,'--request-review',path.name,ok=False).stderr
    return args, reread


@pytest.mark.parametrize('name',CASES)
def test_bilingual_natural_language_requests(name,tmp_path):
    run_case(name,tmp_path)


def test_independent_raw_reading_catches_a_missed_requirement(tmp_path):
    args,reread=run_case('en-maximum',tmp_path)
    # The original request already binds the slide ceiling. A reviewer additionally reads the "short briefing"
    # as a requirement on density, which the plan omitted.
    reread['interpretation']['constraints'].append({'field':'density','value':'Sparse','quote':'short briefing','strength':'required'})
    reread['findings'].append({'quote':'short briefing','status':'pass','evidence':'The actual rendered slides have one sentence each.','slides':[1,2,3]})
    receipt=write(tmp_path/'Review-Disagreement.json',reread)
    result=invoke(*args,'--request-review',receipt.name,ok=False)
    assert 'differs from the Director specification' in json.loads(result.stdout)['requirements']['problems'][0]
    assert invoke(*args,ok=False).returncode==1


def test_literal_bounds_and_grouping_are_checked_separately():
    raw, intent,_=request_fixture('vi-four-plus-thanks')
    assert grouping(raw)==list((*INTEGRATED,'acknowledgments'))
    intent['sections']=[s for s in intent['sections'] if s['role']!='acknowledgments']
    with pytest.raises(ValueError,match='grouping or ordering'):
        interpret(raw,intent)
    assert explicit_bounds('Use at most four slides and exactly two scientific figures. Allow up to eight delivery states.')=={
        'physical_slides':[('maximum',4)],'delivery_states':[('maximum',8)],'figures':[('exact',2)],
    }
    raw,intent,_=request_fixture('en-maximum')
    intent['constraints'][0]['relation']='exact'
    with pytest.raises(ValueError,match='explicit physical_slides bound'):
        interpret(raw,intent)


def test_section_count_cannot_become_a_physical_slide_count():
    raw,intent,_=request_fixture('vi-four-plus-thanks')
    intent['constraints'][0]['field']='physical_slides'
    with pytest.raises(ValueError,match='quantity needs'):
        interpret(raw,intent)


def test_guard_distinguishes_historical_counts_and_flexible_sequence():
    assert explicit_bounds('The old deck had exactly six slides. Use at most eight slides.') == {
        'physical_slides':[('maximum',8)],
    }
    assert grouping('The section order is flexible. Use introduction, methods, results and discussion, conclusion.') == []
