#!/usr/bin/env python3
"""Build context-specific decks from the same synthetic evidence and institutional fixture."""
import argparse
import hashlib
import json
from pathlib import Path
import subprocess
import sys
from zipfile import ZipFile

from PIL import Image, ImageDraw, ImageFont
from matplotlib.font_manager import findfont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.shapes.shapetree import SlideShapes
from pptx.util import Inches, Pt

ROOT=Path(__file__).resolve().parents[1]
STUDY='synthetic-estimates.csv'
LIMIT='The estimates and intervals are simulated. They do not establish a real-world group difference.'
EVENTS={'specialist':'Synthetic Methods Forum','teaching':'Synthetic Quantitative Methods Class',
        'lay':'Synthetic Public Science Session','logo':'Synthetic Public Science Session'}
DURATIONS={'specialist':1.75,'teaching':2.5,'lay':1.5,'logo':1.5}


def save(path,data):
    Path(path).write_text(json.dumps(data,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def put_logo(path):
    logo=Image.new('RGB',(360,120),'#184F53')
    draw=ImageDraw.Draw(logo)
    font_path=findfont('DejaVu Sans')
    font=ImageFont.truetype(font_path,30)
    draw.ellipse((16,24,86,94),outline='#FFFFFF',width=5)
    draw.line((30,72,49,55,61,65,75,41),fill='#FFFFFF',width=5)
    draw.text((103,23),'CEDAR',font=font,fill='#FFFFFF')
    draw.text((105,70),'SCIENCE FORUM',font=ImageFont.truetype(font_path,19),fill='#DCEEEE')
    logo.save(path)


def place(shapes,name,coords,color,label=None):
    item=shapes.add_shape(MSO_SHAPE.RECTANGLE,*(Inches(x) for x in coords))
    item.name=name
    item.fill.solid()
    item.fill.fore_color.rgb=RGBColor.from_string(color)
    item.line.fill.background()
    if label:
        frame=item.text_frame
        frame.margin_left=Inches(.13)
        run=frame.paragraphs[0].add_run()
        run.text=label
        run.font.name='Liberation Sans'
        run.font.size=Pt(11)
        run.font.color.rgb=RGBColor.from_string('184F53')
    return item


def template(pptx,potx,logo):
    d=Presentation()
    d.slide_width=Inches(40/3)
    d.slide_height=Inches(7.5)
    master=d.slide_masters[0]
    art=SlideShapes(master.shapes._spTree,master)
    place(art,'Protected institutional header',(.0,.0,40/3,.15),'184F53')
    place(art,'Protected acknowledgement',(.0,7.0,40/3,.50),'E2EFEF','CEDAR SCIENCE FORUM  /  Synthetic institutional fixture')
    img=art.add_picture(str(logo),Inches(11.65),Inches(.36),Inches(1.38),Inches(.46))
    img.name='Protected Cedar logo'
    # The native shape tree shares a part with layout IDs. Those IDs cannot be used for newly authored drawings.
    for number,props in enumerate(master._element.iter(),1):
        if props.tag.endswith('}cNvPr'):
            props.set('id',str(number))
    # Two native layouts share the original master but reserve different amounts of the canvas.
    wide=d.slide_layouts[5]
    narrow=d.slide_layouts[1]
    for layout,name in ((wide,'Cedar evidence'),(narrow,'Cedar teaching sidebar')):
        layout.name=name
        title=next(ph for ph in layout.placeholders if ph.placeholder_format.idx==0)
        title.left,title.top,title.width,title.height=(Inches(x) for x in (.63,.42,10.68,.84))
    body=SlideShapes(narrow.shapes._spTree,narrow)
    place(body,'Protected sidebar',(10.60,1.55,2.38,5.17),'E2EFEF','TEACHING SESSION')
    d.save(pptx)
    with ZipFile(pptx) as before,ZipFile(potx,'w') as after:
        for member in before.infolist():
            payload=before.read(member)
            if member.filename=='[Content_Types].xml':
                payload=payload.replace(b'presentationml.presentation.main+xml',b'presentationml.template.main+xml')
            after.writestr(member,payload)
    return str(wide.part.partname).lstrip('/'),str(narrow.part.partname).lstrip('/')


def text(role,value,coords):
    return dict(type='text',role=role,text=value,**dict(zip(('x','y','w','h'),coords,strict=True)))


def image(key,alt,coords):
    return dict(type='asset',id=key,version='v0001',alt=alt,**dict(zip(('x','y','w','h'),coords,strict=True)))


def materials(kind):
    if kind=='specialist':
        return [
            ('What does the comparison support?', 'Compare prepared estimates and their reported intervals.', ['scope','design'],
             'opening','This methods vignette asks what can be inferred from three supplied estimates. The numbers and intervals were prepared for demonstration. We retain their uncertainty rather than treating an observed rank as a confirmed group effect.'),
            ('Group C has the highest estimate', 'C: 0.71 (0.59–0.83). The example includes no formal between-group test.', ['rank','limits'],
             'figure','Group C is zero point seven one. Its lower bound is zero point five nine. Its upper bound is zero point eight three. The supplied intervals do not test differences between groups.'),
            ('Check the estimates against the source', 'The table preserves the supplied numerical estimates and interval bounds.', ['exact','limits'],
             'explanation','Group A is zero point four two. Group B is zero point six five. Group C is zero point seven one. The table lets you check every reported endpoint against the supplied rows.'),
            ('An observed rank is descriptive', LIMIT, ['limits'],
             'closing','Group C ranks highest among the displayed estimates. The example establishes a descriptive ordering only. A real claim about differences would require an appropriate design and an explicit between-group analysis.'),
        ]
    if kind=='teaching':
        return [
            ('How do we read a comparison?', 'Learning goal: read a point estimate and describe what the comparison supports.', ['scope','design'],
             'opening','Hôm nay chúng ta tập đọc một phép so sánh. Sau ví dụ này, hãy thử chỉ ra nhóm có giá trị cao nhất và giải thích vì sao thứ hạng chưa đủ để kết luận hai nhóm khác nhau ngoài thực tế.'),
            ('Read the axis before the ranking', 'All bars use the same scale. Compare their heights before reading the labels.', ['rank'],
             'figure','Hãy nhìn trục đứng trước. Ba cột cùng một thang đo. Cột C đạt không phẩy bảy mốt và cao nhất trong các số đã cho. Các cột mô tả các giá trị của ví dụ, nên lúc này ta chỉ đọc thứ hạng.'),
            ('An estimate has uncertainty', 'Intervals show a range around each estimate. They do not establish a real group difference.', ['limits'],
             'figure','Trên hình này, chấm biểu thị giá trị ước tính. Đoạn nối qua chấm chỉ khoảng bất định được cho sẵn. Hãy lần theo chấm và hai đầu đoạn của nhóm C. Dữ liệu mô phỏng không cho phép kết luận khác biệt ngoài thực tế.'),
            ('What can you say about Group C?', 'C is highest in this example. The simulated results cannot establish a real difference.', ['limits'],
             'closing','Thử trả lời bằng một câu: nhóm C cao nhất trong ví dụ này. Sau đó thêm giới hạn: bộ số giả lập không cho biết hai nhóm thực sự khác nhau. Đó là cách tách kết quả mô tả khỏi kết luận về thực tế.'),
            ('Reserve: the exact example values', 'Refer to the prepared values when checking each interval endpoint.', ['exact'],
             'reserve','Bảng phụ ghi lại các điểm ước tính và hai đầu khoảng của mỗi nhóm để đối chiếu nếu có câu hỏi.'),
        ]
    return [
        ('What can three bars tell us?', 'A made-up example shows what we can learn from a simple comparison.', ['scope'],
         'opening','Imagine three groups in a made-up example. We can put their numbers side by side and ask which is highest. Then we can ask what the picture is able to tell us.'),
        ('C is highest in this example', 'The taller bar shows the largest number in this example.', ['rank'],
         'figure','Start from the bottom of the bars and look across. The bar marked C is the tallest. Its number is zero point seven one. That tells us something about this example.'),
        ('A made-up example has limits', 'These numbers do not show that real groups differ.', ['limits'],
         'closing','The picture helps us compare the numbers we were given. These numbers were made up for the demonstration. A taller bar here does not tell us what would happen in real groups.'),
    ]


def produce(work,plugin,kind,wide,narrow,render):
    basic=materials(kind)
    event=EVENTS[kind]
    institutional={'specialist':'mandatory_template','teaching':'flexible_template','logo':'logo_required'}.get(kind,'free')
    logo={'path':'cedar-logo.png','alt':'Synthetic Cedar Science Forum logo'}
    rules={'policy':institutional,'event':event,'approval':'confirmed','confirmed_by':'Synthetic fixture owner'}
    profile='personal.json'
    extra=[]
    layout=None
    if institutional in ('mandatory_template','flexible_template'):
        layout=wide if kind=='specialist' else narrow
        rules.update(template='cedar.potx' if kind=='specialist' else 'cedar.pptx',logos=[logo],
                     typography={'font':'Liberation Sans','primary':'#184F53','foreground':'#18363A','title_pt':30},
                     required_attribution=['Synthetic institutional fixture'],
                     layouts={layout:{'content_area':[.65,1.50,12.05,5.20]}})
    elif institutional=='logo_required':
        rules.update(logos=[{**logo,'box':[11.69,.28,1.26,.42],'clear_space':.11}])
    def run(*argv):
        subprocess.run([sys.executable,str(plugin/'tools/aps.py'),*map(str,argv)],cwd=work,check=True)
    p=f'{kind}'
    if institutional!='free':
        save(work/f'{p}-rules.json',rules)
        run('institution-profile','--workspace','.','--rules',f'{p}-rules.json','--out',f'{p}-institution.json')
        run('institution-style','--workspace','.','--institution-profile',f'{p}-institution.json','--event',event,
            '--profile',profile,'--out',f'{p}-style.json')
        profile=f'{p}-style.json'
        extra=['--institution-profile',f'{p}-institution.json','--event',event]
    audience,expertise,objective,prior,outcome={
        'specialist':('Quantitative research specialists','advanced','exchange_science','Familiar with estimates and intervals.',
                      'Separate descriptive rank from inferential claims.'),
        'teaching':('Undergraduate methods students','foundational','teach','Can read axes and encounter interval estimates for the first time.',
                    'Read a comparison and explain its uncertainty.'),
    }.get(kind,('Members of the public','introductory','engage_public','Familiar with everyday size comparisons.',
                 'Explain one observation and why it does not imply a real-world group difference.'))
    values={'purpose':'Communicate one shared synthetic comparison', 'audience':audience,'prior_knowledge':prior,'expertise':expertise,
            'event':event,'outcome':outcome,'duration_minutes':DURATIONS[kind],'slide_language':'en-US',
            'spoken_language':'vi-VN' if kind=='teaching' else 'en-US',
            'venue':{'resolution_px':[1920,1080],'screen_height_m':2.2,'farthest_viewer_m':6,'lighting':'synthetic test room'},
            'branding':institutional,'preferences':'delegate','message':'Use the displayed evidence without extending the claim.',
            'source_scope':'The synthetic estimates and descriptions in this local demonstration.','objective_type':objective}
    context={'mode':'create','observations':[{'field':k,'value':v,'source':'request','confidence':'explicit'} for k,v in values.items()]}
    if extra:
        context['institution']=f'{p}-institution.json'
    save(work/f'{p}-brief-input.json',context)
    run('brief','--workspace','.','--context',f'{p}-brief-input.json','--out',f'{p}-briefing.json')
    claims={'scope':('Illustrative synthetic data only.','dataset notes'),
            'rank':('Group C has the highest supplied estimate, 0.71.','Group C estimate'),
            'limits':(LIMIT,'lo and hi columns; no formal comparison supplied'),
            'design':('Three mock groups share the same numerical scale.','three source rows'),
            'exact':('The supplied estimates and interval limits are listed for each group.','estimate, lo and hi columns')}
    disposition={'scope':'background','rank':'essential','limits':'limitation',
                 'design':'supporting' if kind=='specialist' else 'background' if kind=='teaching' else 'omit',
                 'exact':'supporting' if kind=='specialist' else 'appendix' if kind=='teaching' else 'omit'}
    plan_slides=[]
    slides=[]
    notes=[]
    images=[]
    for i,(title,body,keys,purpose,speech) in enumerate(basic,1):
        key=f's{i}'
        section='appendix' if purpose=='reserve' else 'main'
        plan_slides.append({'id':key,'title':title,'purpose':'result' if purpose=='figure' else 'context',
                            'section':section,'claims':keys})
        note=f'Source: {STUDY}. Synthetic demonstration; no inference about real groups.'
        variant=(
            'interval' if kind=='specialist' and i==2 else 'table' if kind=='specialist' and i==3 else
            'bar' if i==2 else 'interval' if kind=='teaching' and i==3 else 'table' if purpose=='reserve' else None
        )
        narrow_mode=kind=='teaching'
        if variant:
            asset_id=f'{p}-{variant}'
            wide_teaching=narrow_mode and variant in ('interval','table')
            width=8.88 if wide_teaching else 5.85 if narrow_mode else 7.55
            shown=image(asset_id,'Synthetic group estimates read from the shared source, with supplied intervals where displayed.',(.82,1.84,width,3.55))
            images.append((asset_id,variant,width))
            if wide_teaching:
                content=[shown,text('body',body,(.82,5.52,9.40,.94))]
            else:
                x,width_text=(6.88,3.35) if narrow_mode else (8.65,3.77)
                content=[shown,text('body',body,(x,2.27,width_text,2.24))]
        else:
            content=[text('body',body,(.85,1.92,9.1 if narrow_mode else 10.6,2.15))]
        kind_for_review={'opening':'opening','figure':'result','explanation':'methods','closing':'conclusion','reserve':'context'}
        review={'section':section,'kind':kind_for_review[purpose],
                'sources':[{'source':STUDY,'locator':'Synthetic demonstration'}]}
        if purpose=='figure':
            review['evidence']=[{'label':'Prepared result description','display':body}]
        if 'limits' in keys and purpose in ('closing','figure'):
            review['limits']=[body]
        slide={'plan_slide':key,'blocks':[text('title',title,(.62,.68,10.60 if kind=='logo' else 11.0,.83)),*content],'notes':note,'review':review}
        if layout:
            slide.update(institutional_layout=layout)
        if i==2 and kind=='specialist':
            caveat='Descriptive comparison. Synthetic bounds with no specified level or construction.'
            slide['blocks'].append(text('body',caveat,(.82,5.55,11.50,.88)))
            review['limits'].append(caveat)
            slide['delivery_steps']=[{'show':[1,2,4],'narration':'Orient to the three synthetic estimates and their supplied bounds.'},
                                     {'show':[1,2,3,4],'narration':'Read the estimate and its bounds, then state the limitation.'}]
        slides.append(slide)
        segment={'purpose':'explanation' if purpose=='reserve' else purpose,'speech':speech}
        if purpose in ('figure','explanation'):
            segment.update(asserts_result=True,source_locator=STUDY)
        if 'delivery_steps' in slide:
            notes.append({'slide':i,'title':title,'segments':[
                {'purpose':'figure','state':1,'speech':'The axis gives the scale. The dots and bounds are synthetic. The interval level and construction are unspecified. There was no real sampling or group assignment.'},
                {**segment,'purpose':'key_message','state':2},
            ]})
        else:
            notes.append({'slide':i,'title':title,'section':section,'segments':[segment]})
    context={'briefing':f'{p}-briefing.json','workflow':{'mode':'create','scope':'complete'},
             'audience_roles':['domain-expert' if kind=='specialist' else 'general-academic'],
             'claims':[{'id':k,'kind':'existing_result','text':t,'source':STUDY,'locator':loc,'material_limitation':k=='limits'}
                       for k,(t,loc) in claims.items()],
             'evidence_selection':[{'claim':k,'placement':v,
                      'reason':f'{audience}. '+('This scope does not need the full technical detail.' if v=='omit' else outcome)}
                                   for k,v in disposition.items()],
             'slides':plan_slides}
    save(work/f'{p}-director-input.json',context)
    run('direct','--workspace','.','--context',f'{p}-director-input.json','--out',f'{p}-plan.json')
    for asset_id,variant,width in images:
        args={'kind':variant,'width':width,'height':3.55,'dpi':200}
        if variant=='interval':
            args.update(x='Group',y='Estimate',lower='Lo',upper='Hi',display='Reported',limits=[0,1],
                        x_label='Prepared estimate' if kind=='specialist' else 'Estimate in the example')
        elif variant=='bar':
            args.update(x='Group',y='Estimate',y_label='Example value',y_limits=[0,1])
        else:
            args.update(columns=['Group','Estimate','Lo','Hi'])
        save(work/f'{asset_id}.json',args)
        run('asset','--workspace','.','--id',asset_id,'--data',STUDY,'--spec',f'{asset_id}.json','--profile',profile)
    save(work/f'{p}-slides.json',{'language':'en-US','slides':slides})
    planned=['--director-plan',f'{p}-plan.json']
    run('build','--workspace','.','--spec',f'{p}-slides.json','--profile',profile,'--out',f'{p}.pptx',*planned)
    progressive=[]
    if kind=='specialist':
        run('delivery-spec','--spec',f'{p}-slides.json','--out',f'{p}-progressive.json')
        run('build','--workspace','.','--spec',f'{p}-progressive.json','--profile',profile,
            '--out',f'{p}-progressive.pptx',*planned)
        progressive=['--progressive',f'{p}-progressive.pptx']
    if kind=='logo':
        if render:
            run('render','--deck',f'{p}.pptx','--out',f'{p}-render','--evidence')
        return
    script={'deck_sha256':sha(work/f'{p}.pptx'),'slides':notes,
            'brief':{'mode':'create','speaking_style':'Use spoken explanations and a measured figure observation pause.'}}
    if progressive:
        script['progressive_sha256']=sha(work/f'{p}-progressive.pptx')
    save(work/f'{p}-presenter-input.json',script)
    delivery=f'{p}-delivery'
    run('presenter','--deck',f'{p}.pptx','--script',f'{p}-presenter-input.json','--out',delivery,
        '--workspace','.',*planned,*progressive)
    run('verify-presenter','--delivery',delivery)
    if extra:
        run('institution-verify','--workspace','.','--deck',f'{delivery}/presentation.pptx',*extra,
            '--out',f'{p}-institution-verified.json')
    if render:
        run('render','--deck',f'{delivery}/presentation.pptx','--out',f'{p}-render','--evidence')
        run('review','--workspace','.','--deck',f'{delivery}/presentation.pptx','--spec',f'{p}-slides.json',
            '--profile',profile,'--render-dir',f'{p}-render','--out',f'{p}-qa.json','--strict',*planned)
    if progressive and render:
        deck=f'{delivery}/progressive-presentation.pptx'
        run('render','--deck',deck,'--out',f'{p}-progressive-render','--evidence')
        run('institution-verify','--workspace','.','--deck',deck,*extra,'--out',f'{p}-progressive-institution-verified.json')
    save(work/f'{p}-audience.json',{'role':context['audience_roles'][0],'duration_minutes':DURATIONS[kind],
                                  'background':prior,'venue':event})


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workspace',type=Path,required=True)
    parser.add_argument('--plugin-root',type=Path,default=ROOT/'plugins/academic-presentation-studio')
    parser.add_argument('--case',choices=('all','specialist','teaching','lay','logo'),default='all')
    parser.add_argument('--skip-render',action='store_true')
    a=parser.parse_args()
    work=a.workspace.resolve()
    work.mkdir(parents=True,exist_ok=True)
    if any(work.iterdir()):
        raise SystemExit('Use a new or empty synthetic demonstration directory.')
    (work/STUDY).write_text('Group,Estimate,Lo,Hi,Reported\nA,0.42,0.34,0.50,0.42 (0.34–0.50)\n'
                            'B,0.65,0.55,0.75,0.65 (0.55–0.75)\nC,0.71,0.59,0.83,0.71 (0.59–0.83)\n',encoding='utf-8')
    profile=json.loads((a.plugin_root/'profiles/default.json').read_text())
    save(work/'personal.json',{**profile,'name':'Approved synthetic personal design','approval':'approved',
                               'primary':'#713855','title_pt':33})
    put_logo(work/'cedar-logo.png')
    wide,narrow=template(work/'cedar.pptx',work/'cedar.potx',work/'cedar-logo.png')
    for case in ('specialist','teaching','lay','logo') if a.case=='all' else (a.case,):
        produce(work,a.plugin_root.resolve(),case,wide,narrow,not a.skip_render)


if __name__=='__main__':
    main()
