"""Validate localized visual plans and preservation of slideshow package contents."""
from pathlib import Path
import sys
from zipfile import ZipFile

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] /
                       'plugins/academic-presentation-studio/tools'))
import visual_delivery as visual
from director import sha


@pytest.fixture
def sample(tmp_path):
    deck=Presentation()
    slide=deck.slides.add_slide(deck.slide_layouts[6])
    text=slide.shapes.add_textbox(Inches(2),Inches(2),Inches(4),Inches(1))
    text.name='Signal'
    text.text='Signal estimation'
    slide.notes_slide.notes_text_frame.text='Keep this approved note'
    deck_path=tmp_path/'source.pptx'
    deck.save(deck_path)
    image=Image.new('RGB',(1000,750),'white')
    ImageDraw.Draw(image).text((235,225),text.text,fill='black')
    rendered=tmp_path/'render.png'
    image.save(rendered)
    script={'final_deck_sha256':sha(deck_path),'script_payload_sha256':'source-script',
            'slides':[{'slide':1,'segments':[
                {'speech':'Introduce the measurement.', 'purpose':'opening'},
                {'speech':'Explain the signal estimate.', 'purpose':'figure'},
            ]}]}
    return deck_path,script,{1:rendered},text.shape_id


def test_corrects_stale_target_timing_and_obstructive_style(sample):
    deck,script,pictures,shape=sample
    intents=[{'slide':1,'unit':'missing','speech_anchor':'signal estimate','object_name':'Signal',
              'object_id':99,'action':'highlight','duration':12,'style':'solid_fill','purpose':'Show estimate'},
             {'slide':1,'unit':'1.2.1','object_name':'Imaginary','action':'highlight','purpose':'Test rejection'}]
    plan=visual.compile_plan(deck,script,pictures,intents)
    event,=plan['events']
    assert (event['target_id'],event['unit'],event['duration'])==(shape,'1.2.1',4)
    assert event['parameters']['shape']=='outline'
    assert [r['outcome'] for r in plan['planning_review']]==['corrected','omitted']
    assert len(plan['planning_review'][0]['decisions'])==4


def test_reveal_timings_preserve_original_content(sample,tmp_path):
    deck,script,pictures,shape=sample
    plan=visual.compile_plan(deck,script,pictures,[{'slide':1,'unit':'1.2.1','object_name':'Signal',
            'action':'reveal','purpose':'Reveal only the independent signal text'}])
    event,=plan['events']
    assert event['background']==[255,255,255]
    target=tmp_path/'animated.pptx'
    receipt=visual.author_native(deck,script,plan,target)
    assert receipt['modified_parts']==['ppt/slides/slide1.xml']
    output=Presentation(target)
    assert len(visual.presenter.native_clicks(output.slides[0]))==1
    assert output.slides[0].shapes[0].text=='Signal estimation'
    with ZipFile(deck) as before, ZipFile(target) as after:
        for name in before.namelist():
            if name not in receipt['modified_parts']:
                assert before.read(name)==after.read(name)
    with pytest.raises(ValueError,match='different deck or script'):
        visual.author_native(deck,{**script,'script_payload_sha256':'changed'},plan,tmp_path/'wrong.pptx')


def test_rejects_unverified_raster_geometry(sample):
    deck,script,pictures,_=sample
    intent={'slide':1,'unit':'1.2.1','object_name':'Signal','action':'pointer','purpose':'Locate signal',
            'observed_region':[.20,.28,.12,.09],'render_sha256':'wrong','region_label':'signal'}
    plan=visual.compile_plan(deck,script,pictures,[intent])
    assert plan['static_slides']==[1]
    assert 'matching render fingerprint' in plan['planning_review'][0]['reason']


def test_scientific_disclosure_binds_numeric_values_and_live_style(tmp_path):
    deck=Presentation()
    slide=deck.slides.add_slide(deck.slide_layouts[6])
    label=slide.shapes.add_textbox(Inches(2),Inches(2),Inches(4),Inches(1))
    label.name='APS:text:statistic'
    label.text='24%'
    slide.notes_slide.notes_text_frame.text='Preserve me'
    deck_path=tmp_path/'source.pptx'
    deck.save(deck_path)
    rendered=tmp_path/'preview.png'
    img=Image.new('RGB',(1000,750),'white')
    ImageDraw.Draw(img).text((242,234),'24%', fill='#202020')
    img.save(rendered)
    report={'final_deck_sha256':sha(deck_path),'script_payload_sha256':'source-script',
            'brief':{'language':'en-US'},'slides':[{'slide':1,'segments':[
                {'speech':'Start with the comparison.', 'purpose':'opening'},
                {'speech':'The estimate is twenty four percent.', 'purpose':'figure'},
            ]}]}
    intent={'slide':1,'unit':'1.2.1','object_id':label.shape_id,'action':'scientific_reveal',
            'scientific_role':'key_finding','value':'24%','style':'ellipse','entrance':'appear',
            'speech_anchor':'The estimate is twenty four percent.','purpose':'Disclose the supported estimate'}
    pictures={1:rendered}
    plan=visual.compile_plan(deck_path,report,pictures,[intent])
    event,=plan['events']
    assert plan['slide_states']['1']['initially_hidden']==[label.shape_id]
    assert event['parameters']['approved_value']=='24%'
    assert event['parameters']['final_visibility']=='retained'
    receipt=visual.author_native(deck_path,report,plan,tmp_path/'animated.pptx')
    installed=Presentation(tmp_path/'animated.pptx')
    assert installed.slides[0].shapes[0].text=='24%'
    assert str(installed.slides[0].shapes[0].text_frame.paragraphs[0].runs[0].font.color.rgb)=='963C1A'
    assert receipt['checked_slides'][0]['manual_clicks']==2
    assert installed.slides[0]._element.xpath('./p:timing//p:cTn[@presetID="1"]')
    assert receipt['checked_slides'][0]['styled_annotation_ids']==[label.shape_id]
    invalid=visual.compile_plan(deck_path,report,pictures,[{**intent,'value':'42%'}])
    assert not invalid['events']
    assert 'exact approved numeric value' in invalid['planning_review'][0]['reason']
    mismatch=visual.compile_plan(deck_path,report,pictures,[{**intent,'unit':'1.1.1','speech_anchor':'Start with the comparison.'}])
    assert not mismatch['events']
    assert 'both the native object and the anchored speech' in mismatch['planning_review'][0]['reason']


def test_obstructive_ellipse_falls_back_to_clear_outline(tmp_path):
    img=Image.new('RGB',(1000,800),'white')
    ImageDraw.Draw(img).rectangle((165,223,182,242),fill='black')
    out=tmp_path/'evidence.png'
    img.save(out)
    kind,rect=visual.safe_outline(out,[.22,.23,.22,.12],[255,255,255],ellipse=True)
    assert kind=='outline' and rect==[.22,.23,.22,.12]


def test_restraint_removes_competing_and_duplicate_cues(sample):
    deck,script,pictures,shape=sample
    intent={'slide':1,'unit':'1.2.1','object_id':shape,'action':'highlight',
            'speech_anchor':'signal estimate','purpose':'Connect the result to the spoken interpretation'}
    plan=visual.compile_plan(deck,script,pictures,[intent,intent])
    assert plan['focus_policy']==visual.FOCUS_POLICY
    event,=plan['events']
    assert event['parameters']['emphasis_rect'][2] < event['target'][2]
    assert 'already occupies' in plan['planning_review'][-1]['reason']


def test_restraint_checks_neighbor_and_rendered_ink(tmp_path):
    path=tmp_path/'render.png'
    image=Image.new('RGB',(1000,750),'white')
    ImageDraw.Draw(image).text((243,225),'Evidence text',fill='black')
    image.save(path)
    obj={'id':3,'name':'Evidence','kind':'text','text':'Evidence text','rect':[.2,.267,.4,.133]}
    style=visual.localized_emphasis({'action':'highlight'},obj,obj['rect'],path,[obj])
    x,y,w,h=style['emphasis_rect']
    neighbor={'id':4,'kind':'text','text':'Unrelated label','rect':[x,y-.001,w,.004]}
    with pytest.raises(ValueError,match='unrelated slide object'):
        visual.localized_emphasis({'action':'highlight'},obj,obj['rect'],path,[obj,neighbor])


def test_render_audit_rejects_spill_and_competing_attention():
    import narrated_media as media
    source=Image.new('RGB',media.SIZE,'white')
    target=[.30,.30,.10,.10]
    event={'action':'highlight','target':target,'parameters':{'emphasis_rect':target}}
    timing={'start_frame':100,'end_frame':130}
    draw=source.copy()
    box=media.fit_box(target,media.SIZE)
    ImageDraw.Draw(draw).rectangle(box,outline='#963C1A',width=4)
    assert visual.localized_execution(event,timing,[{'overlays':[{}]}],source,draw,source,media.SIZE)['passed']
    assert not visual.localized_execution(event,timing,[{'overlays':[{},{}]}],source,draw,source,media.SIZE)['passed']
    ImageDraw.Draw(draw).rectangle((30,30,95,85),fill='#A83042')
    assert not visual.localized_execution(event,timing,[{'overlays':[{}]}],source,draw,source,media.SIZE)['passed']
