import json
from pathlib import Path
import shutil
import sys

import pytest
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'plugins/academic-presentation-studio/tools'))
from director import runtime_readiness, sha
from evidence_integrity import illustration_check
import narration
import narrated_media as media
from projection import revision_preview


def test_runtime_reports_missing_optional_tools_without_blocking_probe(monkeypatch):
    monkeypatch.setattr(shutil,'which',lambda name:None)
    result=runtime_readiness('missing font for APS maturity fixture')
    assert result['core']['author']['status']=='unavailable'
    assert result['optional']['manim']['status']=='unavailable'
    assert result['optional']['SEB']['status']=='authorization_required'


def test_illustration_needs_visible_boundary_and_fingerprinted_evidence(tmp_path):
    original=tmp_path/'literature.md'
    original.write_text('Prepared educational evidence about a possible mechanism.')
    card=Presentation()
    slide=card.slides.add_slide(card.slide_layouts[6])
    label=slide.shapes.add_textbox(Inches(1),Inches(1),Inches(5),Inches(1))
    label.text='Conceptual illustration'
    contract={'origin':'authored_diagram','visible_label':label.text,'producer':'Test implementation',
              'boundary':'Mechanism under study','review_observation':'Reviewed the proposed direction.',
              'relationships':[{'depiction':'A possible path','status':'hypothetical',
                  'visible_qualifier':'Proposed relationship','source':{'path':original.name,'sha256':sha(original),
                                                                      'locator':'Test source paragraph'}}]}
    with pytest.raises(ValueError,match='hypothetical relationship on the slide'):
        illustration_check(tmp_path,contract,slide,{})
    label.text+=' · Proposed relationship'
    illustration_check(tmp_path,contract,slide,{})
    original.write_text('Changed document')
    with pytest.raises(ValueError,match='fingerprint changed'):
        illustration_check(tmp_path,contract,slide,{})


def test_preview_detects_notes_without_unchanged_slide_images(tmp_path):
    def create_render(deck,folder):
        folder.mkdir()
        page=folder/'slide-1.png'
        Image.new('RGB',(400,225),'white').save(page)
        pdf=folder/'preview.pdf'
        pdf.write_bytes(b'binary fixture')
        (folder/'render-manifest.json').write_text(json.dumps({
            'deck_sha256':sha(deck),'pdf_sha256':sha(pdf),'slides':[{'path':page.name,'sha256':sha(page)}]}))

    card=Presentation()
    slide=card.slides.add_slide(card.slide_layouts[6])
    before,after=tmp_path/'before.pptx',tmp_path/'after.pptx'
    slide.notes_slide.notes_text_frame.text='Original technical note'
    card.save(before)
    slide.notes_slide.notes_text_frame.text='Revised technical note'
    card.save(after)
    before_render,after_render=tmp_path/'before',tmp_path/'after'
    create_render(before,before_render)
    create_render(after,after_render)
    result=revision_preview(before,after,before_render,after_render,tmp_path/'preview')
    assert result['changes'][0]['changes']==['notes']
    with pytest.raises(ValueError,match='different deck'):
        revision_preview(after,before,before_render,after_render,tmp_path/'stale')


def test_motion_rejects_quantitative_or_stale_cues(tmp_path):
    input_file=tmp_path/'source.txt'
    input_file.write_text('Approved conceptual sequence')
    src={'path':input_file.name,'sha256':sha(input_file)}
    motion={'kind':'conceptual','purpose':'Explain sequence','speech_anchor':'Follow the path.',
            'boundary':'The path has no quantitative meaning.','review_observation':'Reviewed visual states.',
            'source':src,'renderer':src,'before_sha256':sha(input_file),'after_sha256':sha(input_file)}
    cue={'seconds':1,'scope':'progressive_state'}
    segment={'speech':'Follow the path.'}
    with pytest.raises(ValueError,match='conceptual clip'):
        narration.scientific_transition(tmp_path,dict(motion,kind='quantitative'),{},2,segment,cue)
    with pytest.raises(ValueError,match='upcoming approved speech'):
        narration.scientific_transition(tmp_path,motion,{},2,{'speech':'Unrelated text.'},cue)
    with pytest.raises(ValueError,match='different pair'):
        narration.scientific_transition(tmp_path,dict(motion,before_sha256='stale'),{1:input_file,2:input_file},2,segment,cue)
