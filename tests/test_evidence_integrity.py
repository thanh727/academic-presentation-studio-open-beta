import json
from pathlib import Path
import shutil
import sys

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

TOOLS = Path(__file__).resolve().parents[1] / 'plugins/academic-presentation-studio/tools'
sys.path.insert(0, str(TOOLS))
import aps
import evidence_integrity as gate
from visual_delivery import timeline


def data(path, content):
    path.write_text(content, encoding='utf-8')
    return {'path': path.name, 'sha256': aps.sha(path), 'locator': 'Synthetic approved table, row Alpha'}


@pytest.fixture
def demo(tmp_path):
    source = data(tmp_path / 'source.csv', 'group,n,d,unit\nAlpha,7,12,samples\nBeta,3,14,visits\n')
    binding = {'source': dict(source, key_column='group', key_value='Alpha'),
               'template': '{group}: {n}/{d} {unit}', 'animation': True}
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    label = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    label.text = gate.render_bound_text(tmp_path, binding)
    target = lambda sh: {'slide_id': slide.slide_id, 'shape_id': sh.shape_id}
    timeline(slide._element, [[(label.shape_id, 'appear')]])
    return deck, label, target, binding


def checked(tmp_path, deck, contract):
    path = tmp_path / 'deck.pptx'
    deck.save(path)
    return gate.check(tmp_path, path, contract, aps.verify_asset, aps.asset_path)


@pytest.mark.parametrize('fault', ['wrong_group', 'wrong_unit', 'wrong_denominator', 'missing_click'])
def test_wrong_native_result_fails(tmp_path, demo, fault):
    deck, label, target, binding = demo
    if fault == 'missing_click':
        slide = deck.slides[0]
        slide._element.remove(slide._element.xpath('./p:timing')[0])
    else:
        label.text = {'wrong_group': 'Beta: 7/12 samples', 'wrong_unit': 'Alpha: 7/12 visits',
                      'wrong_denominator': 'Alpha: 7/14 samples'}[fault]
    assert checked(tmp_path, deck, {'bindings': [dict(binding, **target(label))]})['status'] == 'failed'


def test_native_shapes_do_not_bypass_declared_evidence(tmp_path, demo):
    deck, label, target, binding = demo
    slide = deck.slides[0]
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(2), Inches(1))
    sh.text = 'Beta 14'
    shape_report = checked(tmp_path, deck, {'bindings': [dict(binding, **target(label))]})
    assert any('Bind numerical text' in issue['detail'] for issue in shape_report['findings'])
    table = slide.shapes.add_table(1, 1, 0, 0, Inches(4), Inches(1))
    table.table.cell(0, 0).text = '7/12'
    report = checked(tmp_path, deck, {'bindings': [dict(binding, **target(label))],
                                     'assets': [dict(target(table), kind='scientific_data')]})
    assert any('R/Python-rendered' in issue['detail'] for issue in report['findings'])


@pytest.mark.parametrize('engine', ['python', 'r'])
def test_runner_receipt_required_for_quantitative_picture(tmp_path, demo, engine):
    if engine == 'r' and not shutil.which('Rscript'):
        pytest.skip('Rscript unavailable')
    from argparse import Namespace
    deck, label, target, binding = demo
    csv = tmp_path / 'source.csv'
    spec = tmp_path / 'spec.json'
    spec.write_text(json.dumps({'kind': 'bar', 'x': 'group', 'y': 'n', 'width': 4, 'height': 2, 'dpi': 200}))
    evidence = tmp_path / 'production.json'
    evidence.write_text(json.dumps({'sources': {'data': dict(binding['source'], verification='Matched the synthetic approved row.')},
                                    'visual_mapping': 'Horizontal category group and bar height from n.'}))
    aps.asset(Namespace(workspace=tmp_path, data=csv, profile=aps.DEFAULT, spec=spec,
                        evidence=evidence, id='generated', engine=engine))
    folder = aps.asset_path(tmp_path, 'generated', 'v0001')
    picture = deck.slides[0].shapes.add_picture(str(folder / 'figure.png'), Inches(1), Inches(3))
    assets = [dict(target(picture), kind='scientific_data', asset='generated', version='v0001')]
    contract = {'bindings': [dict(binding, **target(label))], 'assets': assets}
    report = checked(tmp_path, deck, contract)
    assert report['status'] == 'review_pending' and len(report['verified']) == 2
    assert any(row.get('animation') for row in report['verified'])
    aps.asset(Namespace(workspace=tmp_path, data=csv, profile=aps.DEFAULT, spec=spec,
                        evidence=None, id='legacy', engine=engine))
    assets[0].update(asset='legacy')
    assert any('successful R/Python generation' in issue['detail']
               for issue in checked(tmp_path, deck, contract)['findings'])


def test_illustration_and_protected_science(tmp_path, demo):
    from PIL import Image
    deck, label, target, binding = demo
    p = tmp_path / 'concept.png'
    Image.new('RGB', (30, 30), '#159661').save(p)
    slide = deck.slides[0]
    picture = slide.shapes.add_picture(str(p), Inches(1), Inches(3))
    contract = dict(bindings=[dict(binding, **target(label))],
                    assets=[dict(target(picture), kind='scientific_illustration', rights='Local synthetic',
                                 purpose='Concept placeholder', source={'path': p.name, 'sha256': aps.sha(p),
                                                                       'locator': 'Synthetic concept illustration'})])
    assert checked(tmp_path, deck, contract)['status'] == 'review_pending'
    protected = dict(protected_content=[{'topic': 'experimental scope', 'slide_id': slide.slide_id,
                                         'slide_phrase': 'Alpha', 'script_phrase': 'only in the tested samples',
                                         'source': binding['source']}])
    slides = {slide.slide_id: gate.slide_shapes(slide)}
    scripts = {slide.slide_id: 'An important result, only in the tested samples.'}
    gate.content_checks(tmp_path, protected, slides, scripts, {})
    with pytest.raises(ValueError, match='Required scientific content',):
        gate.content_checks(tmp_path, protected, slides, {slide.slide_id: 'An important result.'}, {})


def test_creative_and_scientific_gates_cannot_compensate(tmp_path, demo):
    deck, label, target, binding = demo
    path = tmp_path / 'deck.pptx'
    deck.save(path)
    header = data(tmp_path / 'slide.png', 'Synthetic render stand-in')
    pdf = data(tmp_path / 'preview.pdf', 'Synthetic PDF stand-in')
    render = tmp_path / 'render-manifest.json'
    render.write_text(json.dumps({'deck_sha256': aps.sha(path), 'pdf_sha256': pdf['sha256'],
                                  'slides': [header]}))
    report = tmp_path / 'presenter.json'
    report.write_text(json.dumps({'final_deck_sha256': aps.sha(path),
                                  'slides': [{'segments': [{'speech': 'The fraction applies to Alpha samples.'}]}]}))
    protected = {'topic': 'Alpha result', 'slide_phrase': '7/12', 'script_phrase': 'Alpha samples',
                 'slide_id': deck.slides[0].slide_id, 'source': binding['source']}
    contract = {'bindings': [dict(binding, **target(label))], 'protected_content': [protected],
                'review': {'deck_sha256': aps.sha(path), 'render_sha256': aps.sha(render),
                           'presenter_sha256': aps.sha(report),
                           'scientific': {'outcome': 'pass', 'observations': 'Checked the declared source.'},
                           'creative': {'outcome': 'fail', 'observations': 'Observed crowding.',
                                        'inspected_slides': [1]}}}
    def run():
        return gate.check(tmp_path, path, contract, aps.verify_asset, aps.asset_path,
                          render_manifest=render, presenter_manifest=report)
    result = run()
    assert (result['status'], result['scientific'], result['creative']) == ('review_pending', 'pass', 'pending')
    contract['review']['creative']['outcome'] = 'pass'
    contract['review']['scientific']['outcome'] = 'fail'
    assert run()['status'] == 'review_pending'
    contract['review']['scientific']['outcome'] = 'pass'
    assert run()['status'] == 'passed'


def test_render_review_checks_page_order_and_provenance(tmp_path):
    first = data(tmp_path / 'slide-01.png', 'first')
    second = data(tmp_path / 'slide-02.png', 'second')
    pdf = data(tmp_path / 'preview.pdf', 'complete sequence')
    render = tmp_path / 'render-manifest.json'
    manifest = {'slides': [first, second], 'pdf_sha256': pdf['sha256']}
    assert gate.checked_render_pages(render, manifest, 2, numbered=True) == [first, second]
    layers = {'modality': 'same_context_render', 'sequence': {'rhythm': 'Result follows method.',
              'continuity': 'Categories keep their mapping.'}, 'slides': [
                  {'slide': i, 'render_sha256': page['sha256'], 'observation': 'Checked the labels.',
                   'open_issues': []} for i, page in enumerate(manifest['slides'], 1)]}
    assert gate.review_layers(layers, manifest['slides'])
    layers['slides'][1]['render_sha256'] = first['sha256']
    assert not gate.review_layers(layers, manifest['slides'])
    with pytest.raises(ValueError, match='repeats'):
        gate.checked_render_pages(render, dict(manifest, slides=[first, first]), 2, numbered=True)
    with pytest.raises(ValueError, match='presentation order'):
        gate.checked_render_pages(render, dict(manifest, slides=[second, first]), 2, numbered=True)


def test_replay_rejects_changed_progressive_action(tmp_path):
    from visual_delivery import author_native

    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    label = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    label.text = 'Alpha: 7/12 samples'
    source = tmp_path / 'base.pptx'
    deck.save(source)
    script = {'script_payload_sha256': 'test-script'}
    action = {'slide': 1, 'unit': '1.1.1', 'target_id': label.shape_id, 'action': 'reveal',
              'id': 'show', 'parameters': {'entrance': 'appear'}}
    plan = {'deck_sha256': aps.sha(source), 'script_sha256': 'test-script', 'events': [action]}
    plan_entry = data(tmp_path / 'plan.json', json.dumps(plan))
    animated = tmp_path / 'animated.pptx'
    author_native(source, script, plan, animated)
    assert gate.replay_native_delivery(tmp_path, animated, source, script, plan_entry, {}) == plan
    changed = tmp_path / 'changed.pptx'
    altered = dict(plan, events=[dict(action, parameters={'entrance': 'fade'})])
    author_native(source, script, altered, changed)
    with pytest.raises(ValueError, match='differs from the approved progressive states'):
        gate.replay_native_delivery(tmp_path, changed, source, script, plan_entry, {})


def test_registered_picture_cannot_be_reclassified_as_illustration(tmp_path, demo):
    from argparse import Namespace
    deck, label, target, binding = demo
    spec = tmp_path / 'spec.json'
    spec.write_text(json.dumps({'kind': 'bar', 'x': 'group', 'y': 'n', 'width': 4, 'height': 2, 'dpi': 200}))
    aps.asset(Namespace(workspace=tmp_path, data=tmp_path / 'source.csv', profile=aps.DEFAULT, spec=spec,
                        evidence=None, id='generated', engine='python'))
    image = aps.asset_path(tmp_path, 'generated', 'v0001') / 'figure.png'
    sh = deck.slides[0].shapes.add_picture(str(image), Inches(1), Inches(3))
    sh.name = 'APS:asset:generated:v0001'
    asset = dict(target(sh), kind='scientific_illustration', purpose='Reference illustration', rights='Local synthetic',
                 source={'path': str(image.relative_to(tmp_path)), 'sha256': aps.sha(image), 'locator': 'Fixture'})
    result = checked(tmp_path, deck, {'bindings': [dict(binding, **target(label))], 'assets': [asset]})
    assert any('cannot use an illustration' in issue['detail'] for issue in result['findings'])


def test_progressive_picture_cannot_change_placement_or_crop(tmp_path):
    from PIL import Image
    import presenter

    image = tmp_path / 'figure.png'
    Image.new('RGB', (100, 60), 'black').save(image)
    original = Presentation()
    slide = original.slides.add_slide(original.slide_layouts[5])
    slide.shapes.title.text = 'Synthetic evidence'
    source = slide.shapes.add_picture(str(image), Inches(1), Inches(2))
    source.name = 'APS:asset:evidence:v0001'
    progressive = Presentation()
    state = progressive.slides.add_slide(progressive.slide_layouts[5])
    state.shapes.title.text = 'Synthetic evidence'
    picture = state.shapes.add_picture(str(image), Inches(1), Inches(2))
    picture.name = source.name
    assert presenter.delivery_map(original, progressive) == [[0]]
    picture.crop_left = 0.2
    with pytest.raises(ValueError, match='states do not match'):
        presenter.delivery_map(original, progressive)
