import json,os,shutil,subprocess,sys,zipfile
from pathlib import Path
import pytest
from pptx import Presentation
from pptx.util import Inches
from PIL import Image
ROOT=Path(__file__).resolve().parents[1]
PLUGIN=ROOT/'plugins/academic-presentation-studio';CLI=PLUGIN/'tools/aps.py'
sys.path.insert(0,str(PLUGIN/'tools'))
import aps

def invoke(*args,ok=True):
    r=subprocess.run([sys.executable,str(CLI),*map(str,args)],capture_output=True,text=True)
    if ok:
        assert r.returncode==0,r.stderr
        return json.loads(r.stdout)
    assert r.returncode!=0,r.stdout
    return r

@pytest.fixture(scope='session')
def demo(tmp_path_factory):
    w=tmp_path_factory.mktemp('demo')
    r=subprocess.run([sys.executable,str(ROOT/'examples/demo.py'),'--workspace',str(w)],capture_output=True,text=True)
    assert r.returncode==0,r.stderr
    return w

@pytest.fixture
def copy_demo(demo,tmp_path):
    return Path(shutil.copytree(demo,tmp_path/'copy'))

def test_manifest_and_skills():
    p=json.loads((PLUGIN/'plugin.json').read_text());q=json.loads((PLUGIN/'.codex-plugin/plugin.json').read_text())
    assert p['version']==q['version']=='0.4.2'
    assert len(list((PLUGIN/'skills').glob('*/SKILL.md')))==7
    for d in (PLUGIN/'skills').iterdir():assert (d/'agents/openai.yaml').is_file()

def test_deck_has_five_slides(demo):
    assert len(Presentation(demo/'demo.pptx').slides)==5
    assert json.loads((demo/'qa.json').read_text())['status']=='technical_checks_pass'

def test_assets_shared_profile(demo):
    results=[aps.verify_asset(demo,i,'v0001') for i in ('fig-groups','fig-series','table-values')]
    assert all(x['status']=='integrity_ok' for x in results)
    assert len({x['manifest']['design_sha256'] for x in results})==1
    for x in results:
        m=x['manifest'];d=aps.asset_path(demo,m['asset_id'],m['version'])
        with Image.open(d/'figure.png') as im:assert list(im.size)==m['size_pixels']

def test_profile_extraction_candidate(demo):
    p=json.loads((demo/'candidate_profile.json').read_text())
    assert p['font']=='Liberation Sans' and p['title_pt']==32 and p['body_pt']==22
    assert p['approval']=='candidate_unapproved'
    with pytest.raises(ValueError,match='approve'):aps.profile(demo/'candidate_profile.json')

def test_trace_exact(demo):
    r=invoke('trace','--workspace',demo,'--deck',demo/'demo.pptx','--slide',2,'--shape',3)
    assert r['status']=='registered_integrity_ok'
    assert r['matches'][0]['manifest']['source']['path']=='reported_values.csv'

def test_design_only(demo):
    a=aps.verify_asset(demo,'fig-groups','v0001')['manifest'];b=aps.verify_asset(demo,'fig-groups','v0002')['manifest']
    assert a['result_sha256']==b['result_sha256'] and a['spec_sha256']==b['spec_sha256']
    assert a['design_sha256']!=b['design_sha256'] and a['files']['output']['sha256']!=b['files']['output']['sha256']
    assert a['files']['renderer']['sha256']==b['files']['renderer']['sha256']

def test_only_target_slide_changes(demo):
    with zipfile.ZipFile(demo/'demo.pptx') as a,zipfile.ZipFile(demo/'demo_updated.pptx') as b:
        changes={n for n in a.namelist() if a.read(n)!=b.read(n)}
        assert changes=={'ppt/slides/slide2.xml','ppt/slides/_rels/slide2.xml.rels'}
        new=set(b.namelist())-set(a.namelist());assert len(new)==1 and next(iter(new)).startswith('ppt/media/aps-')
    assert aps.sha(demo/'demo.pptx')==json.loads((demo/'inspection.json').read_text())['deck_sha256']

def test_data_tamper(copy_demo):
    p=copy_demo/'reported_values.csv';p.write_text(p.read_text().replace('0.71','0.81'))
    r=aps.verify_asset(copy_demo,'fig-groups','v0001');assert r['status']=='integrity_failed' and any('source data changed' in x for x in r['errors'])

def test_image_tamper(copy_demo):
    d=aps.asset_path(copy_demo,'fig-groups','v0001');(d/'figure.png').write_bytes(b'bad')
    assert aps.verify_asset(copy_demo,'fig-groups','v0001')['status']=='integrity_failed'

def test_manifest_tamper(copy_demo):
    d=aps.asset_path(copy_demo,'fig-groups','v0001');p=d/'manifest.json';p.write_text(p.read_text()+' ')
    assert 'manifest hash mismatch' in aps.verify_asset(copy_demo,'fig-groups','v0001')['errors']

def test_source_missing(copy_demo):
    (copy_demo/'reported_values.csv').unlink();assert aps.verify_asset(copy_demo,'fig-groups','v0001')['status']=='integrity_failed'

def test_outside_workspace(demo):
    with pytest.raises(ValueError,match='outside'):aps.in_workspace(demo,'../not_allowed.csv',exists=False)

def test_unsupported_plot(demo):
    with pytest.raises(ValueError,match='Unsupported'):aps.figure.validate_spec(demo/'reported_values.csv',{'kind':'model_fit'})

def test_no_overwrite(demo):
    invoke('build','--workspace',demo,'--spec',demo/'deck.json','--profile',demo/'profile.json','--out',demo/'demo.pptx',ok=False)
    invoke('replace','--workspace',demo,'--deck',demo/'demo.pptx','--slide',2,'--shape',3,'--asset','fig-groups','--version','v0002','--out',demo/'demo.pptx',ok=False)

def test_wrong_asset_refused(demo,tmp_path):
    invoke('replace','--workspace',demo,'--deck',demo/'demo.pptx','--slide',2,'--shape',3,'--asset','fig-series','--version','v0001','--out',tmp_path/'bad.pptx',ok=False)
    assert not (tmp_path/'bad.pptx').exists()

def test_overlap_gate(demo,tmp_path):
    spec=json.loads((demo/'deck.json').read_text());spec['slides'][0]['blocks'][1]['y']=2
    path=tmp_path/'spec.json';path.write_text(json.dumps(spec))
    r=invoke('build','--workspace',demo,'--spec',path,'--profile',demo/'profile.json','--out',tmp_path/'bad.pptx',ok=False)
    assert 'Overlapping' in r.stderr

def test_out_of_bounds_gate():
    with pytest.raises(ValueError,match='bounds'):aps.positive_box({'x':12,'y':1,'w':3,'h':2})

def test_text_overflow(demo):
    p=aps.profile(demo/'profile.json')
    with pytest.raises(ValueError):aps.text_fits({'role':'body','text':'Large sentence '*40,'w':2,'h':.2},p)

def test_profile_mismatch_gate(demo,tmp_path):
    r=invoke('build','--workspace',demo,'--spec',demo/'deck.json','--profile',demo/'profile_restyle.json','--out',tmp_path/'bad.pptx',ok=False)
    assert 'profile differs' in r.stderr

def test_legacy_image_only_not_source(demo,tmp_path):
    image=tmp_path/'legacy.png';shutil.copyfile(aps.asset_path(demo,'fig-groups','v0001')/'figure.png',image)
    p=Presentation();s=p.slides.add_slide(p.slide_layouts[6]);shape=s.shapes.add_picture(str(image),Inches(1),Inches(1),width=Inches(6.4));deck=tmp_path/'legacy.pptx';p.save(deck)
    result=invoke('trace','--workspace',tmp_path,'--deck',deck,'--slide',1,'--shape',shape.shape_id)
    assert result['status']=='legacy_image_match_no_source' and result['image_candidates']==['legacy.png']

def test_untraceable(demo,tmp_path):
    shutil.copyfile(demo/'demo.pptx',tmp_path/'legacy.pptx')
    r=invoke('trace','--workspace',tmp_path,'--deck',tmp_path/'legacy.pptx','--slide',2,'--shape',3)
    assert r['status']=='untraceable'

def test_reviewed_external_script(copy_demo):
    w=copy_demo;shutil.copyfile(ROOT/'examples/custom_plot.py',w/'custom.py');(w/'inputs.json').write_text('{"results":"reported_series.csv"}')
    args=('script-asset','--workspace',w,'--id','custom','--script','custom.py','--inputs',w/'inputs.json','--spec',w/'line.json','--profile',w/'profile.json')
    invoke(*args,ok=False)
    r=invoke(*args,'--approved-script');assert r['version']=='v0001'
    v=aps.verify_asset(w,'custom','v0001');assert v['status']=='integrity_ok' and v['manifest']['engine']=='external-python'
    assert v['manifest']['sources'][0]['path']=='reported_series.csv'

@pytest.mark.skipif(not shutil.which('Rscript'),reason='Rscript not installed in test environment')
def test_r_engine(copy_demo):
    w=copy_demo;r=invoke('asset','--workspace',w,'--id','r-plot','--data','reported_values.csv','--spec',w/'bar.json','--profile',w/'profile.json','--engine','r')
    assert aps.verify_asset(w,'r-plot',r['version'])['status']=='integrity_ok'


def test_approved_png_import_and_tamper(copy_demo):
    work = copy_demo
    original = work / 'original.png'
    shutil.copyfile(aps.asset_path(work, 'fig-groups', 'v0001') / 'figure.png', original)
    args = ('import-image', '--workspace', work, '--id', 'approved', '--image', 'original.png',
            '--profile', work / 'profile.json', '--source-label', 'Synthetic Figure 3')
    invoke(*args, '--width', '12', ok=False)
    result = invoke(*args, '--width', '6.4')
    manifest = aps.verify_asset(work, 'approved', result['version'])['manifest']
    assert manifest['engine'] == 'imported-png'
    assert 'renderer' not in manifest['files']
    assert manifest['source']['citation'] == 'Synthetic Figure 3'
    assert result['sha256'] == aps.sha(original) == aps.sha(Path(result['path']) / 'figure.png')
    original.write_bytes(original.read_bytes() + b'changed')
    assert aps.verify_asset(work, 'approved', result['version'])['status'] == 'integrity_failed'


@pytest.fixture
def reviewed_deck(copy_demo):
    work = copy_demo
    spec = {'language': 'vi-VN', 'slides': [{
        'blocks': [
            {'type': 'text', 'role': 'title', 'text': 'Độ đồng thuận ở tập minh họa', 'x': .6, 'y': .4, 'w': 12, 'h': .7},
            {'type': 'text', 'role': 'body', 'text': 'Có 9/12 cặp (75,0%) trong ví dụ H. pylori.',
             'italics': ['H. pylori'], 'x': .6, 'y': 1.2, 'w': 12, 'h': .5},
            {'type': 'asset', 'id': 'fig-groups', 'version': 'v0001',
             'alt': 'Hình tổng hợp điểm số minh họa.', 'x': .6, 'y': 2, 'w': 6.4, 'h': 3.6},
            {'type': 'text', 'role': 'caption', 'text': 'Dữ liệu minh họa.', 'x': .6, 'y': 6.6, 'w': 12, 'h': .4},
        ],
        'notes': 'Synthetic report · Table 1',
        'review': {
            'section': 'main', 'kind': 'result',
            'sources': [{'source': 'Synthetic report', 'locator': 'Table 1'}],
            'evidence': [{'label': 'Concordance', 'display': '9/12', 'numerator': 9, 'denominator': 12, 'percent': '75,0'}],
            'limits': ['Dữ liệu minh họa.'],
        },
    }]}
    asset = aps.verify_asset(work, 'fig-groups', 'v0001')['manifest']
    spec['slides'][0]['blocks'][2]['w'], spec['slides'][0]['blocks'][2]['h'] = asset['size_inches']
    spec_path = work / 'review-spec.json'
    aps.dump(spec_path, spec)
    deck = work / 'reviewed.pptx'
    profile = work / 'profile.json'
    invoke('build', '--workspace', work, '--profile', profile, '--spec', spec_path, '--out', deck)
    return work, spec_path, deck, profile


def test_academic_review_flags_mismatches(reviewed_deck):
    work, spec_path, deck, profile = reviewed_deck
    original = Presentation(deck)
    runs = original.slides[0].shapes[1].text_frame.paragraphs[0].runs
    assert any(run.text == 'H. pylori' and run.font.italic for run in runs)
    assert all(run['language'] == 'vi-VN' for run in aps.inspect_deck(deck)['slides'][0]['shapes'][1]['runs'])
    spec = aps.read_json(spec_path)
    slide = spec['slides'][0]
    slide['review']['evidence'][0]['numerator'] = 8
    slide['review']['limits'] = ['Giới hạn không xuất hiện.']
    slide['review']['sources'][0]['locator'] = 'Wrong table'
    slide['blocks'][2].pop('alt')
    aps.dump(spec_path, spec)
    result = invoke('review', '--workspace', work, '--deck', deck, '--profile', profile, '--spec', spec_path, '--strict', ok=False)
    findings = {row['code'] for row in json.loads(result.stdout)['findings']}
    assert {'ratio_mismatch', 'limit_not_visible', 'source_missing_from_notes', 'missing_or_changed_alt', 'missing_render'} <= findings


@pytest.mark.skipif(not (shutil.which('soffice') or shutil.which('libreoffice')) or
                    not shutil.which('pdftotext') or not shutil.which('pdftoppm'), reason='Requires LibreOffice and Poppler')
def test_rendered_academic_review_is_bound_to_deck(reviewed_deck):
    work, spec_path, deck, profile = reviewed_deck
    render = work / 'render-evidence'
    invoke('render', '--deck', deck, '--out', render, '--evidence')
    args = ('review', '--workspace', work, '--deck', deck, '--profile', profile,
            '--spec', spec_path, '--render-dir', render, '--strict')
    result = invoke(*args)
    assert result['status'] == 'academic_checks_pass'
    assert result['render_verified']
    assert (render / 'preview.pdf').is_file()
    picture = next(render.glob('slide-*.png'))
    picture.write_bytes(picture.read_bytes() + b'changed')
    assert 'fingerprint mismatch' in invoke(*args, ok=False).stderr


def test_interval_asset_requires_and_preserves_reported_bounds(copy_demo):
    work = copy_demo
    data = work / 'intervals.csv'
    data.write_text('group,value,lo,hi,display\nA,40,30,51,40% (30–51)\nB,73,62,81,73% (62–81)\n')
    spec = work / 'interval.json'
    aps.dump(spec, {'kind': 'interval', 'x': 'group', 'y': 'value', 'lower': 'lo', 'upper': 'hi',
                    'display': 'display', 'limits': [0, 100], 'percent_axis': True, 'width': 8, 'height': 3.4})
    args = ('asset', '--workspace', work, '--id', 'intervals', '--data', 'intervals.csv',
            '--spec', spec, '--profile', work / 'profile.json')
    result = invoke(*args)
    manifest = aps.verify_asset(work, 'intervals', result['version'])['manifest']
    assert manifest['result_sha256'] == aps.sha(data)
    data.write_text('group,value,lo,hi,display\nA,40,65,75,40% (30–51)\n')
    assert 'within its interval' in invoke(*args, ok=False).stderr


def test_semantic_title_and_mixed_reading_order(reviewed_deck):
    work, spec_path, _, profile = reviewed_deck
    spec = aps.read_json(spec_path)
    slide = spec['slides'][0]
    slide['reading_order'] = [1, 3, 2, 4]
    output = work / 'reordered.pptx'
    aps.dump(spec_path, spec)
    invoke('build', '--workspace', work, '--profile', profile, '--spec', spec_path, '--out', output)
    shapes = aps.inspect_deck(output)['slides'][0]['shapes']
    assert shapes[0]['native_title'] is True
    assert 'image' in shapes[1] and shapes[2]['role'] == 'body'
    slide['reading_order'] = [3, 1, 2, 4]
    aps.dump(spec_path, spec)
    result = invoke('build', '--workspace', work, '--profile', profile, '--spec', spec_path,
                    '--out', work / 'invalid.pptx', ok=False)
    assert 'start with the slide title' in result.stderr


def test_raster_audit_uses_display_size_and_reports_uncertain_text():
    from raster_review import assess_labels, measured_words
    header = 'level\tleft\ttop\twidth\theight\tconf\ttext\n'
    words = measured_words(header + '5\t10\t20\t40\t50\t94\tPCR\n5\t10\t80\t10\t5\t21\tartefact\n')
    assert len(words) == 1
    assert assess_labels(words, .33, 18)['small_examples'][0]['displayed_ink_px'] == 16.5
    assert assess_labels(words, .40, 18)['small_word_count'] == 0


def test_director_claim_routing_and_scope(tmp_path):
    from director import plan
    cache = tmp_path/'plugins'
    seb = cache/'local'/'seb'/'1.2.3'/'skills'/'seb'
    seb.mkdir(parents=True)
    (seb/'SKILL.md').write_text('# Synthetic skill path test')
    work = tmp_path.resolve()
    (work/'results.csv').write_text('group,value\nA,5\n')
    claim = 'Use a single idea per slide.'
    context = {
        'brief': {'purpose': 'Teach mock science', 'audience': 'Biologists', 'design_preference': 'Plain',
                  'central_message': 'The audience should read a single idea.', 'duration_minutes': 8},
        'claims': [{'id': 'one', 'kind': 'literature', 'text': claim, 'reference': 'reference'},
                   {'id': 'two', 'kind': 'existing_result', 'text': 'Group A has a value of 5.',
                    'source': 'results.csv', 'locator': 'row 2'},
                   {'id': 'three', 'kind': 'expert', 'text': 'Assess a proposed method.'},
                   {'id': 'four', 'kind': 'new_method', 'text': 'Consider a specialized method.'}],
        'references': [{'id': 'reference', 'title': 'Ten simple rules for effective presentation slides',
                        'url': 'https://doi.org/10.1371/journal.pcbi.1009554', 'doi': '10.1371/journal.pcbi.1009554',
                        'locator': 'Rule 1', 'verification': 'publication_and_support_checked', 'supports': claim}],
        'slides': [{'id': 'slide', 'title': 'One idea', 'purpose': 'background', 'claims': ['one', 'two']}],
    }
    result = plan(context, work, cache)
    assert result['status'] == 'evidence_pending'
    assert [r['status'] for r in result['evidence_ledger']] == [
        'supported', 'supported', 'needs_expert', 'needs_authorized_analysis']
    assert len([task for task in result['task_routing'] if task['kind'] == 'skill']) == 5
    assert result['optional_capabilities']['SEB']['status'] == 'discovered'
    assert result['optional_capabilities']['BSS']['status'] == 'unavailable'
    assert result['task_routing'][-2]['status'] == 'awaiting_authorized_review'
    context['references'][0]['supports'] = 'This does not support the exact claim.'
    assert plan(context, work, cache)['evidence_ledger'][0]['status'] == 'needs_evidence'


def test_bounded_computation_is_reproducible_and_preserves_inputs(tmp_path):
    from director import compute
    source = tmp_path/'synthetic.csv'
    source.write_text('group,value\nA,1.1\nA,2.3\nB,6.2\n')
    original = aps.sha(source)
    spec = {'claim_id': 'group_values', 'method': 'mean', 'column': 'value', 'group_by': 'group'}
    result = compute(tmp_path.resolve(), 'synthetic.csv', spec, 'computed.json')
    report = aps.read_json(result['report'])
    assert report['results'] == [{'group': 'A', 'rows': 2, 'value': '1.7'},
                                 {'group': 'B', 'rows': 1, 'value': '6.2'}]
    assert report['provenance']['input_sha256'] == aps.sha(source) == original
    assert result['output_sha256'] == aps.sha(result['report'])
    with pytest.raises(ValueError, match='new result'):
        compute(tmp_path.resolve(), 'synthetic.csv', spec, '../computed.json')
    with pytest.raises(ValueError, match='count, sum or mean'):
        compute(tmp_path.resolve(), 'synthetic.csv', dict(spec, method='regression'), 'blocked.json')


def test_native_annotation_and_separate_delivery_spec(reviewed_deck):
    from presentation_features import progressive_spec
    work, spec_path, original, profile = reviewed_deck
    spec = aps.read_json(spec_path)
    slide = spec['slides'][0]
    notes = dict(asset='fig-groups', version='v0001', region=[.2, .2, .3, .3], label='Inspect this reported result.')
    slide['annotations'] = [dict(notes, id='highlight', kind='outline'),
                            dict(notes, id='zoom', kind='inset', box={'x': 8, 'y': 2, 'w': 2.56, 'h': 1.72})]
    slide['delivery_steps'] = [
        {'show': [1, 2, 3], 'narration': 'First read the comparison.'},
        {'show': [1, 2, 3, 4], 'annotations': ['highlight', 'zoom'], 'narration': 'Now explain the highlighted area.'}]
    delivery = progressive_spec(spec)
    assert len(delivery['slides']) == 2 and delivery['delivery_mode'] == 'progressive_slides'
    assert delivery['slides'][0]['annotations'] == []
    assert len(spec['slides']) == 1
    aps.dump(spec_path, spec)
    deck = work/'annotated.pptx'
    invoke('build', '--workspace', work, '--profile', profile, '--spec', spec_path, '--out', deck)
    before = aps.inspect_deck(original)['slides'][0]['shapes']
    after = aps.inspect_deck(deck)['slides'][0]['shapes']
    source_image, inset_image = [s for s in after if 'image' in s]
    assert source_image['image']['sha256'] == inset_image['image']['sha256'] == before[2]['image']['sha256']
    assert inset_image['image']['crop'] == pytest.approx([.2, .2, .5, .5], abs=.0004)
    assert any(s['name'].endswith('highlight:outline') and 'image' not in s for s in after)
    with pytest.raises(ValueError, match='retain the title'):
        slide['delivery_steps'][0]['show'] = [2, 3]
        progressive_spec(spec)


def test_projection_uses_letterbox_and_viewing_distance():
    from projection import assess
    info = {'deck_sha256': 'mock', 'size_inches': [40/3, 7.5], 'slides': [
        {'number': 1, 'shapes': [{'role': 'body', 'runs': [{'font': 'Liberation Sans', 'size_pt': 20, 'bold': False}]}]}]}
    venue = {'resolution_px': [1280, 1024], 'screen_height_m': 3, 'farthest_viewer_m': 12}
    report = assess(info, {'mode': 'conference', 'venue': venue})
    assert report['effective_slide_height_px'] == 720
    assert report['native'][0]['status'] == 'inspect'
    venue['farthest_viewer_m'] *= 2
    far = assess(info, {'mode': 'conference', 'venue': venue})
    assert far['native'][0]['estimated_arcmin'] == pytest.approx(report['native'][0]['estimated_arcmin']/2, abs=.02)
    with pytest.raises(ValueError, match='must match'):
        assess(info, {'venue': venue}, {'deck_sha256': 'obsolete', 'display_height_px': 720})


def test_blind_audience_packet_and_targeted_rereview(tmp_path):
    from audience import packet, revision
    w = tmp_path.resolve()
    (w/'render').mkdir()
    image = w/'render'/'slide-1.png'
    Image.new('RGB', (100, 50)).save(image)
    aps.dump(w/'render'/'render-manifest.json', {'slides': [{'path': image.name, 'sha256': aps.sha(image)}]})
    aps.dump(w/'narration.json', {
        'role': 'general-academic', 'background': 'Academic audience', 'venue': 'Seminar', 'duration_minutes': 5,
        'answers': 'Director-only material', 'slides': [{'slide': 1, 'narration': 'Read the chart.'}],
    })
    bundle = packet(w, 'render', 'narration.json', 'audience')
    assert bundle['slides'] == 1
    assert 'answers' not in aps.read_json(w/'audience'/'audience.json')
    (w/'draft.pptx').write_bytes(b'draft')
    (w/'revised.pptx').write_bytes(b'revised')
    record = {'draft': 'draft.pptx', 'draft_sha256': aps.sha(w/'draft.pptx'), 'revised': 'revised.pptx',
              'feedback': 'feedback.json', 'cycle': 1, 'comparison': 'The audience misunderstood the denominator.',
              'decisions': [{'id': 'issue', 'decision': 'accepted', 'reason': 'Add the denominator to the slide.'}]}
    aps.dump(w/'feedback.json', {'role': 'general-academic', 'mode': 'single_model_role_simulation',
             'reviewed_deck_sha256': record['draft_sha256'],
             'reconstruction': dict(question='Question', importance='Why', findings='Finding', evidence='Chart', take_home='Takeaway'),
             'issues': [{'id': 'issue', 'severity': 'critical', 'slide': 1, 'issue': 'Denominator',
                         'evidence': 'Slide 1', 'impact': 'Misreads the chart.', 'recommendation': 'Show the denominator.'}]})
    assert revision(w, record)['status'] == 'blocked'
    record['targeted_rereview'] = {'resolved': ['issue'], 'revised_sha256': aps.sha(w/'revised.pptx'),
                                   'evidence': 'Reconstructed the corrected denominator.'}
    assert revision(w, record)['status'] == 'review_complete'


@pytest.mark.skipif(not shutil.which('tesseract'), reason='Requires local Tesseract')
def test_raster_cli_binds_ocr_to_exact_deck(demo):
    report = invoke('raster-audit', '--deck', demo/'demo.pptx')
    assert report['deck_sha256'] == aps.sha(demo/'demo.pptx')
    assert len(report['slides']) == 5
    assert any(image.get('word_count', 0) > 0 for slide in report['slides'] for image in slide['assets'])


@pytest.fixture
def heterogeneous_pptx(tmp_path):
    from pptx.chart.data import ChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.util import Pt

    path = tmp_path / 'standalone.pptx'
    deck = Presentation()
    deck.slide_width = Inches(40 / 3)
    deck.slide_height = Inches(7.5)
    for number in range(3):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor.from_string(('FFFFFF','FAFAFA','F8F8F8')[number])
        title = slide.shapes.add_textbox(Inches(.65 if number < 2 else .80), Inches(.30), Inches(11), Inches(.95))
        title.name = 'APS:text:title'
        run = title.text_frame.paragraphs[0].add_run()
        run.text = ['One result per group', 'Exact values and source', 'Notes and timing remain'][number]
        run.font.name = ('Liberation Sans', 'DejaVu Sans', 'Liberation Sans')[number]
        run.font.size = Pt((32, 29, 32)[number])
        run.font.bold = True
        run.font.color.rgb = RGBColor.from_string('204C66')
        slide.notes_slide.notes_text_frame.text = f'Speaker notes for slide {number+1}.'
        caption = slide.shapes.add_textbox(Inches(.65), Inches(6.4), Inches(9), Inches(.63))
        caption.name = 'APS:text:caption'
        cap = caption.text_frame.paragraphs[0].add_run()
        cap.text = 'Example link and citation, p. 42'
        cap.font.name = 'Liberation Sans'
        cap.font.size = Pt(14)
        cap.hyperlink.address = 'https://example.org/receipt'
        if number == 0:
            data = ChartData()
            data.categories = ('Control', 'Group A', 'Group B')
            data.add_series('Prepared value', (0.42, 0.65, 0.71))
            chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(.65), Inches(1.5),
                                           Inches(9), Inches(4.5), data).chart
            chart.value_axis.tick_labels.font.name = 'DejaVu Sans'
            chart.value_axis.tick_labels.font.size = Pt(13)
        elif number == 1:
            table = slide.shapes.add_table(3, 2, Inches(.65), Inches(1.6), Inches(8), Inches(2.65)).table
            for row, values in enumerate((('Group','Value'), ('Control','0.42'), ('Group B','0.71'))):
                for col, value in enumerate(values):
                    cell = table.cell(row, col)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor.from_string('FAFAFA')
                    run = cell.text_frame.paragraphs[0].add_run()
                    run.text = value
                    run.font.name = 'DejaVu Sans'
                    run.font.size = Pt(15)
        else:
            picture = tmp_path / 'scientific.png'
            Image.new('RGB', (360, 220), '#dbe2e8').save(picture)
            slide.shapes.add_picture(str(picture), Inches(1), Inches(1.6), width=Inches(4))
            slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6), Inches(1.6), Inches(3), Inches(1))
            timing = OxmlElement('p:timing')
            timing.append(OxmlElement('p:tnLst'))
            slide._element.append(timing)
    deck.save(path)
    return path


def test_decorate_preserves_content_data_relationships_and_editability(heterogeneous_pptx, tmp_path):
    import decoration
    original = heterogeneous_pptx
    output = tmp_path/'harmonized.pptx'
    before_hash = aps.sha(original)
    result = invoke('decorate', '--deck', original, '--out', output, '--skip-render')
    report = aps.read_json(result['report'])
    assert report['status'] == 'decorated'
    assert report['slide_count'] == 3
    assert report['slides'][2]['animation_tree_retained'] == 1
    assert any(report['charts'].values())
    assert aps.sha(original) == before_hash
    a, b = Presentation(original), Presentation(output)
    assert [str(sl.part.partname) for sl in a.slides] == [str(sl.part.partname) for sl in b.slides]
    assert b.slides[0].shapes[2].chart.series[0].values == (0.42, 0.65, 0.71)
    assert b.slides[1].shapes[2].table.cell(2, 1).text == '0.71'
    header = b.slides[1].shapes[2].table.cell(0, 0)
    assert str(header.fill.fore_color.rgb) != 'FAFAFA'
    assert str(header.text_frame.paragraphs[0].runs[0].font.color.rgb) == '204C66'
    assert b.slides[1].shapes[2].table.cell(2, 1).text_frame.paragraphs[0].runs[0].font.name == 'Liberation Sans'
    with zipfile.ZipFile(original) as source, zipfile.ZipFile(output) as revised:
        for part in source.namelist():
            if part not in report['changed_parts']:
                assert source.read(part) == revised.read(part)
        names = {'//p:timing': 'ppt/slides/slide3.xml'}
        for expression, part in names.items():
            import lxml.etree as ET
            before, after = [decoration.nodes(decoration.parse(package.read(part)), expression)[0] for package in (source, revised)]
            assert ET.tostring(before, method='c14n') == ET.tostring(after, method='c14n')
    invoke('decorate', '--deck', original, '--out', original, '--skip-render', ok=False)
    invoke('decorate', '--deck', original, '--out', output, '--skip-render', ok=False)


def test_decorate_invariant_rejects_unrecorded_text_change():
    from decoration import PartEdits, parse, xml_bytes
    original = b'<s><r font="Old">0.71</r></s>'
    root = parse(original)
    edits = PartEdits(root)
    edits.set(root[0], 'font', 'New')
    edits.check(original, xml_bytes(root))
    root[0].text = '0.17'
    with pytest.raises(ValueError, match='Unexpected structural or content change'):
        edits.check(original, xml_bytes(root))


def test_presenter_syncs_progressive_speech_and_preserves_original_parts(copy_demo):
    import presenter
    work = copy_demo
    deck = work/'demo.pptx'
    spec = aps.read_json(work/'deck.json')
    slide = spec['slides'][1]
    slide['delivery_steps'] = [
        {'show': [1, 2, 5], 'narration': 'Look at the chart.'},
        {'show': [1, 2, 3, 4, 5], 'narration': 'Now explain what it shows.'}]
    progressive_spec = work/'state-spec.json'
    aps.dump(progressive_spec, aps.presentation_features.progressive_spec(spec))
    progressive = work/'progressive.pptx'
    invoke('build', '--workspace', work, '--profile', work/'profile.json', '--spec', progressive_spec, '--out', progressive)
    script = {
        'deck_sha256': aps.sha(deck), 'progressive_sha256': aps.sha(progressive),
        'brief': {'language': 'vi-VN', 'audience': 'Sinh viên', 'expertise': 'Cơ bản',
                  'speaking_style': 'Điềm tĩnh', 'speaking_rate': 60, 'duration_minutes': 4,
                  'transition_seconds': 2, 'figure_pause_seconds': 3},
        'slides': [{'slide': i, 'title': presenter.title(sl), 'segments': [{'purpose': 'explanation', 'speech': 'Đây là một ví dụ mô phỏng.'}]}
                   for i, sl in enumerate(Presentation(deck).slides, 1)],
    }
    script['slides'][0]['segments'][0]['purpose'] = 'opening'
    script['slides'][-1]['segments'][0]['purpose'] = 'closing'
    script['slides'][1]['segments'] = [
        {'state': 1, 'purpose': 'figure', 'speech': 'Mời xem chiều cao ba cột.',
         'cues': [{'kind': 'pause', 'seconds': 1}]},
        {'state': 2, 'purpose': 'key_message', 'speech': 'Nhóm B cao nhất trong bộ số mô phỏng.',
         'asserts_result': True, 'source_locator': 'reported_values.csv'}]
    out = work/'presenter'
    result = presenter.export(deck, script, out, progressive)
    assert result['timing_status'] == 'within_budget'
    assert invoke('verify-presenter','--delivery',out)['status'] == 'presenter_delivery_verified'
    record = presenter.read_validated_manifest(aps.read_json(out/'presenter.json'))
    assert record['slides'][1]['delivery_slide_numbers'] == [2, 3]
    assert record['slides'][1]['hold_seconds'] == 8
    assert record['final_deck_sha256'] == aps.sha(out/'presentation.pptx')
    original = Presentation(deck)
    revised = Presentation(out/'presentation.pptx')
    assert original.slides[1].notes_slide.notes_text_frame.text in revised.slides[1].notes_slide.notes_text_frame.text
    states = Presentation(out/'progressive-presentation.pptx')
    assert 'Mời xem chiều cao ba cột.' in states.slides[1].notes_slide.notes_text_frame.text
    assert 'Nhóm B cao nhất' not in states.slides[1].notes_slide.notes_text_frame.text
    assert 'Nhóm B cao nhất' in states.slides[2].notes_slide.notes_text_frame.text
    assert 'Kịch bản thuyết trình' in (out/'Presenter-Script.md').read_text()
    with zipfile.ZipFile(deck) as a, zipfile.ZipFile(out/'presentation.pptx') as b:
        assert a.namelist() == b.namelist()
        assert all(a.read(name) == b.read(name) for name in a.namelist() if not name.startswith('ppt/notesSlides/notesSlide'))
    from audience import binding_narration
    rows = binding_narration(record, record['final_progressive_sha256'])
    assert rows[2]['narration'] == 'Nhóm B cao nhất trong bộ số mô phỏng.'
    (work/'controlled-renders').mkdir()
    preview = work/'controlled-renders/slide.png'
    Image.new('RGB', (50, 30), 'white').save(preview)
    aps.dump(work/'controlled-renders/render-manifest.json', {
        'deck_sha256': record['final_progressive_sha256'],
        'slides': [{'path': 'slide.png', 'sha256': aps.sha(preview)} for _ in range(6)],
    })
    aps.dump(work/'audience-meta.json', {'role': 'cross-disciplinary', 'background': 'Synthetic',
            'venue': 'Seminar', 'duration_minutes': 4})
    invoke('audience-packet', '--workspace', work, '--render-dir', 'controlled-renders',
           '--script', 'audience-meta.json', '--presenter', 'presenter/presenter.json', '--out', 'bound-audience')
    packet = aps.read_json(work/'bound-audience/audience.json')
    assert packet['presenter_sha256'] == aps.sha(out/'presenter.json')
    assert packet['slides'][2]['narration'] == rows[2]['narration']
    assert rows[2]['cues'] == ['Bấm để chuyển tiếp · 3 (2 s)']
    assert record['static_estimated_seconds'] == pytest.approx(record['estimated_seconds'] - 2)
    assert 'Bấm để chuyển tiếp · 3' not in revised.slides[1].notes_slide.notes_text_frame.text
    with pytest.raises(ValueError, match='not bound'):
        binding_narration(record, script['deck_sha256'])
    script['brief']['duration_minutes'] = .1
    with pytest.raises(ValueError, match='for a budget'):
        presenter.export(deck, script, work/'over-budget', progressive)
    script['slides'][1]['segments'][1]['state'] = 3
    with pytest.raises(ValueError, match='cover every delivery state'):
        presenter.compile_script(deck, script, progressive)


def test_presenter_adds_notes_to_legacy_file_without_rewriting_slides(tmp_path):
    import presenter
    deck = tmp_path/'legacy.pptx'
    pptx = Presentation()
    slide = pptx.slides.add_slide(pptx.slide_layouts[5])
    slide.shapes.title.text = 'Legacy presentation'
    link = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1))
    run = link.text_frame.paragraphs[0].add_run()
    run.text = 'Study reference'
    run.hyperlink.address = 'https://example.org/reference'
    pptx.save(deck)
    assert not Presentation(deck).slides[0].has_notes_slide
    spec = {'deck_sha256': aps.sha(deck),
            'brief': {'language': 'en-US', 'duration_minutes': 1, 'audience': 'Students',
                      'expertise': 'Introductory', 'speaking_style': 'Direct'},
            'slides': [{'slide': 1, 'title': 'Legacy presentation', 'segments': [
                {'speech': 'Let us look at a prepared example.', 'purpose': 'opening'},
                {'speech': 'Thank you for reading the evidence carefully.', 'purpose': 'closing'}]}]}
    out = tmp_path/'script'
    invoke('presenter', '--deck', deck, '--script', tmp_path/'spec.json', '--out', out, ok=False)
    aps.dump(tmp_path/'spec.json', spec)
    invoke('presenter', '--deck', deck, '--script', tmp_path/'spec.json', '--out', out)
    slides = Presentation(out/'presentation.pptx').slides
    assert 'Let us look' in slides[0].notes_slide.notes_text_frame.text
    with zipfile.ZipFile(deck) as before, zipfile.ZipFile(out/'presentation.pptx') as after:
        assert before.read('ppt/slides/slide1.xml') == after.read('ppt/slides/slide1.xml')
        assert b'https://example.org/reference' in after.read('ppt/slides/_rels/slide1.xml.rels')
    manifest = aps.read_json(out/'presenter.json')
    manifest['slides'][0]['segments'][0]['speech'] = 'Changed speech'
    with pytest.raises(ValueError, match='manifest changed'):
        presenter.read_validated_manifest(manifest)


def test_presenter_rejects_missing_or_wrong_native_click(heterogeneous_pptx, tmp_path):
    from zipfile import ZIP_DEFLATED
    import presenter
    slide_part = 'ppt/slides/slide3.xml'
    play = tmp_path/'native-animation.pptx'
    with zipfile.ZipFile(heterogeneous_pptx) as before, zipfile.ZipFile(play, 'w', ZIP_DEFLATED) as after:
        for part in before.namelist():
            data = before.read(part)
            if part == slide_part:
                data = data.replace(b'<p:tnLst/>', b'<p:tnLst><p:par><p:cTn id="5" nodeType="clickEffect"/></p:par></p:tnLst>')
            after.writestr(part, data)
    deck = Presentation(play)
    assert len(presenter.native_clicks(deck.slides[2])) == 1
    brief = {'language': 'en-US', 'duration_minutes': 2, 'audience': 'Researchers',
             'expertise': 'Introductory', 'speaking_style': 'Conversational'}
    spec = {'deck_sha256': aps.sha(play), 'brief': brief, 'slides': [
        {'slide': i, 'title': presenter.title(slide), 'segments': [{
            'purpose': purpose, 'speech': 'Here are the prepared synthetic values.'}]}
        for i, (slide, purpose) in enumerate(zip(deck.slides, ('opening','figure','closing'), strict=True), 1)]}
    with pytest.raises(ValueError, match='native on-click effect'):
        presenter.compile_script(play, spec)
    spec['slides'][-1]['segments'][0]['cues'] = [{'kind': 'animation', 'target': 2}]
    with pytest.raises(ValueError, match='native on-click sequence'):
        presenter.compile_script(play, spec)
    spec['slides'][-1]['segments'][0]['cues'][0]['target'] = 1
    assert presenter.compile_script(play, spec)['timing_status'] == 'within_budget'
