from copy import deepcopy
from hashlib import sha256
from pathlib import Path
import sys
from zipfile import ZipFile

import pytest
from pptx import Presentation
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches

from test_aps import heterogeneous_pptx, invoke
import aps
import voice_clips


def test_native_refine_keeps_relationships_media_master_and_editable_objects(tmp_path, heterogeneous_pptx):
    original = heterogeneous_pptx
    deck = Presentation(original)
    ids = [slide.slide_id for slide in deck.slides]
    before_hash = aps.sha(original)
    plan = tmp_path / 'refine.json'
    aps.dump(plan, {'deck_sha256': before_hash, 'order': [ids[1], ids[0], ids[2]], 'edits': [
        {'slide_id': ids[0], 'target': 'text', 'shape_id': 2,
         'before': 'One result per group', 'after': 'Compare the three groups'},
        {'slide_id': ids[1], 'target': 'notes',
         'before': 'Speaker notes for slide 2.', 'after': 'Read the complete results table.'},
    ]})
    revised = tmp_path / 'revised.pptx'
    result = invoke('refine', '--deck', original, '--spec', plan, '--out', revised,
                    '--report', tmp_path / 'changes.json')
    assert result['changed_parts'] == [
        'ppt/notesSlides/notesSlide2.xml', 'ppt/presentation.xml', 'ppt/slides/slide1.xml']
    assert result['revised_order'] == [ids[1], ids[0], ids[2]]
    with ZipFile(original) as a, ZipFile(revised) as b:
        assert a.namelist() == b.namelist()
        assert {name for name in a.namelist() if a.read(name) != b.read(name)} == set(result['changed_parts'])
        assert b'p:timing' in b.read('ppt/slides/slide3.xml')
    updated = Presentation(revised)
    assert updated.slides[0].notes_slide.notes_text_frame.text == 'Read the complete results table.'
    assert updated.slides[0].shapes[2].has_table
    assert updated.slides[1].shapes[2].chart.series[0].values == (0.42, 0.65, 0.71)
    assert updated.slides[1].shapes[1].text_frame.paragraphs[0].runs[0].hyperlink.address == 'https://example.org/receipt'
    assert updated.slides[1].shapes[0].text_frame.paragraphs[0].runs[0].font.bold
    assert aps.sha(original) == before_hash


@pytest.mark.parametrize('fault', ['stale', 'missing', 'hyperlink', 'partial_order', 'existing'])
def test_native_refine_rejects_unsafe_or_stale_edits(tmp_path, heterogeneous_pptx, fault):
    original = heterogeneous_pptx
    deck = Presentation(original)
    ids = [slide.slide_id for slide in deck.slides]
    edit = {'slide_id': ids[0], 'target': 'text', 'shape_id': 2,
            'before': 'One result per group', 'after': 'Compare the three groups'}
    spec = {'deck_sha256': aps.sha(original), 'edits': [edit]}
    out = tmp_path / 'result.pptx'
    errors = {'stale': 'different PPTX', 'missing': 'one exact text match', 'hyperlink': 'hyperlinked run',
              'partial_order': 'full permutation', 'existing': 'new PPTX output'}
    if fault == 'stale':
        spec['deck_sha256'] = '0'*64
    elif fault == 'missing':
        edit['before'] = 'text absent'
    elif fault == 'hyperlink':
        edit.update(shape_id=3, before='Example link')
    elif fault == 'partial_order':
        spec['order'] = ids[:2]
    elif fault == 'existing':
        out.write_text('keep')
    path = tmp_path / 'plan.json'
    aps.dump(path, spec)
    assert errors[fault] in invoke('refine', '--deck', original, '--spec', path, '--out', out, ok=False).stderr
    assert out.read_text() == 'keep' if fault == 'existing' else not out.exists()


def test_refine_section_reorders_within_section():
    from lxml import etree
    import refinement
    ns = 'http://schemas.microsoft.com/office/powerpoint/2010/main'
    root = OxmlElement('p:presentation')
    slide_list = OxmlElement('p:sldIdLst')
    root.append(slide_list)
    groups = [etree.SubElement(root, '{' + ns + '}section') for _ in range(2)]
    for i, section in enumerate(groups):
        contents = etree.SubElement(section, '{' + ns + '}sldIdLst')
        for j in range(2):
            slide_id = str(256 + i*2 + j)
            etree.SubElement(contents, '{' + ns + '}sldId', id=slide_id)
            item = OxmlElement('p:sldId')
            item.set('id', slide_id)
            slide_list.append(item)
    refinement.reorder(root, [257, 256, 258, 259])
    assert [x.get('id') for x in groups[0][0]] == ['257', '256']
    with pytest.raises(ValueError, match='across PowerPoint sections'):
        refinement.reorder(root, [257, 258, 256, 259])


@pytest.fixture
def declared(tmp_path):
    deck = Presentation()
    page = deck.slides.add_slide(deck.slide_layouts[5])
    page.shapes.title.text = 'Kết quả quan sát'
    native = page.shapes.add_textbox(Inches(1), Inches(2), Inches(7), Inches(.7))
    native.text = 'Đạt 27/62 lượt, tương ứng 43,5%.'
    page.notes_slide.notes_text_frame.text = 'Nguồn: bảng mô phỏng.'
    file = tmp_path / 'source.pptx'
    deck.save(file)
    csv = tmp_path / 'results.csv'
    csv.write_text('result,n,d,unit\nmatched,27,62,lượt\nother,27,50,lượt\n', encoding='utf-8')
    speech = 'Trong sáu mươi hai lượt, có hai mươi bảy lượt đạt, tương ứng bốn mươi ba phẩy năm phần trăm.'
    pb = {'deck_sha256': aps.sha(file), 'brief': {'mode': 'refine', 'language': 'vi-VN',
          'audience': 'Hội đồng', 'expertise': 'advanced', 'speaking_style': 'Tự nhiên', 'duration_minutes': 2},
          'slides': [{'slide': 1, 'title': 'Kết quả quan sát', 'segments': [
              {'purpose': 'opening', 'speech': 'Xin chào.'},
              {'purpose': 'explanation', 'speech': speech, 'asserts_result': True, 'source_locator': 'bảng mô phỏng'},
              {'purpose': 'closing', 'speech': 'Xin cảm ơn.'}]}]}
    ledger = {'claims': [{'id': 'matched',
                          'source': {'path': csv.name, 'sha256': aps.sha(csv), 'key_column': 'result',
                                     'key_value': 'matched',
                                     'columns': {'numerator': 'n', 'denominator': 'd', 'unit': 'unit'}},
                          'targets': [{'slide_id': page.slide_id, 'shape_id': native.shape_id, 'segment': 2,
                                       'slide_phrase': 'Đạt {numerator}/{denominator} {unit}, tương ứng {percent}%',
                                       'speech_phrase': 'Trong {denominator} {unit}, có {numerator} {unit} đạt, '
                                                        'tương ứng {percent} phần trăm'}]}]}
    return file, pb, ledger


def export(tmp_path, declared, ok=True):
    deck, presenter, ledger = declared
    aps.dump(tmp_path / 'script.json', presenter)
    aps.dump(tmp_path / 'ledger.json', ledger)
    return invoke('presenter', '--deck', deck, '--script', tmp_path / 'script.json',
                  '--workspace', tmp_path, '--evidence', 'ledger.json', '--out', tmp_path / 'delivery', ok=ok)


def test_source_slide_and_vietnamese_speech_verify(tmp_path, declared):
    export(tmp_path, declared)
    proof = aps.read_json(tmp_path / 'delivery/Evidence-Check.json')
    assert proof['claims'][0]['values'] == {'numerator': '27', 'denominator': '62', 'unit': 'lượt', 'percent': '43.5'}
    assert proof['deck_sha256'] == aps.sha(tmp_path / 'delivery/presentation.pptx')
    second = invoke('check-evidence', '--workspace', tmp_path, '--delivery', 'delivery', '--evidence', 'ledger.json')
    assert proof == second
    source = tmp_path / 'results.csv'
    source.write_text(source.read_text().replace('62', '63'))
    blocked = invoke('check-evidence', '--workspace', tmp_path, '--delivery', 'delivery',
                     '--evidence', 'ledger.json', ok=False)
    assert 'fingerprint changed' in blocked.stderr


@pytest.mark.parametrize('fault', ['spoken_denominator', 'spoken_unit', 'slide_denominator', 'source_row'])
def test_evidence_fails_before_publishing_wrong_claim(tmp_path, declared, fault):
    deck, script, ledger = declared
    if fault == 'source_row':
        ledger['claims'][0]['source']['key_value'] = 'other'
    elif fault == 'slide_denominator':
        modified = Presentation(deck)
        modified.slides[0].shapes[-1].text = 'Đạt 27/50 lượt, tương ứng 43,5%.'
        modified.save(deck)
        script['deck_sha256'] = aps.sha(deck)
    else:
        segment = script['slides'][0]['segments'][1]
        original, new = ('sáu mươi hai', 'năm mươi') if fault == 'spoken_denominator' else ('lượt', 'chủng')
        segment['speech'] = segment['speech'].replace(original, new)
    result = export(tmp_path, declared, ok=False)
    assert 'Evidence claim matched:' in result.stderr
    assert not (tmp_path / 'delivery').exists()


def test_docx_english_spoken_values_and_native_table(tmp_path, declared):
    deck, script, ledger = declared
    report = tmp_path / 'report.docx'
    ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    with ZipFile(report, 'w') as docx:
        cells = ''.join(f'<w:tc><w:p><w:r><w:t>{x}</w:t></w:r></w:p></w:tc>' for x in ('27','62','samples','43.5'))
        docx.writestr('word/document.xml', f'<w:document xmlns:w="{ns}"><w:body><w:tbl><w:tr>{cells}</w:tr>'
                     '</w:tbl></w:body></w:document>')
    edited = Presentation(deck)
    slide = edited.slides[0]
    shape = slide.shapes.add_table(1, 1, Inches(1), Inches(3), Inches(7), Inches(.7))
    shape.table.cell(0, 0).text = '27/62 samples (43.5%)'
    edited.save(deck)
    script['deck_sha256'] = aps.sha(deck)
    script['brief']['language'] = 'en-US'
    script['slides'][0]['segments'][1]['speech'] = (
        'Of sixty-two samples, twenty-seven samples met the criterion, or forty-three point five percent.')
    claim = ledger['claims'][0]
    claim['source'] = {'path': report.name, 'sha256': aps.sha(report), 'table': 1, 'row': 1,
                       'columns': {'numerator': 1, 'denominator': 2, 'unit': 3, 'percent': 4}}
    claim['targets'][0].update(shape_id=shape.shape_id, row=1, column=1,
                               slide_phrase='{numerator}/{denominator} {unit} ({percent}%)',
                               speech_phrase='Of {denominator} {unit}, {numerator} {unit} met the criterion, or {percent} percent')
    export(tmp_path, declared)


@pytest.mark.parametrize('voice,language,track,allow_network,expected', [
    ('diem_trinh', 'vi-VN', 'vie', False, 'test2speak-kokoro-local'),
    ('edge_en_us_jenny', 'en-US', 'eng', True, 'test2speak-microsoft-neural'),
])
def test_voice_bridge_builds_hash_bound_clip_specs_with_offline_test_double(
        tmp_path, declared, monkeypatch, voice, language, track, allow_network, expected):
    deck, spec, _ = declared
    spec['brief']['language'] = language
    aps.presenter.export(deck, spec, tmp_path / 'delivery')
    checkout = tmp_path / 'test2speak'
    (checkout / 'core').mkdir(parents=True)
    (checkout / 'core/kokoro_engine.py').touch()
    (checkout / '.venv/bin').mkdir(parents=True)
    (checkout / '.venv/bin/python').symlink_to(sys.executable)

    def worker(argv, *, input, **options):
        import json
        config = json.loads(input)
        assert config['voice'] == voice and config['language'] == language
        assert config['allow_network'] is allow_network
        for job in config['jobs']:
            (Path(argv[-1]) / job['path']).write_bytes(b'synthetic test clip' * 100)
        assert config['jobs'][0]['text'] == 'Xin chào Hội đồng.'

    monkeypatch.setattr(voice_clips.subprocess, 'run', worker)
    args = (tmp_path / 'delivery', checkout, voice, tmp_path / 'voice')
    if allow_network:
        with pytest.raises(ValueError, match='sends spoken text to Microsoft'):
            voice_clips.test2speak(*args, track_language=track)
    result = voice_clips.test2speak(*args, track_language=track, allow_network=allow_network,
                                   pronunciation={'Xin chào': 'Xin chào Hội đồng'})
    assert result['origin'] == expected
    audio = aps.read_json(result['execution'])['voice']
    clip = audio['clips']['1.1.1']
    assert clip['text_sha256'] == sha256('Xin chào.'.encode()).hexdigest()
    assert clip['sha256'] == aps.sha(tmp_path / 'voice' / clip['path'])
