import sys
from pathlib import Path

import pytest

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'plugins/academic-presentation-studio/tools'))
from speech_backend import english_phones
from speech_context import context_annotations
from speech_language import lexical_files, plan, synthesis_text


def test_span_offsets_and_language_in_context():
    source=('Do cả nhóm dùng whole-genome sequencing, ta thấy Streptococcus suis serotype 2. '
            'Cô ấy hỏi “what do the data show” rồi nêu 37/92.')
    units=plan(source,'vi-VN',lexical_files())
    spans=[span for unit in units for span in unit['spans']]
    assert all(source[s['start']:s['end']]==s['raw'] for s in spans)
    assert [(s['raw'].casefold(),s['language']) for s in spans if s['category']=='homograph']==[
        ('do','vi'),('do','en')]
    assert any(s['raw']=='whole-genome sequencing' and s['language']=='en' for s in spans)
    assert any(s['raw']=='Streptococcus suis' and s['language']=='la' for s in spans)
    assert [s['value'] for s in spans if s['kind']=='number']==['2','37','92']


def test_annotations_are_bound_and_cannot_rewrite_scientific_content():
    text='Mức đọc âm −0.25 mg/L trong ví dụ này.'
    report={'script_payload_sha256':'bound','slides':[{'slide':1,'segments':[{'speech':text}]}]}
    start=text.index('−')
    end=text.index(' trong')
    annotation={'schema':1,'script_payload_sha256':'bound','segments':{'1.1':[
        {'text':text[start:end],'start':start,'end':end,'category':'english_text','language':'en','meaning':'Concentration'}]}}
    rows=context_annotations(annotation,report)
    unit=plan(text,'vi-VN',lexical_files(),annotations=rows['1.1'])[0]
    assert [(s['raw'],s['language']) for s in unit['spans'] if s['kind'] in ('unit','number')]==[
        ('−0.25','vi'),('mg/L','vi')]
    assert 'âm không phẩy hai năm' in synthesis_text(unit,'kokoro')
    annotation['segments']['1.1'][0]['text']='0.25 mg/L'
    with pytest.raises(ValueError,match='offset'):
        context_annotations(annotation,report)


def test_g2p_rejects_unmapped_symbols_without_silent_deletion():
    vocab={p:i for i,p in enumerate('ʧeɪnʤ')}
    assert english_phones('change',lambda _: 'tʃeɪndʒ',vocab)==('ʧeɪnʤ',[])
    assert english_phones('change',lambda _: 'tʃeɪnƥdʒ',vocab)==('ʧeɪnƥʤ',['ƥ'])
