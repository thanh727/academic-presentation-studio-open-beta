from argparse import Namespace
import json
from pathlib import Path
import shutil
import sys

import pytest
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'plugins/academic-presentation-studio/tools'))
import aps
import figure
import visual_delivery


def test_design_palette_does_not_override_scientific_roles():
    light = {'background':'#FFFFFF','primary':'#123456','group_colors':{'R':'#0000FF'}}
    warmer = dict(light,background='#FBF5EE',primary='#68453E')
    assert figure.semantic_color(light,'susceptibility','resistant') == '#A83042'
    assert figure.semantic_color(warmer,'susceptibility','resistant') == '#A83042'
    assert figure.semantic_color(dict(light,background='#172232'),'susceptibility','resistant') != '#A83042'
    white = dict(light,scientific_palettes={'susceptibility':{'reason':'Test invalid contrast','colors':{'resistant':'#FFFFFF'}}})
    with pytest.raises(ValueError, match='lacks contrast'):
        figure.semantic_color(white,'susceptibility','resistant')


def test_cues_use_the_same_documented_semantic_override_as_the_assets():
    profile={'background':'#FFFFFF','primary':'#453121','scientific_palettes':{
        'susceptibility':{'reason':'Institutional red with contrast','colors':{'resistant':'#802629'}}}}
    role={'palette':'susceptibility','role':'resistant'}
    assert visual_delivery.cue_color({'semantic':role},(255,255,255),'#963C1A',profile)==figure.semantic_color(profile,**role)
    assert visual_delivery.cue_color({},(255,255,255),'#963C1A',profile)==profile['primary']


@pytest.mark.parametrize('engine,kind',[('python','bar'),('r','table')])
def test_restyle_replays_same_approved_data_and_records_semantics(tmp_path,engine,kind):
    if engine=='r' and not shutil.which('Rscript'):
        pytest.skip('Rscript is not available')
    data=tmp_path/'data.csv'
    data.write_text('code,count\nS,12\nI,4\nR,8\n')
    proof=tmp_path/'evidence.json'
    proof.write_text(json.dumps({'visual_mapping':'The code determines the color; height is the prepared count.',
         'sources':{'data':{'sha256':aps.sha(data),'locator':'Synthetic table','verification':'Approved test fixture'}}}))
    settings={'kind':kind,'x':'code','y':'count','width':5,'height':3,'dpi':180,'columns':['code','count'],
              'semantics':{'palette':'susceptibility','convention':'Fictional results; EUCAST labels','column':'code',
                           'roles':{'S':'susceptible','I':'increased_exposure','R':'resistant'}}}
    spec=tmp_path/'spec.json'
    spec.write_text(json.dumps(settings))
    args=Namespace(workspace=tmp_path,data=data,profile=aps.DEFAULT,spec=spec,engine=engine,evidence=proof,id='sir')
    aps.asset(args)
    first=aps.verify_asset(tmp_path,'sir','v0001')
    assert first['status']=='integrity_ok'
    assert first['manifest']['styling']['semantic']['colors']=={'S':'#19704F','I':'#9B5511','R':'#A83042'}
    asset=aps.asset_path(tmp_path,'sir','v0001')/'figure.png'
    if kind=='bar':
        with Image.open(asset) as img:
            rgb=img.convert('RGB')
            assert {(25,112,79),(155,85,17),(168,48,66)}<=set(rgb.get_flattened_data() if hasattr(rgb,'get_flattened_data') else rgb.getdata())
    settings['restyle_from']='v0001'
    spec.write_text(json.dumps(settings))
    warmer=aps.read_json(aps.DEFAULT)
    warmer.update(background='#FBF5EE',primary='#68453E',font='Arial')
    args.profile=tmp_path/'warm.json'
    args.profile.write_text(json.dumps(warmer))
    aps.asset(args)
    second=aps.verify_asset(tmp_path,'sir','v0002')
    assert second['status']=='integrity_ok'
    result=second['manifest']
    assert result['styling']['treatment']=='regenerated_from_verified_data'
    assert result['result_sha256']==first['manifest']['result_sha256']
    assert result['design_sha256']!=first['manifest']['design_sha256']
    assert result['styling']['semantic']['colors']==first['manifest']['styling']['semantic']['colors']
    data.write_text('code,count\nS,12\nI,5\nR,7\n')
    with pytest.raises(ValueError,match='reviewed source snapshot'):
        aps.asset(args)
