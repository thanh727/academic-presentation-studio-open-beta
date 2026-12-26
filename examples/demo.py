#!/usr/bin/env python3
"""Create a small synthetic demo in a NEW directory. Never use as scientific evidence."""
import argparse,json,subprocess,sys
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
PLUGIN=ROOT/'plugins/academic-presentation-studio'

def save(path,obj):path.write_text(json.dumps(obj,indent=2)+'\n');return path

def main():
    p=argparse.ArgumentParser();p.add_argument('--workspace',required=True);p.add_argument('--render',action='store_true')
    p.add_argument('--plugin-root', type=Path, default=PLUGIN)
    a=p.parse_args()
    plugin = a.plugin_root.resolve()
    cli = plugin / 'tools' / 'aps.py'
    version = json.loads((plugin / 'plugin.json').read_text())['version']

    def run(*args):
        result = subprocess.run([sys.executable, str(cli), *map(str, args)], check=True, text=True, capture_output=True)
        return json.loads(result.stdout)

    w=Path(a.workspace).resolve();w.mkdir(parents=True,exist_ok=True)
    if any(w.iterdir()):raise SystemExit('Demo requires a new empty workspace')
    (w/'reported_values.csv').write_text('Group,Reported value,Count\nControl,0.42,30\nGroup A,0.65,30\nGroup B,0.71,30\n')
    (w/'reported_series.csv').write_text('Time,Reported value\n0,0.42\n1,0.51\n2,0.62\n3,0.71\n')
    profile=json.loads((plugin/'profiles/default.json').read_text());profile['name']='Demo academic profile (synthetic)';profile['group_colors']={'Control':'#82909A','Group A':'#204C66','Group B':'#9A6542'}
    pr=save(w/'profile.json',profile)
    bar=save(w/'bar.json',{'kind':'bar','x':'Group','y':'Reported value','x_label':'Study group','y_label':'Reported value (a.u.)','width':6.4,'height':4.3,'dpi':200})
    line=save(w/'line.json',{'kind':'line','x':'Time','y':'Reported value','x_label':'Time (arbitrary units)','y_label':'Reported value (a.u.)','width':6.4,'height':4.3,'dpi':200})
    tab=save(w/'table.json',{'kind':'table','columns':['Group','Reported value','Count'],'width':8.2,'height':3.4,'dpi':200})
    for id,data,spec in [('fig-groups','reported_values.csv',bar),('fig-series','reported_series.csv',line),('table-values','reported_values.csv',tab)]:
        run('asset','--workspace',w,'--id',id,'--data',data,'--spec',spec,'--profile',pr)
    def text(role,text,x,y,width,height,**extra):return dict(type='text',role=role,text=text,x=x,y=y,w=width,h=height,**extra)
    def img(id,x,y,width,height):return dict(type='asset',id=id,version='v0001',x=x,y=y,w=width,h=height)
    def title(t):return text('title',t,.65,.42,12,.72)
    def foot(i):return text('reference',f'Synthetic demonstration only  |  APS v{version}  |  {i:02d}',.65,7.02,12,.28)
    s={'language':'en-US','slides':[
       {'blocks':[text('title','From reported results to an academic presentation',.85,1.65,11.7,1.45),text('body','A synthetic demonstration of consistent scientific visual design',.85,3.30,11.2,1.0),text('caption',f'Academic Presentation Studio | v{version}',.85,5.75,11.0,.5),foot(1)],'notes':'Demonstration only. The values are synthetic fixtures, not research findings.'},
       {'blocks':[title('Reported values differ across the three groups'),img('fig-groups',.65,1.65,6.4,4.3),text('body','Group B has the highest reported value in this fixture.\n\nNo inferential statistics were performed.',7.4,1.85,5.15,2.45),text('caption','The chart uses the original prepared values without aggregation.',7.4,4.6,5.15,.95),foot(2)],'notes':'Source: reported_values.csv (synthetic fixture). Display only; no statistical claim.'},
       {'blocks':[title('A second result uses the same visual language'),img('fig-series',.65,1.65,6.4,4.3),text('body','The prepared series is displayed in its original order.\n\nLine, axis labels and typography follow the same profile.',7.4,1.85,5.15,2.9),foot(3)],'notes':'Source: reported_series.csv (synthetic fixture). No modeling or trend analysis.'},
       {'blocks':[title('The table preserves the reported values'),img('table-values',.65,1.65,8.2,3.4),text('caption','Values and counts are copied from the prepared CSV without recalculation.',9.2,2,3.4,1.6),foot(4)],'notes':'Source: reported_values.csv. Display columns Group, Reported value, Count.'},
       {'blocks':[title('The slide deck is linked to its scientific assets'),text('body','Consistent typography and group colors',.85,1.75,11.6,.7,bold=True),text('body','Reproducible figures and tables with automatic SHA-256 records',.85,2.9,11.6,1.0),text('body','Selective updates preserve the rest of the presentation',.85,4.3,11.6,.8),foot(5)],'notes':'Technical design of this demo, not a claim about scientific validity.'}
    ]}
    captions = {
        'fig-groups': 'The prepared value is highest for Group B.',
        'fig-series': 'The four reported values are displayed in collection order.',
        'table-values': 'The table shows reported values and counts for three groups.',
    }
    purposes = ['opening', 'result', 'result', 'result', 'conclusion']
    sources = ['Demo overview', 'reported_values.csv', 'reported_series.csv', 'reported_values.csv', 'Demo workflow']
    for slide, kind, source in zip(s['slides'], purposes, sources):
        slide['notes'] += f'\nSource locator: {source} (synthetic demonstration).'
        slide['review'] = {'section': 'main', 'kind': kind,
                           'sources': [{'source': source, 'locator': 'synthetic demonstration'}]}
        if kind == 'result':
            title_block = slide['blocks'][0]
            slide['review']['evidence'] = [{'label': 'Prepared demonstration result', 'display': title_block['text']}]
        for block in slide['blocks']:
            if block['type'] == 'asset':
                block['alt'] = captions[block['id']]
    ds=save(w/'deck.json',s);deck=w/'demo.pptx'
    run('build','--workspace',w,'--spec',ds,'--profile',pr,'--out',deck)
    qa=run('validate','--deck',deck,'--profile',pr,'--out',w/'qa.json')
    inspect=run('inspect','--deck',deck,'--out',w/'inspection.json')
    shape=next(x['id'] for x in inspect['slides'][1]['shapes'] if 'image' in x)
    trace=run('trace','--workspace',w,'--deck',deck,'--slide',2,'--shape',shape);save(w/'trace.json',trace)
    run('profile','--deck',deck,'--out',w/'candidate_profile.json')
    new={**profile,'group_colors':{**profile['group_colors'],'Group B':'#204C66'}};newpr=save(w/'profile_restyle.json',new)
    run('asset','--workspace',w,'--id','fig-groups','--data','reported_values.csv','--spec',bar,'--profile',newpr)
    change=run('replace','--workspace',w,'--deck',deck,'--slide',2,'--shape',shape,'--asset','fig-groups','--version','v0002','--out',w/'demo_updated.pptx');save(w/'update.json',change)
    if a.render:
        run('render','--deck',deck,'--out',w/'render','--evidence')
        run('review','--workspace',w,'--deck',deck,'--spec',ds,'--profile',pr,'--render-dir',w/'render',
            '--out',w/'academic_review.json','--strict')
        run('render','--deck',w/'demo_updated.pptx','--out',w/'render_updated')
    print(json.dumps({'workspace':str(w),'slides':5,'shape':shape,'trace':trace['status'],'technical_QA':qa['status'],'rendered':a.render},indent=2))
if __name__=='__main__':main()
