"""Example self-contained visualization adapter; display only, no new statistics."""
import argparse,csv,json
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
p=argparse.ArgumentParser()
for name in ('inputs','spec','profile','out'):p.add_argument('--'+name,required=True)
a=p.parse_args();inputs=json.load(open(a.inputs));s=json.load(open(a.spec));d=json.load(open(a.profile))
with open(inputs['results'],newline='') as f:rows=list(csv.DictReader(f))
plt.rcParams.update({'font.family':d['font'],'font.size':d['label_pt'],'xtick.labelsize':d['tick_pt'],'ytick.labelsize':d['tick_pt'],'text.color':d['foreground'],'axes.labelcolor':d['foreground'],'xtick.color':d['foreground'],'ytick.color':d['foreground']})
fig,ax=plt.subplots(figsize=(s['width'],s['height']),layout='constrained',facecolor=d['background']);ax.set_facecolor(d['background'])
ax.scatter([float(r['Time']) for r in rows],[float(r['Reported value']) for r in rows],color=d['primary'],s=45);ax.set_xlabel('Time (arbitrary units)');ax.set_ylabel('Reported value (a.u.)');ax.spines[['right','top']].set_visible(False);ax.grid(axis='y',color=d['grid']);ax.set_axisbelow(True);fig.savefig(a.out,dpi=s['dpi'])
