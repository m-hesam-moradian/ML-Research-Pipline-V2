import os,sys,platform,json
from pathlib import Path
import numpy as np,pandas as pd,sklearn,matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
root=Path(__file__).resolve().parent
out=root/'output'
fig=out/'Figures'
d=pd.read_csv(root/'data/splits/train_pool.csv').sort_values('row_id')
from verify import model_names
models=model_names()
(out/'run_log.txt').write_text("Development CV. Default and constrained models.\n"+"\n".join((out/f'{m}_folds.csv').read_text() for m in models))
r=pd.concat([pd.read_csv(out/(m+'_folds.csv')) for m in models])
p=pd.concat([pd.read_csv(out/(m+'_predictions.csv')) for m in models])
v=p[p.part=='Validation'].sort_values(['model','row_id'])
v.to_csv(out/'predictions_all_models.csv',index=False)
cols=['accuracy','precision','recall','f1','auc','mcc']
q=r[r.part=='Validation'].groupby('model')[cols].agg(['mean','std'])
q.columns=['_'.join(k) for k in q.columns]
q.to_json(out/'results.json',orient='index',indent=2)
env=[['Python',platform.python_version()],['Platform',platform.platform()],['scikit-learn',sklearn.__version__],['NumPy',np.__version__],['pandas',pd.__version__],['Worker count',1],['Timing scope','Seconds per fold, from transformation to metric calculation. File I/O excluded.']]
(out/'environment.txt').write_text('\n'.join(f'{a} = {b}' for a,b in env))
s=json.loads((root/'split_audit.json').read_text())
folds=[[f['fold'],640,160,f['validation_counts']['0'],f['validation_counts']['1'],f['train_validation_overlap'],f['holdout_overlap']] for f in s['folds']]
d['rule_code']=np.where((d.Fuzzy_PID_Output>=.70)&(d.Maintenance_Status!='Failure'),0,1)
assert (d.rule_code==d['Failure Status']).all()
audit=d.groupby(['Maintenance_Status',d.Fuzzy_PID_Output.ge(.7).map({True:'≥ 0.70',False:'< 0.70'}),'Failure Status']).size().unstack(fill_value=0).reset_index()
plt.rcParams.update({'font.family':'Liberation Serif','svg.fonttype':'none','font.size':13,'axes.spines.top':False,'axes.spines.right':False})
f,ax=plt.subplots(figsize=(8,3.8),layout='constrained')
for i,cat in enumerate(['Normal','Warning','Failure']):
 for j,color in enumerate(['#1d6786','#be530d']):
  subset=d[(d.Maintenance_Status==cat)&(d['Failure Status']==j)]
  counts=subset.groupby('Fuzzy_PID_Output').size()
  ax.scatter(counts.index,[i]*len(counts),s=counts.values*9,c=color,label=['Failure (0)','No failure (1)'][j] if i==0 else None,alpha=.85)
ax.axvline(.695,color='#536473',ls='--',lw=1)
ax.set(yticks=[0,1,2],yticklabels=['Normal','Warning','Failure'],xlabel='Fuzzy PID output',ylabel='Maintenance status',ylim=(-.52,2.5))
ax.legend(loc='lower center',bbox_to_anchor=(.5,1),frameon=False,ncol=2)
for ext in ('svg','png'): f.savefig(fig/('label_check.'+ext),dpi=300)
plt.close(f)
f,ax=plt.subplots(figsize=(8,3.7),layout='constrained')
for i in range(1,6):
 ids=v[(v.model=='HGBC') & (v.fold==i)].row_id
 ax.barh(i,800,color='#cee2eb',height=.68)
 ax.barh(i,160,left=(i-1)*160,color='#175573',height=.68)
ax.set(xlim=(0,800),ylim=(5.6,.4),yticks=list(range(1,6)),ylabel='Validation fold',xlabel='Development observations grouped by validation fold')
from matplotlib.patches import Patch
ax.legend(handles=[Patch(color='#cee2eb',label='Training'),Patch(color='#175573',label='Validation')],loc='lower center',bbox_to_anchor=(.5,1),frameon=False,ncol=2)
for ext in ('svg','png'):f.savefig(fig/('kfold.'+ext),dpi=300)
def table(df):return [df.columns.tolist()]+json.loads(df.to_json(orient='values',double_precision=15))
tables={
'TASK_OVERVIEW':[['Project 921','Failure status classification'],['Milestone','Default and constrained models on development folds only'],['Event','0 = Failure. 1 = No Failure. Source legend in Data K9 to L10.'],['Design','Stratified 80/20 split with seed 42. Five fixed development folds.'],['Status','Paused for label provenance review. No test predictions.'],['Finding','Maintenance status and fuzzy PID output reproduce every development label.'],['Next decision','Confirm how the target was created before optimizing or testing.']],
'DATA_QUALITY':[['Check','Observation'],['Source rows',1000],['Missing values in analysis columns',0],['Duplicate observations',0],['Development rows',len(d)],['Holdout rows',200],['Validation coverage per model',800],['Training rows per fold',640],['Input columns',7],['Encoded columns',9]],
'PROVENANCE':[['Maintenance status','PID output','Failure (0)','No failure (1)']]+audit.values.tolist(),
'INPUT_VARIABLES':[['Input','Fold-specific treatment']]+[[n,'One-hot encoding fitted on training rows' if n=='Maintenance_Status' else 'Numeric, unchanged'] for n in d.columns[1:8]],
'DEVELOPMENT_DATA':table(d.drop(columns='rule_code')),
'SPLIT_AUDIT':[['Fold','Train','Validation','Failure (0)','No failure (1)','Train overlap','Holdout overlap']]+folds,
'KFOLD':table(r[['model','fold','part','n']+cols+['TP','FN','FP','TN']]),
'PREDICTIONS':table(v),'PERFORMANCE_SUMMARY':table(q.reset_index()),
'RUNTIME':table(r[r.part=='Validation'][['model','fold','seed','fit_s','wall_s','cpu_s','rss_after_fit_mb']]),
'VERIFICATION':[['Scope','Finding']]+[[str(i),s] for i,s in enumerate((out/'verification_report.txt').read_text().splitlines(),1) if s],
'ENVIRONMENT':[['Setting','Value']]+env}
(out/'tables.json').write_text(json.dumps(tables,ensure_ascii=False))
