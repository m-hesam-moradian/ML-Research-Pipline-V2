"""Development-only classification. Each run trains a fresh estimator per fold."""
import os
for k in ('OMP_NUM_THREADS','OPENBLAS_NUM_THREADS','MKL_NUM_THREADS'): os.environ[k]='1'
from pathlib import Path
import time,random,json,sys,platform,hashlib
import joblib,numpy as np,pandas as pd,sklearn,psutil
from sklearn.ensemble import HistGradientBoostingClassifier,RandomForestClassifier
from sklearn.metrics import accuracy_score, precision_score, recall_score, f1_score, matthews_corrcoef,roc_auc_score,confusion_matrix
root=Path(__file__).resolve().parent
out=root/'output'
# Each pair holds the split and estimator seed fixed. The lower-capacity
# configurations are a sensitivity analysis, not substitutes for the defaults.
family=sys.argv[1]
level=sys.argv[2] if len(sys.argv)>2 else "Default"
settings={
 "HGBC": {
  "Default": {},
  "Shallow": dict(max_depth=3,min_samples_leaf=32,l2_regularization=1.0),
  "Compact": dict(max_depth=2,min_samples_leaf=64,l2_regularization=5.0),
  # Balanced stump stress test: each child needs at least 45% of training mass.
  "Balanced": dict(max_depth=1,min_samples_leaf=288,l2_regularization=10.0),
  "WideLeaves": dict(max_depth=1,min_samples_leaf=256,l2_regularization=10.0),
  "Stumps": dict(max_depth=1,min_samples_leaf=128,l2_regularization=10.0)},
 "RFC": {
  "Default": {},
  "Shallow": dict(max_depth=3,min_samples_leaf=8,n_estimators=100),
  "Compact": dict(max_depth=2,min_samples_leaf=32,n_estimators=100),
  "Balanced": dict(max_depth=1,min_weight_fraction_leaf=0.45,n_estimators=100),
  "WideLeaves": dict(max_depth=1,min_samples_leaf=128,n_estimators=100),
  "Stumps": dict(max_depth=1,min_samples_leaf=64,n_estimators=100)}}
excluded={"NoStatus":["Maintenance_Status"],"NoPID":["Fuzzy_PID_Output"],
          "Neither":["Maintenance_Status","Fuzzy_PID_Output"]}.get(level.removeprefix("Balanced_"),[])
params=settings[family]["Balanced" if level.startswith("Balanced_") else "Default" if excluded else level]
model=family if level=="Default" else family+"_"+level
ctor=dict(HGBC=HistGradientBoostingClassifier,RFC=RandomForestClassifier)[family]
target='Failure Status'
for name in ('split_audit','preprocessing_audit'):
 audit=json.loads((root/(name+'.json')).read_text())
 assert audit['status']=='PASS'
path=root/'data'/'splits'
records=[];preds=[];process=psutil.Process()
(out/'models').mkdir(exist_ok=True)
for i in range(1,6):
 folder=path/f'fold_{i:02}'
 seed=42+i
 random.seed(seed);np.random.seed(seed)
 pre=joblib.load(folder/'preprocessor.joblib')
 frames=[pd.read_csv(folder/(k+'.csv'),float_precision='round_trip') for k in ['train','validation']]
 start=time.perf_counter();cpu=time.process_time()
 X=[np.asarray(pre.transform(df.drop(columns=['row_id',target]))) for df in frames]
 assert X[0].shape==(640,9) and X[1].shape==(160,9)
 assert np.allclose(X[0],pd.read_csv(folder/'train_processed.csv').drop(columns=['row_id',target]).to_numpy())
 if excluded:
  # Refit only the retained columns on this training fold. Never fit the omitted fields.
  from sklearn.compose import ColumnTransformer
  from sklearn.preprocessing import OneHotEncoder
  cols=[c for c in frames[0].columns if c not in excluded+["row_id",target,"Maintenance_Status"]]
  steps=[("numeric","passthrough",cols)]
  if "Maintenance_Status" not in excluded:
   steps.append(("status",OneHotEncoder(handle_unknown="ignore",sparse_output=False),["Maintenance_Status"]))
  pre=ColumnTransformer(steps,verbose_feature_names_out=False)
  pre.fit(frames[0].drop(columns=["row_id",target]+excluded))
  X=[np.asarray(pre.transform(df.drop(columns=["row_id",target]+excluded))) for df in frames]
  assert not any(k in name for k in excluded for name in pre.get_feature_names_out())
 est=ctor(**params)
 t=time.perf_counter();est.fit(X[0],frames[0][target]);fit=time.perf_counter()-t
 for part,df,x in zip(['Train','Validation'],frames,X):
  t=time.perf_counter();pred=est.predict(x);prob=est.predict_proba(x)[:,list(est.classes_).index(0)]
  inference=time.perf_counter()-t
  y=df[target].to_numpy()
  tp,fn,fp,tn=confusion_matrix(y,pred,labels=[0,1]).ravel()
  preds.append(pd.DataFrame(dict(model=model,fold=i,part=part,row_id=df.row_id,observed=y,predicted=pred,p_failure=prob)))
  records.append(dict(model=model,fold=i,part=part,n=len(y),accuracy=accuracy_score(y,pred),precision=precision_score(y,pred,pos_label=0),recall=recall_score(y,pred,pos_label=0),f1=f1_score(y,pred,pos_label=0),auc=roc_auc_score(y==0,prob),mcc=matthews_corrcoef(y,pred),TP=tp,FN=fn,FP=fp,TN=tn,inference_s=inference))
 seconds=time.perf_counter()-start;cpu=time.process_time()-cpu
 records[-1].update(seed=seed,fit_s=fit,wall_s=seconds,cpu_s=cpu,rss_after_fit_mb=process.memory_info().rss/1e6)
 joblib.dump((pre,est),out/'models'/f'{model}_{i}.joblib',compress=3)
pd.concat(preds).to_csv(out/f'{model}_predictions.csv',index=False)
r=pd.DataFrame(records)
r.to_csv(out/f'{model}_folds.csv',index=False)
(out/f'{model}_config.json').write_text(json.dumps(dict(excluded=excluded,settings=est.get_params(),sklearn=sklearn.__version__,classes=est.classes_.tolist(),event=0,seed_rule='NumPy global seed 42 + fold index (1–5)',threads=1,manifest_sha256=hashlib.sha256((path/'manifest.json').read_bytes()).hexdigest()),indent=2))
print(model,r.groupby('part').f1.agg(['mean','std']),r[r.part=='Validation'].to_string(index=False))
