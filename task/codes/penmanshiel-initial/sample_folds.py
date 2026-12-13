"""Sample timestamp clusters from the training pool and evaluate forward folds."""
import argparse
from hashlib import sha256
import json
from pathlib import Path

import numpy as np
import pandas as pd
from scipy.stats import ks_2samp
from sklearn.model_selection import TimeSeriesSplit

from benchmark import FEATURES, SEED, TARGET, fit_fold
from run_baselines import SIMPLE


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for arg in ('source', 'previous', 'work'):
        parser.add_argument(arg, type=Path)
    args = parser.parse_args()
    chunks = args.work/'chunks'
    chunks.mkdir(parents=True, exist_ok=True)
    old = json.loads((args.previous/'plan.json').read_text())
    assert sha256(args.source.read_bytes()).hexdigest() == old['source_sha256']
    raw = pd.read_csv(args.source)
    with np.load(args.previous/'indices.npz') as membership:
        pool = raw.iloc[membership['Train_Data']].copy()
    pool['time'] = pd.to_datetime(pool.timestamp, format='%m/%d/%Y %H:%M', errors='raise')
    mean_wind = pool.groupby('time', sort=True).wind_speed.mean()
    bins = pd.cut(mean_wind, [-np.inf,4,8,12,np.inf], labels=['<4','4–<8','8–<12','12+'], right=False)
    groups = list(mean_wind.groupby([mean_wind.index.to_period('M'), bins], observed=True, sort=True))
    expected = np.asarray([.1*len(group) for _,group in groups])
    quotas = np.floor(expected).astype(int)
    remainder = int(round(.1*len(mean_wind)))-int(quotas.sum())
    quotas[np.argsort(-(expected-quotas),kind='stable')[:remainder]] += 1
    rng = np.random.default_rng(SEED)
    selected = set()
    strata = []
    for ((month, band), group), count in zip(groups, quotas):
        chosen = rng.choice(len(group), size=count, replace=False)
        selected.update(group.index[chosen])
        strata.append([str(month),str(band),len(group),int(count)])
    sample = pool.loc[pool.time.isin(selected)].sort_values('time',kind='stable')
    assert len(selected) == sum(quotas) and sample.time.nunique() == len(selected)
    assert pd.DatetimeIndex(sample.time.unique()).equals(pd.DatetimeIndex(sorted(selected)))
    assert len(sample) == pool.loc[pool.time.isin(selected)].shape[0]
    np.save(args.work/'sample_source_rows.npy', sample.index.to_numpy()+2)
    columns = [*FEATURES, TARGET]
    values = sample[columns].to_numpy()
    keys = pd.DatetimeIndex(sample.time.unique())
    loc = keys.get_indexer(sample.time)
    sheets, vif, scores = [], [], []
    models = {'Lower capacity': {'settings': SIMPLE, 'fold_scores': []},
              'Default': {'settings': {}, 'fold_scores': []}}

    def export(name, indices):
        selected_rows = values[indices].tolist()
        part = f'{name}_01'
        (chunks/f'{part}.json').write_text(json.dumps(selected_rows,separators=(',',':'),allow_nan=False))
        return {'name': name, 'columns': columns, 'rows': len(indices),
                'chunks': [{'part': part, 'rows': len(indices)}]}

    train_sheet = export('Train_Data',np.arange(len(sample)))
    saved = {}
    y = values[:,-1]
    for fold,(a,b) in enumerate(TimeSeriesSplit(n_splits=5).split(keys),1):
        a = a[keys[a] < keys[b[0]]-pd.Timedelta(minutes=10)]
        training, scoring = (np.flatnonzero(np.isin(loc, part)) for part in (a,b))
        assert keys[a[-1]] < keys[b[0]]-pd.Timedelta(minutes=10)
        row = [fold,len(training),len(scoring),keys[a[-1]].isoformat(),keys[b[0]].isoformat(),keys[b[-1]].isoformat()]
        x = values[:,:-1]
        for label, model in models.items():
            p, score = fit_fold(fold,x[training],y[training],x[scoring],y[scoring],model['settings'])
            error = y[scoring]-p
            metrics = {'r2':score,'rmse':float(np.sqrt(np.square(error).mean())),'mae':float(np.abs(error).mean())}
            model['fold_scores'].append(metrics)
            saved[f'{label}_{fold}'] = p
            row.extend(metrics.values())
        scores.append(row)
        expected_vif = np.diag(np.linalg.inv(np.corrcoef(x[training],rowvar=False)))
        for j,feature in enumerate(FEATURES):
            target = x[training,j]
            design = np.c_[np.ones(len(training)),np.delete(x[training],j,axis=1)]
            err = target-design@np.linalg.lstsq(design,target,rcond=None)[0]
            value = np.square(target-target.mean()).sum()/np.square(err).sum()
            np.testing.assert_allclose(value, expected_vif[j], rtol=1e-12)
            vif.append([fold,len(training),feature,float(value),'Retained'])
        sheets.extend([export(f'Fold{fold}_Train',training),export(f'Fold{fold}_Test',scoring)])
        saved[f'actual_{fold}'] = y[scoring]
    for model in models.values():
        model['mean'] = {k:float(np.mean([r[k] for r in model['fold_scores']])) for k in ('r2','rmse','mae')}
        model['r2_sample_sd'] = float(np.std([r['r2'] for r in model['fold_scores']],ddof=1))
    diagnostics = []
    for name in columns:
        a,b = pool[name].to_numpy(),sample[name].to_numpy()
        diagnostics.append([name,float(a.mean()),float(b.mean()),float(a.std(ddof=1)),float(b.std(ddof=1)),
                            float((b.mean()-a.mean())/a.std(ddof=1)),float(ks_2samp(a,b).statistic),
                            *np.quantile(a,[.1,.5,.9]).tolist(),*np.quantile(b,[.1,.5,.9]).tolist()])
    coverage = []
    for name,a,b in [('Month',pool.time.dt.to_period('M'),sample.time.dt.to_period('M')),
                     ('Turbine',pool.turbine_id,sample.turbine_id)]:
        a,b = a.value_counts(normalize=True).sort_index(),b.value_counts(normalize=True)
        coverage.extend([name,str(k),float(v),float(b.get(k,0))] for k,v in a.items())
    meta = {'pool_rows':len(pool),'sample_rows':len(sample),'pool_times':len(mean_wind),'sample_times':len(selected),
            'sample_first':sample.time.min().isoformat(),'sample_last':sample.time.max().isoformat(),
            'strata':strata,'diagnostics':diagnostics,'coverage':coverage}
    np.savez_compressed(args.work/'predictions.npz', **saved)
    (args.work/'folds.json').write_text(json.dumps({'sample':meta,'train_sheet':train_sheet,'sheets':sheets,
                                                  'scores':scores,'vif':vif,'models':models},indent=2,allow_nan=False))
    print(meta['sample_rows'],meta['pool_rows'],{k:v['mean'] for k,v in models.items()},flush=True)


if __name__ == '__main__':
    main()
