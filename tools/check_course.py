"""Check supplementary predictions, ranks, multiplicity and complexity summaries."""
from pathlib import Path
import argparse
import numpy as np
import pandas as pd
from scipy.stats import false_discovery_control, rankdata, norm
from sklearn.metrics import f1_score, average_precision_score, confusion_matrix
from src.data import FEATURES, load

def check(main, extra):
    metrics = pd.read_csv(extra/'course_models_metrics.csv').set_index(['scenario','model'])
    for key, suffix in [('oof','oof'), ('external_clean','external')]:
        pred = pd.read_csv(extra/f'course_models_{suffix}.csv')
        ref = pd.read_csv(main/f'{key}.csv')
        for col in ['id','y'] + (['fold'] if key == 'oof' else []):
            np.testing.assert_array_equal(pred[col], ref[col])
        for name in ['LR','RF','GaussianNB','LDA','SVM-RBF']:
            p = pred[name]
            assert p.between(0,1).all()
            if name in ['LR','RF']:
                np.testing.assert_allclose(p,ref[name],atol=1e-12,rtol=1e-10)
            row = metrics.loc[(key,name)]
            np.testing.assert_array_equal(confusion_matrix(pred.y,p>=.5).ravel(),row[['tn','fp','fn','tp']])
            np.testing.assert_allclose([f1_score(pred.y,p>=.5), average_precision_score(pred.y,p)],row[['f1','ap']])
    du = load().dev.drop_duplicates('group')
    a = du.y.to_numpy() == 1
    n, m = int(a.sum()), int((~a).sum())
    tests = pd.read_csv(extra/'descriptor_tests_bh.csv').set_index('feature')
    assert set(tests.index) == set(FEATURES) and len(tests) == 41
    for feature, row in tests.iterrows():
        x = du[feature].to_numpy()
        u = rankdata(x)[a].sum() - n*(n+1)/2
        counts = np.unique(x, return_counts=True)[1]
        size = n+m
        var = n*m/12*(size+1-(counts**3-counts).sum()/(size*(size-1)))
        p = 2*norm.sf(max(abs(u-n*m/2)-.5,0)/np.sqrt(var))
        np.testing.assert_allclose([u,p,2*u/(n*m)-1],[row.U,row.p_raw,row.rank_biserial],rtol=1e-8)
    np.testing.assert_allclose(false_discovery_control(tests.p_raw,method='bh'),tests.q_BH,rtol=1e-8)
    np.testing.assert_array_equal(tests.q_BH<=.05,tests.significant_q05)
    assert sum(tests.significant_q05)==36
    gaps = pd.read_csv(extra/'complexity_folds.csv')
    assert len(gaps)==15 and gaps.groupby('model').fold.nunique().eq(5).all()
    np.testing.assert_allclose(gaps.train_f1-gaps.valid_f1,gaps.gap,atol=1e-12)
    oof = pd.read_csv(main/'oof.csv')
    for row in gaps[gaps.model=='RF'].itertuples():
        fold = oof[oof.fold==row.fold]
        np.testing.assert_allclose(row.valid_f1,f1_score(fold.y,fold.RF>=.5))
    print('PASS: five models, grouped folds, external scores, 41 rank tests and BH correction')
    print(n,m,'BH',sum(tests.q_BH<=.05),'BY',sum(tests.q_BY<=.05))
    print(gaps.groupby('model')[['train_f1','valid_f1','gap']].mean())

if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--main', type=Path, default=Path('results'))
    parser.add_argument('--extra', type=Path, default=Path('results/course_extensions'))
    args = parser.parse_args()
    check(args.main, args.extra)
