"""Compare all six editable chart caches and embedded sheets with archived results."""
from io import BytesIO
from statistics import mean
from math import isclose
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from openpyxl import load_workbook
from tools.check_submission import ROOT, rows


def expected():
    repeats = rows('repeat_metrics.csv')
    yield [[float(r['f1']) for r in repeats if r['model']==name] for name in ('LR','RF')]
    tree=rows('course_extensions/complexity_folds.csv')
    yield [[mean(float(r[col]) for r in tree if r['model']==m)
            for m in ('stump','tree','RF')] for col in ('train_f1','valid_f1')]
    sub=rows('subgroups.csv')
    yield [[float(next(r['recall'] for r in sub if r['scenario']==sc and r['model']==m))
            for sc in ('nX>0','nX=0')] for m in ('LR','RF')]
    yield [[int(r['hits']) for r in rows('budget.csv') if r['model']==m] for m in ('LR','RF')]
    imp=rows('../results_independent/interpretation/permutation_importance.csv')
    for m in ('LR','RF'):
        yield [[float(r['mean']) for r in imp if r['model']==m][:5][::-1]]


def check():
    with ZipFile(ROOT/'slides/biodegradation_presentation.pptx') as deck:
        sheets=sorted(n for n in deck.namelist() if n.startswith('ppt/embeddings/') and n.endswith('.xlsx'))
        assert len(sheets)==6
        for i, values in enumerate(expected(),1):
            chart=ET.fromstring(deck.read(f'ppt/charts/chart{i}.xml'))
            series=chart.findall('.//{*}ser')
            ws=load_workbook(BytesIO(deck.read(sheets[i-1])),data_only=True).active
            assert len(series)==len(values)
            for j,(ser,want) in enumerate(zip(series,values)):
                got=[float(el.text) for el in ser.findall('.//{*}val//{*}pt/{*}v')]
                assert len(got)==len(want)
                tol={2:.000501,3:.0000051}.get(i,1e-12)
                for k,(a,b) in enumerate(zip(got,want)):
                    assert isclose(a,b,abs_tol=tol), (i,j,k,a,b)
                    assert isclose(a,ws.cell(k+2,j+2).value,abs_tol=1e-12)
            print(f'PASS chart {i}: {len(series)} data series, {len(values[0])} categories, workbook and CSV')


if __name__=='__main__':
    check()
