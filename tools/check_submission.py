"""Compare reported table cells against the archived CSVs, without Office."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import csv
import re

ROOT = Path(__file__).resolve().parents[1]


def rows(name):
    with (ROOT/'results'/name).open(encoding='utf-8') as f:
        return list(csv.DictReader(f))


def tables(root):
    return [[[ ''.join(t.text or '' for t in cell.findall('.//{*}t'))
               for cell in row.findall('{*}tc')]
              for row in tab.findall('{*}tr')[1:]]
            for tab in root.findall('.//{*}tbl')]


def rounded(x):
    return f'{float(x):.3f}' if x else '—'


def check():
    with ZipFile(ROOT/'paper/manuscript.docx') as doc:
        root = ET.fromstring(doc.read('word/document.xml'))
        paper = tables(root)
        body = ''.join(t.text or '' for t in root.findall('.//{*}t')).split('1 引言')[1].split('参考文献')[0]
        print('Body including captions and tables, non-space characters:',len(re.sub(r'\s','',body)))
    with ZipFile(ROOT/'slides/biodegradation_presentation.pptx') as deck:
        slides = [tables(ET.fromstring(deck.read(f'ppt/slides/slide{i}.xml')))[0]
                  for i in (5,6,7,8,10)]
        notes = (ROOT/'slides/speaker-notes.md').read_text().split('## ')[1:]
        assert len(notes)==11
        for i,note in enumerate(notes,1):
            xml = ET.fromstring(deck.read(f'ppt/notesSlides/notesSlide{i}.xml'))
            assert note[:6] in ''.join(t.text or '' for t in xml.findall('.//{*}t'))
    metrics = {(r['scenario'],r['model']):r for r in rows('metrics.csv')}
    comp = {(r['scenario'],r['model']):r for r in rows('course_extensions/course_models_metrics.csv')}
    budget = {r['model']:r for r in rows('budget.csv') if r['budget_pct']=='20'}
    ci = {(r['method'],r['metric']):r for r in rows('intervals.csv') if r['model']=='RF-LR'}
    for i,name in enumerate(['LR','RF','majority']):
        r=metrics['oof',name]
        assert paper[0][i][1:]==slides[0][i][1:]==[rounded(r[k]) for k in ('f1','precision','recall','ap','auc','brier')]
        if name=='majority':
            continue
        r=metrics['external_clean',name]
        values=[r[k] for k in ('tp','fp','fn','tn')]+[rounded(r[k]) for k in ('f1','precision','recall','ap','brier')]
        assert paper[2][i][1:]==values and slides[2][i][1:]==values[:-1]
        b=budget[name]
        values=[b['hits'],rounded(b['precision']),rounded(b['recall']),f"{float(b['random_mean']):.1f}",f"{float(b['lift']):.2f}"]
        assert paper[3][i][1:]==['20%',b['k']]+values and slides[3][i][1:]==values
    for i,name in enumerate(['LR','RF','GaussianNB','LDA','SVM-RBF']):
        assert paper[1][i][1:]==slides[1][i][1:]==[rounded(comp[s,name][k]) for s in ('oof','external_clean') for k in ('f1','ap')]
    for i,key in enumerate(['f1','ap','hits20']):
        fmt = (lambda x: str(int(float(x)))) if key=='hits20' else rounded
        values=[fmt(ci['fixed',key]['estimate'])]
        for method in ('fixed','refit'):
            values.append(' 至 '.join(fmt(ci[method,key][col]) for col in ('low','high')).replace('-','−'))
        assert paper[4][i][1:]==slides[4][i][1:]==values
    print('PASS: five manuscript results tables, five corresponding slide tables and 11 note headings')


if __name__=='__main__':
    check()
