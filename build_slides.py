"""Prepare editable charts, tables and pages for WPS Presentation, using saved results only."""
from pathlib import Path
from csv import DictReader
import argparse
from pptx import Presentation
from pptx.util import Inches as I, Pt
from pptx.oxml.xmlchemy import OxmlElement as E
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN as A, MSO_ANCHOR as V, MSO_AUTO_SIZE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import (XL_CHART_TYPE as CT, XL_LEGEND_POSITION as LEG,
                             XL_TICK_MARK, XL_LABEL_POSITION, XL_MARKER_STYLE)
from pptx.oxml.ns import qn

ROOT=Path(__file__).resolve().parent
OUT=ROOT/'slides'
ASSETS=OUT/'assets'
parser=argparse.ArgumentParser()
parser.add_argument('--wps-assembly',action='store_true',help='Paste original proposal figure in WPS on slide 2')
args=parser.parse_args()
prs=Presentation()
prs.slide_width=12192000
prs.slide_height=6858000
navy='102C50'
blue='264E82'
teal='007A73'
rust='984B2E'
body='263D53'
muted='53677A'
grey='9EACBA'
white='FFFFFF'
pale='EBF6F3'
serif='Songti SC'
sans='PingFang SC'
rgb=RGBColor.from_string

def read(name):
    with (ROOT/name).open(encoding='utf-8') as f:
        return list(DictReader(f))

def font(run,sz,col,bold,face):
    f=run.font
    f.name=face
    f.size=Pt(sz)
    f.bold=bold
    f.color.rgb=rgb(col)
    rpr=run._r.get_or_add_rPr()
    rpr.set('lang','zh-CN')
    ea=E('a:ea')
    ea.set('typeface',face)
    rpr.append(ea)

def txt(s,x,y,w,h,val,sz=17,c=body,b=False,face=sans,align=A.LEFT):
    sh=s.shapes.add_textbox(I(x),I(y),I(w),I(h))
    sh.name=val[:34]
    tf=sh.text_frame
    tf.clear()
    tf.word_wrap=False
    tf.auto_size=MSO_AUTO_SIZE.NONE
    tf.margin_bottom=tf.margin_top=tf.margin_left=tf.margin_right=0
    tf.vertical_anchor=V.MIDDLE
    p=tf.paragraphs[0]
    p.alignment=align
    p.space_after=p.space_before=Pt(0)
    r=p.add_run()
    r.text=val
    font(r,sz,c,b,face)
    return sh

def slide(title=None,subtitle=None,source=''):
    s=prs.slides.add_slide(prs.slide_layouts[6])
    if title:
        txt(s,.69,.35,12,.68,title,30,navy,True,serif)
        txt(s,.72,1.15,12,.43,subtitle,16,muted)
        txt(s,.72,6.87,11.3,.32,source,11,muted)
        txt(s,12.03,6.86,.55,.32,f'{len(prs.slides):02d}',13,navy,True,'Georgia',A.RIGHT)
    return s

def table(s,x,y,widths,h,data,sz=15,highlight=(),cv=False):
    tbl=s.shapes.add_table(len(data),len(widths),I(x),I(y),I(sum(widths)),I(h)).table
    tbl.first_row=False
    tbl.horz_banding=False
    for j,w in enumerate(widths):
        tbl.columns[j].width=I(w)
    for i,row in enumerate(data):
        for j,v in enumerate(row):
            cell=tbl.cell(i,j)
            cell.margin_left=cell.margin_right=I(.07)
            cell.margin_top=cell.margin_bottom=0
            cell.vertical_anchor=V.MIDDLE
            cell.fill.solid()
            color=teal if i in highlight else body
            bg=pale if i in highlight else white
            if not i:
                color=navy
            if cv and i and j:
                color,bg=(white,teal) if i==j else (muted,'F1F5F8')
            cell.fill.fore_color.rgb=rgb(bg)
            p=cell.text_frame.paragraphs[0]
            p.alignment=A.LEFT if j==0 else A.CENTER
            p.space_after=p.space_before=Pt(0)
            cell.text_frame.word_wrap=False
            r=p.add_run()
            r.text=str(v)
            font(r,sz-1 if i==0 else sz,color,i==0 or i in highlight or (cv and i==j),sans)
            pr=cell._tc.get_or_add_tcPr()
            for side in ('L','R','T','B'):
                el=E('a:ln'+side)
                outer=(i==0 and side=='T') or (i==len(data)-1 and side=='B')
                if cv and i and j:
                    ink=white
                    el.set('w','24000')
                elif side in 'LR':
                    ink=None
                else:
                    ink=navy if outer else ('849AAF' if (side=='B' and not i) or (side=='T' and i==1) else 'CED9E2')
                    el.set('w','19050' if outer else '9000')
                if ink:
                    fill=E('a:solidFill')
                    col=E('a:srgbClr')
                    col.set('val',ink)
                    fill.append(col)
                    el.append(fill)
                else:
                    el.append(E('a:noFill'))
                pr.insert(0,el)
    return tbl

def chart(s,kind,x,y,w,h,labels,series,lo,hi,step,fmt='0.0',dlabel=None):
    d=CategoryChartData()
    d.categories=labels
    for name,vals,col in series:
        d.add_series(name,vals)
    ch=s.shapes.add_chart(kind,I(x),I(y),I(w),I(h),d).chart
    ch.has_title=False
    ch.font.name=sans
    ch.font.size=Pt(13)
    ch.font.color.rgb=rgb(muted)
    ch.has_legend=len(series)>1
    if ch.has_legend:
        ch.legend.position=LEG.BOTTOM
        ch.legend.include_in_layout=False
        ch.legend.font.size=Pt(13)
        ch.legend.font.name=sans
    a=ch.value_axis
    a.minimum_scale=lo
    a.maximum_scale=hi
    a.major_unit=step
    a.has_major_gridlines=True
    a.major_gridlines.format.line.color.rgb=rgb('D7E2E8')
    a.major_gridlines.format.line.width=Pt(.65)
    a.tick_labels.number_format=fmt
    a.tick_labels.number_format_is_linked=False
    for ax in (a,ch.category_axis):
        ax.tick_labels.font.size=Pt(12)
        ax.tick_labels.font.name=sans
        ax.tick_labels.font.color.rgb=rgb(muted)
        ax.major_tick_mark=ax.minor_tick_mark=XL_TICK_MARK.NONE
        ax.format.line.fill.background()
    lines=kind in (CT.LINE,CT.LINE_MARKERS)
    for ser,(_,_,co) in zip(ch.series,series):
        if lines:
            ser.smooth=False
            ser.format.line.color.rgb=rgb(co)
            ser.format.line.width=Pt(2.6)
            if kind==CT.LINE_MARKERS:
                ser.marker.style=XL_MARKER_STYLE.CIRCLE
                ser.marker.size=6
                ser.marker.format.fill.solid()
                ser.marker.format.fill.fore_color.rgb=rgb(co)
                ser.marker.format.line.color.rgb=rgb(co)
        else:
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb=rgb(co)
            ser.format.line.fill.background()
    if not lines:
        ch.plots[0].gap_width=75
        ch.plots[0].overlap=-10
    if dlabel:
        ch.plots[0].has_data_labels=True
        dl=ch.plots[0].data_labels
        dl.position=XL_LABEL_POSITION.OUTSIDE_END
        dl.show_value=True
        dl.font.size=Pt(12)
        dl.font.bold=True
        dl.font.color.rgb=rgb(navy)
        dl.number_format=dlabel
        dl.number_format_is_linked=False
    return ch

def label(s,x,y,w,text,color=navy,size=19):
    txt(s,x,y,w,.45,text,size,color,True,serif)

def statement(s,y,text,sz=18):
    txt(s,.72,y,12,.5,text,sz,teal,True)

def rule(s,x1,y1,x2,y2,color=grey,width=1.3,dash=None):
    sh=s.shapes.add_connector(1,I(x1),I(y1),I(x2),I(y2))
    sh.line.color.rgb=rgb(color); sh.line.width=Pt(width)
    if dash:
        sh.line.dash_style=dash
    return sh

def node(s,x,y,d,label_text,color=blue,fs=11):
    sh=s.shapes.add_shape(9,I(x),I(y),I(d),I(d))
    sh.fill.solid(); sh.fill.fore_color.rgb=rgb(color)
    sh.line.color.rgb=rgb(white); sh.line.width=Pt(1)
    tf=sh.text_frame; tf.clear(); tf.vertical_anchor=V.MIDDLE
    p=tf.paragraphs[0]; p.alignment=A.CENTER
    r=p.add_run(); r.text=label_text; font(r,fs,white,True,sans)
    return sh

def arrow(s,x1,y1,x2,y2,color=navy,width=1.5):
    sh=rule(s,x1,y1,x2,y2,color,width)
    sh.line.end_arrowhead=True
    return sh

def model_card(s,x,y,w,h,title_text,color):
    sh=s.shapes.add_shape(5,I(x),I(y),I(w),I(h))
    sh.fill.solid(); sh.fill.fore_color.rgb=rgb('F7FAFC')
    sh.line.color.rgb=rgb('D7E2E8'); sh.line.width=Pt(1)
    txt(s,x+.18,y+.11,w-.35,.3,title_text,17,color,True,serif)
    return sh

s=slide()
s.shapes.add_picture(str(ASSETS/'glassware.png'),I(7.44),I(.86),width=I(5.54))
txt(s,.78,.71,7.2,.42,'人工智能与数据科学：生物医药中的方法与实践',15,teal,True)
txt(s,.74,1.92,7.0,.6,'基于可解释机器学习的',26,navy,True,serif)
txt(s,.71,2.65,7.0,.85,'化合物易生物降解性',39,navy,True,serif)
txt(s,.71,3.50,7.0,.85,'预测与初筛决策研究',39,navy,True,serif)
txt(s,.78,4.79,7,.5,'以 UCI QSAR biodegradation 数据为例',17,muted)
txt(s,.78,6.23,6,.46,'唐晨希',20,navy,True,serif)

s=slide('只能核验五分之一的候选物，应该先选哪些？',
        '标准试验通常需要 28 天。对候选底物先做排序，有助于安排后续实验。',
        '试验依据    OECD Test No. 301, Ready Biodegradability (1992)　　示意图沿用开题报告')
if not args.wps_assembly:
    pic=s.shapes.add_picture(str(ASSETS/'qsar.png'),800100,1876425,10591800,2486025)
    pic.crop_top=pic.crop_bottom=.14793
label(s,.73,5.20,5.6,'分类问题',navy,21)
label(s,6.90,5.20,5.6,'排序问题',teal,21)
txt(s,.73,5.88,6,.52,'能否预测化合物是否达到易降解标准？',17)
txt(s,6.9,5.88,6,.52,'在 129 个名额内，能找回多少达标物？',17)

s=slide('外部验证保留了 647 条记录','开发集用于训练和交叉验证。外部表先排除与开发集重叠的样本，再合并重复记录。',
        '数据来源    UCI QSAR biodegradation（2013）与 Elsayad 等（2020）公开补充表')
table(s,.72,2.00,[2.08,1.37,1.28,1.56],2.69,[
    ['样本','总数','达标','达标率'],['开发集','1,055','356','33.7%'],
    ['原始外部表','670','191','28.5%'],['清理后外部集','647','185','28.6%']],16,(3,))
txt(s,7.65,1.95,5,.8,'670 − 22 − 1 = 647',31,navy,True,'Georgia')
txt(s,7.68,2.99,5.1,.51,'22 条与开发集的结构、描述符',17)
txt(s,7.68,3.48,5.1,.51,'或有效 CAS 号重叠。',17)
txt(s,7.68,4.17,5.1,.51,'另有 1 条在外部表内重复。',17)
label(s,.73,5.24,11,'41 个分子特征均无缺失',teal,20)
txt(s,.73,5.89,12,.47,'输入包括碳原子百分比、氮原子数和碳溴键有无等。标签、结构标识和原始划分均不进入模型。',16)

s=slide('两种模型用同一批留出样本比较','分层后按描述符组合分组。三对完全重复的记录各自留在同一折，防止训练时看到验证样本。',
        '主阈值固定为 0.50。备选阈值只根据开发集折外结果选择，外部数据不参与调参。')
label(s,.72,1.96,6,'分层分组五折交叉验证')
table(s,.71,2.62,[1.11]+[.99]*5,2.91,[['划分','第 1 折','第 2 折','第 3 折','第 4 折','第 5 折']]+
      [[str(i)]+['验证' if j==i else '训练' for j in range(1,6)] for i in range(1,6)],14,cv=True)
model_card(s,7.38,1.87,5.28,1.74,'逻辑回归　线性概率模型',blue)
# Feature nodes → weighted sum → probability
for yy,lab in [(2.53,'x₁'),(2.88,'x₂'),(3.23,'x₃')]:
    node(s,7.66,yy,.28,lab,blue,9)
    txt(s,7.99,yy-.01,.38,.27,'特征',11,muted)
    arrow(s,8.48,yy+.14,8.91,yy+.14,blue,1.1)
node(s,9.02,2.77,.65,'βᵀx',blue,12)
arrow(s,9.72,3.10,10.19,3.10,navy,1.3)
sh=s.shapes.add_shape(5,I(10.25),I(2.67),I(1.37),I(.86)); sh.fill.solid(); sh.fill.fore_color.rgb=rgb(pale); sh.line.color.rgb=rgb(teal); sh.line.width=Pt(1.4)
tf=sh.text_frame; tf.clear(); tf.vertical_anchor=V.MIDDLE; p=tf.paragraphs[0]; p.alignment=A.CENTER; r=p.add_run(); r.text='P(RB)'; font(r,18,teal,True,'Georgia')
txt(s,11.72,2.79,.72,.25,'阈值 0.50',11,muted)
model_card(s,7.38,3.81,5.28,1.88,'随机森林　多棵树的集成',teal)
# Three compact decision trees
for base_x,score in [(7.68,'树 1'),(8.64,'树 2'),(9.60,'树 3')]:
    node(s,base_x,4.34,.26,'?',teal,10)
    node(s,base_x-.18,4.86,.22,'0',blue,8); node(s,base_x+.20,4.86,.22,'1',rust,8)
    rule(s,base_x+.13,4.60,base_x-.07,4.85,teal,.9); rule(s,base_x+.13,4.60,base_x+.31,4.85,teal,.9)
    txt(s,base_x-.18,5.13,.62,.22,score,10,muted,False,sans,A.CENTER)
    arrow(s,base_x+.43,4.72,10.39,4.72,teal,.9)
node(s,10.47,4.38,.67,'平均',teal,12)
arrow(s,11.20,4.72,11.53,4.72,navy,1.2)
sh=s.shapes.add_shape(5,I(11.52),I(4.28),I(.96),I(.86)); sh.fill.solid(); sh.fill.fore_color.rgb=rgb(pale); sh.line.color.rgb=rgb(teal); sh.line.width=Pt(1.2)
tf=sh.text_frame; tf.clear(); tf.vertical_anchor=V.MIDDLE; p=tf.paragraphs[0]; p.alignment=A.CENTER; r=p.add_run(); r.text='P(RB)'; font(r,15,teal,True,'Georgia')
txt(s,7.65,5.35,5,.22,'随机抽样、随机特征、平均预测',11,muted,False,sans,A.CENTER)
statement(s,5.99,'分类看 F1，排序看平均精度（AP），固定名额看达标物命中数。')

s=slide('开发集上，逻辑回归少漏判，随机森林少误报','若全部判为未达标，准确率仍有 66.3%，却会漏掉全部 356 条达标记录。',
        '首轮结果合并全部折外预测计算。多数类基线没有预测为正的记录，精确率无定义。')
table(s,.72,1.92,[2.63,1.42,1.65,1.65,1.32,1.76,1.44],1.94,[
    ['模型','F1','精确率','召回率','AP','ROC-AUC','Brier'],
    ['逻辑回归','0.812','0.818','0.806','0.870','0.925','0.098'],
    ['随机森林','0.809','0.849','0.772','0.895','0.936','0.093'],
    ['多数类基线','0.000','—','0.000','0.335','0.496','0.224']],15,(2,))
rr=read('results/repeat_metrics.csv')
label(s,.73,4.12,7,'20 轮重复划分的折外 F1',navy,17)
chart(s,CT.LINE_MARKERS,.61,4.61,7.1,2.08,[str(i) for i in range(1,21)],
    [(n,[float(r['f1']) for r in rr if r['model']==m],c) for m,n,c in [('LR','逻辑回归',blue),('RF','随机森林',teal)]],
    .77,.83,.02,'0.00')
label(s,8.09,4.26,4,'同一阈值下的取舍',navy,19)
txt(s,8.09,5.00,4.6,.42,'逻辑回归多找回 12 条达标物。',16,blue,True)
txt(s,8.09,5.68,4.6,.42,'随机森林少误报 15 条。',16,teal,True)

s=slide('支持向量机的折外 F1 最高，外部排名第二','五种模型共用同一套输入与验证折。另用三种树模型对照训练和验证表现，检查过拟合。',
        '左表将折外预测合并计分。右图为各折 F1 的算术平均。补充模型未用于调整主模型。')
label(s,.72,1.99,6.9,'五种分类器的内部与外部表现')
table(s,.71,2.67,[1.99,1.12,1.17,1.14,1.17],2.96,[
    ['模型','折外 F1','折外 AP','外部 F1','外部 AP'],
    ['逻辑回归','0.812','0.870','0.765','0.789'],
    ['随机森林','0.809','0.895','0.795','0.855'],
    ['高斯朴素贝叶斯','0.668','0.660','0.689','0.710'],
    ['LDA','0.789','0.852','0.708','0.747'],
    ['RBF-SVM','0.816','0.889','0.768','0.800']],14,(2,))
label(s,7.84,1.99,5,'树模型的训练与验证 F1')
chart(s,CT.COLUMN_CLUSTERED,7.53,2.56,5.16,3.16,['树桩','完整单树','随机森林'],
      [('训练',[.667,1,1],'9EBDD5'),('验证',[.637,.717,.809],teal)],0,1.2,.4,'0.0','0.000')
statement(s,6.01,'单树与森林的训练 F1 都是 1.000，验证 F1 却分别为 0.717 和 0.809。',17)

s=slide('外部验证中，随机森林少误报 9 条，少漏判 3 条','外部集共有 185 条达标物，随机森林找回 138 条，逻辑回归找回 135 条。',
        '主阈值为 0.50。含卤组仅有 17 条达标记录，子组结果需要在更多样本中复核。')
table(s,.72,1.93,[2.13,1.02,1.02,1.02,1.02,1.29,1.58,1.56,1.27],1.76,[
    ['模型','真阳性','误报','漏判','真阴性','F1','精确率','召回率','AP'],
    ['逻辑回归','135','33','50','429','0.765','0.804','0.730','0.789'],
    ['随机森林','138','24','47','438','0.795','0.852','0.746','0.855']],15,(2,))
label(s,.73,4.04,6,'按是否含卤分组的召回率',size=18)
chart(s,CT.BAR_CLUSTERED,.61,4.56,6.4,2.10,['含卤','不含卤'],[
    ('逻辑回归',[.17647,.78571],blue),('随机森林',[.17647,.80357],teal)],0,1,.25,'0%','0.0%')
txt(s,7.67,4.03,4.6,.86,'3 / 17',39,rust,True,'Georgia')
txt(s,7.7,5.17,5,.44,'两种模型都只找回 3 条含卤达标物。',16,navy,True)
txt(s,7.7,5.84,5,.44,'这类候选物即使得分低，也值得抽查。',16)

s=slide('先核验 129 条，随机森林能找回 114 条达标物','将 647 条外部记录按得分从高到低排序，取前 20%。随机抽取相同数量，期望命中 36.9 条。',
        '20% 为假设名额。若名额扩大到 50%，逻辑回归命中 173 条，随机森林命中 170 条。')
table(s,.72,1.92,[2.31,1.63,1.68,2.18,2.10,1.95],1.73,[
    ['模型','达标数','命中率','达标物召回率','随机期望','提升倍数'],
    ['逻辑回归','109','0.845','0.589','36.9','2.96'],
    ['随机森林','114','0.884','0.616','36.9','3.09']],15,(2,))
label(s,.73,3.96,7,'不同核验名额下累计找回的达标物数量',size=17)
bud=read('results/budget.csv')
chart(s,CT.COLUMN_CLUSTERED,.65,4.45,7.02,2.26,['10%','20%','30%','50%'],
    [(n,[int(r['hits']) for r in bud if r['model']==m],c) for m,n,c in [('LR','逻辑回归',blue),('RF','随机森林',teal)]],
    0,200,50,'0','0')
txt(s,8.07,4.02,4.38,.81,'88.4%',38,teal,True,'Georgia')
txt(s,8.09,5.09,4.62,.47,'随机森林名单中，114 / 129 达标。',16,navy,True)
txt(s,8.09,5.80,4.8,.47,'仍有 71 条达标物留在名单之外。',16)

s=slide('组间差异大，模型就一定依赖这个特征吗？','秩和检验比较两类化合物的特征分布。置换重要性衡量打乱某个特征后，模型的 AP 下降多少。',
        '双侧 Mann–Whitney U 检验以 1,052 条去重记录为样本。两图横轴量程不同，条长仅作图内比较。')
importance=read('results_independent/interpretation/permutation_importance.csv')
for ix,(model,name,c,hi,step) in enumerate([('LR','逻辑回归',blue,.15,.05),('RF','随机森林',teal,.03,.01)]):
    x=.7+ix*6.12
    label(s,x,1.95,5.8,name+'的前五项特征',c)
    d=[r for r in importance if r['model']==model][:5][::-1]
    chart(s,CT.BAR_CLUSTERED,x-.08,2.57,5.9,2.82,[r['feature'] for r in d],
          [('AP 平均降幅',[float(r['mean']) for r in d],c)],0,hi,step,'0.00','0.000')
statement(s,5.59,'41 项检验中，BH 校正后 36 项达到阈值，BY 校正后为 34 项。',17)
txt(s,.72,6.18,12,.42,'两种模型最依赖的前五项特征没有重合。组间显著差异不能替代模型解释，也不能证明因果关系。',15)

s=slide('重抽样后，排序优势比分类优势更稳定','所有差值均为随机森林减去逻辑回归。区间包含零时，数据仍允许两模型持平。',
        '固定模型时配对重抽外部记录 10,000 次。重新拟合时同时重抽开发集与外部集，共 1,000 次。')
table(s,.72,2.02,[2.72,1.69,3.64,3.8],2.67,[
    ['指标差值','点估计','固定模型 95% 区间','重新拟合 95% 区间'],
    ['外部 F1','0.031','−0.002 至 0.065','−0.021 至 0.098'],
    ['外部 AP','0.066','0.025 至 0.109','0.011 至 0.135'],
    ['前 20% 命中数','5','0 至 16','0 至 19']],17,(2,))
label(s,.74,5.15,5.7,'AP 差值区间全在零以上',teal,21)
label(s,6.79,5.15,5.9,'F1 和命中数差值区间包含零',rust,21)
txt(s,.74,5.91,5.98,.47,'支持优先用随机森林给候选物排序。',17)
txt(s,6.79,5.91,5.9,.47,'不能保证每次都多找回达标物。',17)

s=slide('建议用随机森林排序，保留低分抽查','20% 核验名额下，随机森林找回 114 条达标物，约为随机抽取期望的 3.09 倍。',
        '数据、代码与论文    github.com/booboox/biodegradation-ml')
s.shapes.add_picture(str(ASSETS/'pipette.png'),I(9.00),I(1.7),height=I(4.98))
for i,(title,one,two) in enumerate([
    ('候选物怎么选','优先核验高分候选，含卤低分样本另留抽查名额。','名额变化可能改变模型排名，逻辑回归应保留作对照。'),
    ('结论适用于哪里','当前证据只支持相近数据中的初筛，尚需前瞻验证。','模型无法确定具体的代谢通路、作用机制或降解速率。'),
    ('AI 辅助与核验','ChatGPT 和 Codex 辅助编程、绘图与写作。','在 tcx 上复算指标，核实 BH 校正后有 36 项达标，纠正初稿误计。')]):
    y=1.91+i*1.62
    label(s,.73,y,8.5,title,teal if i==0 else navy,19)
    txt(s,.73,y+.53,8.65,.43,one,16)
    txt(s,.73,y+.98,8.65,.43,two,16)
notes=(OUT/'speaker-notes.md').read_text().split('## ')[1:]
assert len(notes)==len(prs.slides)==11
for s,note in zip(prs.slides,notes):
    s.notes_slide.notes_text_frame.text=note.strip()
prs.core_properties.author='唐晨希'
prs.core_properties.title='基于可解释机器学习的化合物易生物降解性预测与初筛决策研究'
prs.core_properties.comments=''
(OUT/'rendered').mkdir(exist_ok=True)
prs.save(OUT/('rendered/WPS-assembly.pptx' if args.wps_assembly else 'biodegradation_presentation.pptx'))
