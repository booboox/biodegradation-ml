from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import MSO_AUTO_SIZE

ROOT=Path(__file__).resolve().parent
OUT=ROOT/'slides'; OUT.mkdir(exist_ok=True)
prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
blank=prs.slide_layouts[6]
NAVY=RGBColor(25,54,92); BLUE=RGBColor(53,91,143); TEAL=RGBColor(0,132,124); BROWN=RGBColor(139,83,55); LIGHT=RGBColor(239,244,248); MID=RGBColor(112,132,152); TEXT=RGBColor(30,47,68); WHITE=RGBColor(255,255,255); GREY=RGBColor(92,107,122)
FONT='Noto Sans CJK SC'


def set_font(run,size=18,bold=False,color=TEXT,font=FONT):
    run.font.name=font
    try:
        run._r.get_or_add_rPr().latin.typeface=font
    except Exception:
        pass
    run.font.size=Pt(size); run.font.bold=bold; run.font.color.rgb=color

def box(slide,x,y,w,h,text='',size=18,color=TEXT,bold=False,align=PP_ALIGN.LEFT,fill=None,line=None,margin=0.08):
    if fill is None:
        sh=slide.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
    else:
        sh=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h)); sh.fill.solid(); sh.fill.fore_color.rgb=fill
        sh.line.color.rgb=line or fill
    tf=sh.text_frame; tf.clear(); tf.word_wrap=True; tf.margin_left=Inches(margin); tf.margin_right=Inches(margin); tf.margin_top=Inches(margin); tf.margin_bottom=Inches(margin); tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    p=tf.paragraphs[0]; p.alignment=align; p.space_after=Pt(0)
    r=p.add_run(); r.text=text; set_font(r,size,bold,color)
    return sh

def title(slide,text,subtitle=None):
    box(slide,0.65,0.35,12.0,0.55,text,27,NAVY,True)
    if subtitle: box(slide,0.68,0.92,11.9,0.35,subtitle,13,GREY,False)
    # thin accent
    sh=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(0.66),Inches(1.32),Inches(1.1),Inches(0.05)); sh.fill.solid(); sh.fill.fore_color.rgb=TEAL; sh.line.fill.background()

def footer(slide):
    box(slide,0.68,7.12,10.5,0.2,'化合物易生物降解性预测与初筛决策研究',9,GREY)
    box(slide,12.1,7.12,0.55,0.2,str(len(prs.slides)),9,GREY,False,PP_ALIGN.RIGHT)

def add_bullets(slide,x,y,w,h,items,size=17,color=TEXT,bullet_color=None,spacing=5):
    sh=slide.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); tf=sh.text_frame; tf.clear(); tf.word_wrap=True; tf.margin_left=Inches(.08); tf.margin_right=Inches(.04); tf.margin_top=Inches(.03); tf.margin_bottom=Inches(.03)
    for i,item in enumerate(items):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.text=''; p.level=0; p.space_after=Pt(spacing); p.line_spacing=1.15
        p.text='• '+item
        for r in p.runs: set_font(r,size,False,color)
    return sh

def add_table(slide,x,y,w,h,headers,rows,col_widths=None,font_size=13):
    rowsn=len(rows)+1; cols=len(headers)
    sh=slide.shapes.add_table(rowsn,cols,Inches(x),Inches(y),Inches(w),Inches(h)); tbl=sh.table
    if col_widths:
        for i, cw in enumerate(col_widths): tbl.columns[i].width=Inches(cw)
    for i,hdr in enumerate(headers):
        c=tbl.cell(0,i); c.text=str(hdr); c.fill.solid(); c.fill.fore_color.rgb=RGBColor(217,234,247)
    for r,row in enumerate(rows,1):
        for cidx,val in enumerate(row):
            c=tbl.cell(r,cidx); c.text=str(val); c.fill.solid(); c.fill.fore_color.rgb=WHITE if r%2 else RGBColor(247,250,252)
    for r in range(rowsn):
        for c in range(cols):
            cell=tbl.cell(r,c); cell.margin_left=Inches(.04); cell.margin_right=Inches(.04); cell.margin_top=Inches(.02); cell.margin_bottom=Inches(.02); cell.vertical_anchor=MSO_ANCHOR.MIDDLE
            for p in cell.text_frame.paragraphs:
                p.alignment=PP_ALIGN.CENTER
                for run in p.runs: set_font(run,font_size, r==0, NAVY if r==0 else TEXT)
    return sh

def add_img(slide,path,x,y,w=None,h=None):
    return slide.shapes.add_picture(str(path),Inches(x),Inches(y),width=Inches(w) if w else None,height=Inches(h) if h else None)

def pill(slide,x,y,w,text,fill=LIGHT,color=NAVY):
    return box(slide,x,y,w,0.4,text,13,color,True,PP_ALIGN.CENTER,fill,fill,.03)

# 1 cover
s=prs.slides.add_slide(blank); s.background.fill.solid(); s.background.fill.fore_color.rgb=WHITE
box(s,0.75,0.6,11.9,0.95,'基于可解释机器学习的化合物易生物降解性预测与初筛决策研究',30,NAVY,True)
box(s,0.78,1.65,11.5,0.45,'以 UCI QSAR biodegradation 数据为例',18,GREY)
# diagram
for x,label,col in [(1.25,'化合物',NAVY),(4.4,'41 个分子\n描述符',BLUE),(8.2,'预测概率',TEAL)]:
    sh=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x),Inches(3.0),Inches(2.15),Inches(1.15)); sh.fill.solid(); sh.fill.fore_color.rgb=LIGHT; sh.line.color.rgb=col; sh.line.width=Pt(2)
    tf=sh.text_frame; tf.clear(); tf.vertical_anchor=MSO_ANCHOR.MIDDLE; p=tf.paragraphs[0]; p.alignment=PP_ALIGN.CENTER; r=p.add_run(); r.text=label; set_font(r,20,True,col)
for x in [3.55,7.0]:
    sh=s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,Inches(x),Inches(3.35),Inches(.7),Inches(.42)); sh.fill.solid(); sh.fill.fore_color.rgb=NAVY; sh.line.color.rgb=NAVY
box(s,10.75,3.02,1.6,0.45,'RB',17,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,10.75,3.72,1.6,0.45,'NRB',17,BROWN,True,PP_ALIGN.CENTER,RGBColor(247,237,232),BROWN)
box(s,0.8,5.45,11.4,0.55,'研究目标  比较预测性能，识别关键描述符，评估有限预算下的候选物优先级排序',18,TEXT)
box(s,0.8,6.5,11.4,0.35,'作者：唐晨希  |  课程大作业汇报',13,GREY)
footer(s)

# 2 question
s=prs.slides.add_slide(blank); title(s,'如果只能核验五分之一的候选物，应该先选哪些？','微生物代谢通路研究需要安排候选底物的核验顺序。这里以标准试验达标（RB）作为筛查目标。');
box(s,.8,1.75,3.75,3.6,'',20,NAVY,True,PP_ALIGN.LEFT,LIGHT,NAVY)
box(s,1.05,1.92,3.2,.38,'1 预测能力',20,NAVY,True)
add_bullets(s,1.05,2.35,3.3,2.5,['随机森林相对于逻辑回归，是否提高 RB 识别能力？','结果能否在外部验证表中保持？'],16)
box(s,4.8,1.75,3.75,3.6,'',20,NAVY,True,PP_ALIGN.LEFT,LIGHT,NAVY)
box(s,5.05,1.92,3.2,.38,'2 解释性',20,NAVY,True)
add_bullets(s,5.05,2.35,3.3,2.5,['哪些描述符对预测贡献较大？','重要性在不同验证折中是否稳定？'],16)
box(s,8.8,1.75,3.75,3.6,'',20,NAVY,True,PP_ALIGN.LEFT,LIGHT,NAVY)
box(s,9.05,1.92,3.2,.38,'3 初筛决策',20,NAVY,True)
add_bullets(s,9.05,2.35,3.3,2.5,['调整阈值如何影响漏判与误报？','有限名额下排序是否优于随机选择？'],16)
box(s,1.1,5.85,11.2,.55,'模型只预测能否达到易生物降解标准，无法确定代谢通路或降解机制。',18,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
footer(s)

# 3 data
s=prs.slides.add_slide(blank); title(s,'从 670 条外部记录中保留 647 条用于验证','开发集来自 UCI QSAR biodegradation，外部表来自 Elsayad 等（2020）的公开补充材料。');
add_table(s,.9,1.65,6.3,2.15,['数据部分','记录','RB','描述符','用途'],[['开发集','1,055','356','41','模型拟合与交叉验证'],['外部表','670','191','41','重叠审计与外部评估'],['清理外部集','647','185','41','主外部验证']],col_widths=[1.4,1.1,1.0,1.2,1.9],font_size=13)
box(s,7.65,1.65,4.65,2.15,'',18,NAVY,True,PP_ALIGN.LEFT,LIGHT,NAVY)
box(s,8.0,1.72,3.9,.42,'开发集类别占比',16,NAVY,True,PP_ALIGN.CENTER)
box(s,8.0,2.25,3.9,.6,'达标 RB  33.7%',24,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,8.0,3.05,3.9,.6,'未达标 NRB  66.3%',24,BROWN,True,PP_ALIGN.CENTER,RGBColor(247,237,232),BROWN)
box(s,.9,4.25,11.4,.45,'变量类型与数据隔离',18,NAVY,True)
add_bullets(s,1.1,4.8,11,1.65,['41 项输入涵盖连续量、原子计数和二元指标。标签为二分类名义变量。','外部集剔除与开发集重叠的 22 条记录和外部重复的 1 条记录','所有输入均为有限值且无缺失。3 对相同描述符组合各自放入同一折。','标签、CAS、SMILES 和原始数据划分不进入模型'],16)
footer(s)

# 4 design
s=prs.slides.add_slide(blank); title(s,'两种模型共用五折划分，外部数据只用于评估','逻辑回归用 L2 正则化限制系数波动。随机森林对 500 棵自助抽样树的预测取平均。');
steps=[('数据核验','哈希、标签、\n重复与重叠'),('模型训练','逻辑回归\n随机森林'),('内部验证','分层分组\n五折交叉验证'),('外部验证','647 条清理\n外部记录'),('初筛解释','阈值、排序\n置换重要性')]
for i,(lab,sub) in enumerate(steps):
    x=0.75+i*2.48
    sh=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x),Inches(2.4),Inches(1.9),Inches(1.45)); sh.fill.solid(); sh.fill.fore_color.rgb=LIGHT; sh.line.color.rgb=[NAVY,BLUE,TEAL,BLUE,NAVY][i]; sh.line.width=Pt(2)
    tf=sh.text_frame; tf.clear(); tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    p=tf.paragraphs[0]; p.alignment=PP_ALIGN.CENTER; r=p.add_run(); r.text=lab; set_font(r,17,True,NAVY)
    p=tf.add_paragraph(); p.alignment=PP_ALIGN.CENTER; r=p.add_run(); r.text=sub; set_font(r,13,False,GREY)
    if i<4:
        ar=s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,Inches(x+1.95),Inches(2.91),Inches(.42),Inches(.35)); ar.fill.solid(); ar.fill.fore_color.rgb=NAVY; ar.line.color.rgb=NAVY
box(s,1.25,4.55,10.75,.75,'分类看 F1，排序看平均精度（AP），固定名额看命中数',19,WHITE,True,PP_ALIGN.CENTER,NAVY,NAVY)
box(s,1.25,5.6,10.75,.75,'主阈值固定为 0.50。备选阈值只用开发集折外预测选择。',18,NAVY,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
footer(s)

# 5 internal
s=prs.slides.add_slide(blank); title(s,'开发集上，逻辑回归 F1 略高，随机森林 AP 更高','全判为未达标也有 66.3% 的准确率，但会漏掉全部 356 条 RB。');
add_table(s,.75,1.65,6.2,2.0,['模型','F1','精确率','召回率','AP','ROC-AUC','Brier'],[['逻辑回归','0.812','0.818','0.806','0.870','0.925','0.098'],['随机森林','0.809','0.849','0.772','0.895','0.936','0.093'],['多数类基线','0.000','—','0.000','0.335','0.496','0.224']],col_widths=[1.3,0.8,1,1,0.8,1.0,0.8],font_size=12)
add_img(s,ROOT/'results_independent/figures/01_repeats.png',7.52,2.15,5.45)
box(s,.85,4.15,6.1,.85,'逻辑回归找回 287 条 RB，比森林多 12 条',18,NAVY,True,PP_ALIGN.CENTER,RGBColor(229,237,248),BLUE)
box(s,.85,5.15,6.1,.85,'随机森林误报 49 条，比回归少 15 条',18,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,.85,6.2,11.2,.45,'20 轮重复划分的平均 F1  逻辑回归 0.805  |  随机森林 0.796',15,GREY,False,PP_ALIGN.CENTER)
footer(s)

# Supplementary methods
s=prs.slides.add_slide(blank)
title(s,'折外 F1 最高的支持向量机，在外部集上排第二','五种分类器共用相同的特征、分组和主阈值。下方的树深度对照只使用开发集。')
add_table(s,.82,1.65,11.7,2.95,['分类器','折外 F1','折外 AP','外部 F1','外部 AP'],[
    ['逻辑回归','0.812','0.870','0.765','0.789'],
    ['随机森林','0.809','0.895','0.795','0.855'],
    ['高斯朴素贝叶斯','0.668','0.660','0.689','0.710'],
    ['线性判别分析（LDA）','0.789','0.852','0.708','0.747'],
    ['支持向量机（RBF 核）','0.816','0.889','0.768','0.800']],
    col_widths=[3.7,2,2,2,2],font_size=16)
box(s,.8,4.9,11.7,.45,'不限深度单树与森林的训练 F1 均为 1.000，验证表现却不同',19,TEAL,True)
box(s,.8,5.48,11.7,.55,'五折平均验证 F1        只分裂一次的树  0.637       不限深度单树  0.717       随机森林  0.809',17,NAVY,True)
box(s,.8,6.23,11.7,.4,'树桩训练 F1 也只有 0.667，提示欠拟合。单树的训练与验证差距最大，提示过拟合。',15,GREY)
footer(s)

# 6 external
s=prs.slides.add_slide(blank); title(s,'外部验证中，随机森林少误报 9 条，少漏判 3 条','清理后的外部集包含 647 条记录，其中 185 条 RB');
add_table(s,.7,1.55,5.8,2.15,['模型','TP','FP','FN','TN','F1','精确率','召回率','AP'],[['逻辑回归','135','33','50','429','0.765','0.804','0.730','0.789'],['随机森林','138','24','47','438','0.795','0.852','0.746','0.855']],col_widths=[1.15,.5,.5,.5,.5,.55,.75,.7,.55],font_size=11)
add_img(s,ROOT/'results_independent/figures/02_external.png',6.82,1.85,6.1)
box(s,.95,4.25,5.55,.72,'F1  +0.031',20,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,.95,5.12,5.55,.72,'AP  +0.066  |  Brier −0.014',18,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,.95,6.0,5.55,.58,'差值均为随机森林减逻辑回归。',14,GREY,False,PP_ALIGN.CENTER)
box(s,6.88,5.12,5.9,1.05,'含卤子组是两种模型的共同弱点。\n17 条达标记录中，两者各自只找回 3 条。',16,BROWN,True,PP_ALIGN.CENTER)
footer(s)

# 7 threshold budget
s=prs.slides.add_slide(blank); title(s,'只核验 129 条时，随机森林找回 114 条达标记录','按得分从高到低选取 647 条中的前 20%，随机抽取相同数量的期望命中数为 36.9 条。');
add_table(s,.8,1.55,5.25,2.0,['模型','RB 命中','命中率','RB 召回率','随机期望','提升倍数'],[['逻辑回归','109','0.845','0.589','36.9','2.96'],['随机森林','114','0.884','0.616','36.9','3.09']],col_widths=[1.35,.85,.95,1.15,1.0,.95],font_size=12)
add_img(s,ROOT/'results_independent/figures/03_budget.png',7.03,1.9,5.95)
box(s,.9,4.15,5.0,.9,'随机森林多找回 5 条 RB',20,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,.9,5.25,5.0,.9,'仍有 71 条 RB 留在名单之外',18,NAVY,True,PP_ALIGN.CENTER,RGBColor(235,241,247),NAVY)
box(s,.9,6.35,11.0,.35,'名额扩大到 50% 时，逻辑回归命中 173 条，随机森林命中 170 条。排序选择取决于预算。',13,GREY,False,PP_ALIGN.CENTER)
footer(s)

# 8 explain
s=prs.slides.add_slide(blank); title(s,'组间差异和模型依赖程度回答两个不同的问题','在留出折中打乱一个变量，观察 AP 下降多少。降幅越大，模型越依赖该变量。');
add_img(s,ROOT/'results_independent/figures/05_feature_importance.png',0.55,1.85,7.6)
box(s,8.25,1.65,4.2,.7,'逻辑回归最依赖 nCb-',18,NAVY,True,PP_ALIGN.CENTER,RGBColor(229,237,248),BLUE)
box(s,8.25,2.45,4.2,.8,'打乱后 AP 平均下降 0.118',17,NAVY,True,PP_ALIGN.CENTER,LIGHT,NAVY)
box(s,8.25,3.65,4.2,.7,'随机森林最依赖 SpMax_L',18,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,8.25,4.45,4.2,.8,'打乱后 AP 平均下降 0.022',17,TEAL,True,PP_ALIGN.CENTER,LIGHT,TEAL)
box(s,.8,5.78,11.9,.85,'双侧 Mann–Whitney U 检验比较两组分布。41 项中，BH 校正后有 36 项达到 0.05 阈值，\n更保守的 BY 校正后有 34 项。检验结果未用于筛选模型输入。',16,NAVY,True,PP_ALIGN.CENTER)
footer(s)

# 9 reliability
s=prs.slides.add_slide(blank); title(s,'重抽样后，AP 差值区间在零以上，F1 差值区间跨零','差值均为随机森林减逻辑回归。固定模型配对抽样 10,000 次，重抽开发集与外部集并重新拟合 1,000 次。');
add_table(s,.85,1.65,6.2,2.35,['比较对象','点估计','固定模型 95% 区间','重新拟合 95% 区间'],[['外部 F1 差','0.031','−0.002 至 0.065','−0.021 至 0.098'],['外部 AP 差','0.066','0.025 至 0.109','0.011 至 0.135'],['20% 命中数差','5','0 至 16','0 至 19']],col_widths=[1.6,1.1,1.75,1.75],font_size=12)
add_img(s,ROOT/'results_independent/figures/04_uncertainty.png',7.22,2.0,5.85)
box(s,.95,4.5,5.9,.68,'外部 AP 的提升较稳定',18,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,.95,5.35,5.9,.85,'F1 和固定名额命中数的区间都包含零，\n两项指标均不能排除持平。',17,NAVY,True,PP_ALIGN.CENTER,RGBColor(235,241,247),NAVY)
footer(s)

# 10 conclusion
s=prs.slides.add_slide(blank); title(s,'随机森林可用于安排核验顺序，低分候选仍需抽查');
box(s,.85,1.55,5.7,4.7,'',22,NAVY,True,PP_ALIGN.LEFT,LIGHT,NAVY)
box(s,1.15,1.82,4.8,.42,'结论',22,NAVY,True)
add_bullets(s,1.15,2.25,5.1,3.5,['在 20% 名额情景下，优先参考随机森林排序，并保留逻辑回归作对照。','对含卤候选保留抽查名额，避免仅凭低分排除潜在底物。','外部表来自相近研究体系，还需在新样本中验证。模型不能确定代谢机制。'],17)
box(s,7.0,1.55,5.45,4.7,'',22,TEAL,True,PP_ALIGN.LEFT,RGBColor(225,246,242),TEAL)
box(s,7.3,1.82,4.8,.42,'AI 辅助与核验',22,TEAL,True)
add_bullets(s,7.3,2.25,4.85,3.5,['ChatGPT 和 Codex 辅助编写脚本、绘图与起草论文。','在 tcx 复跑分析，13 项测试通过。从逐行预测复算 F1、AP 和命中数。','核对秩和与校正结果，纠正草稿中将 41 项检验都写成显著的错误。'],17)
box(s,1.05,6.55,11.3,.48,'github.com/booboox/biodegradation-ml',18,WHITE,True,PP_ALIGN.CENTER,NAVY,NAVY)
footer(s)

notes=(OUT/'speaker-notes.md').read_text().split('## ')[1:]
assert len(notes)==len(prs.slides)==11
for slide,note in zip(prs.slides,notes):
    slide.notes_slide.notes_text_frame.text=note.strip()
prs.core_properties.author='唐晨希'
prs.core_properties.title='基于可解释机器学习的化合物易生物降解性预测与初筛决策研究'
prs.save(OUT/'biodegradation_presentation.pptx')
print(OUT/'biodegradation_presentation.pptx')
