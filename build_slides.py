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

def footer(slide, n):
    box(slide,0.68,7.12,10.5,0.2,'化合物易生物降解性预测与初筛决策研究',9,GREY)
    box(slide,12.1,7.12,0.55,0.2,str(n),9,GREY,False,PP_ALIGN.RIGHT)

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
footer(s,1)

# 2 question
s=prs.slides.add_slide(blank); title(s,'研究问题从“能否分类”扩展到“能否可靠初筛”','原始开题问题保留，同时增加解释性和决策价值');
box(s,.8,1.75,3.75,3.6,'',20,NAVY,True,PP_ALIGN.LEFT,LIGHT,NAVY)
box(s,1.05,1.92,3.2,.38,'1 预测能力',20,NAVY,True)
add_bullets(s,1.05,2.35,3.3,2.5,['随机森林相对于逻辑回归，是否提高 RB 识别能力','结果能否在外部验证表中保持'],16)
box(s,4.8,1.75,3.75,3.6,'',20,NAVY,True,PP_ALIGN.LEFT,LIGHT,NAVY)
box(s,5.05,1.92,3.2,.38,'2 解释性',20,NAVY,True)
add_bullets(s,5.05,2.35,3.3,2.5,['哪些描述符对预测贡献较大','重要性在不同验证折中是否稳定'],16)
box(s,8.8,1.75,3.75,3.6,'',20,NAVY,True,PP_ALIGN.LEFT,LIGHT,NAVY)
box(s,9.05,1.92,3.2,.38,'3 初筛决策',20,NAVY,True)
add_bullets(s,9.05,2.35,3.3,2.5,['调整阈值如何影响漏判与误报','有限验证名额下排序是否优于随机选择'],16)
box(s,1.1,5.85,11.2,.55,'结论范围 预测关联与候选物排序支持，不延伸到降解机制或因果作用',18,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
footer(s,2)

# 3 data
s=prs.slides.add_slide(blank); title(s,'数据规模适合课程分析，数据隔离决定结论可信度');
add_table(s,.9,1.65,6.3,2.15,['数据部分','记录','RB','描述符','用途'],[['开发集','1,055','356','41','模型拟合与交叉验证'],['外部表','670','191','41','重叠审计与外部评估'],['清理外部集','647','185','41','主外部验证']],col_widths=[1.4,1.1,1.0,1.2,1.9],font_size=13)
box(s,7.65,1.65,4.65,2.15,'类别比例',18,NAVY,True,PP_ALIGN.LEFT,LIGHT,NAVY)
box(s,8.0,2.25,3.9,.6,'RB  33.7%',24,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,8.0,3.05,3.9,.6,'NRB 66.3%',24,BROWN,True,PP_ALIGN.CENTER,RGBColor(247,237,232),BROWN)
box(s,.9,4.25,11.4,.45,'数据保护措施',18,NAVY,True)
add_bullets(s,1.1,4.8,11,1.65,['相同描述符组合不跨验证折','外部集剔除与开发集重叠的 22 条记录和外部重复的 1 条记录','所有 41 个描述符均为有限数值，没有缺失值','标签、CAS、SMILES 和原始数据划分不进入模型'],16)
footer(s,3)

# 4 design
s=prs.slides.add_slide(blank); title(s,'分析流程将模型比较、解释和可靠性检查串成一条证据链');
steps=[('数据核验','哈希、标签、\n重复与重叠'),('模型训练','逻辑回归\n随机森林'),('内部验证','分层分组\n五折交叉验证'),('外部验证','647 条清理\n外部记录'),('初筛解释','阈值、排序\n置换重要性')]
for i,(lab,sub) in enumerate(steps):
    x=0.75+i*2.48
    sh=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x),Inches(2.4),Inches(1.9),Inches(1.45)); sh.fill.solid(); sh.fill.fore_color.rgb=LIGHT; sh.line.color.rgb=[NAVY,BLUE,TEAL,BLUE,NAVY][i]; sh.line.width=Pt(2)
    tf=sh.text_frame; tf.clear(); tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    p=tf.paragraphs[0]; p.alignment=PP_ALIGN.CENTER; r=p.add_run(); r.text=lab; set_font(r,17,True,NAVY)
    p=tf.add_paragraph(); p.alignment=PP_ALIGN.CENTER; r=p.add_run(); r.text=sub; set_font(r,13,False,GREY)
    if i<4:
        ar=s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,Inches(x+1.95),Inches(2.91),Inches(.42),Inches(.35)); ar.fill.solid(); ar.fill.fore_color.rgb=NAVY; ar.line.color.rgb=NAVY
box(s,1.25,4.55,10.75,.75,'主要评价  F1、精确率、召回率、AP、ROC-AUC、Brier 分数与混淆矩阵',19,WHITE,True,PP_ALIGN.CENTER,NAVY,NAVY)
box(s,1.25,5.6,10.75,.75,'可靠性  20 轮重复划分、结构相似性压力测试、重抽样区间与独立结果审计',18,NAVY,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
footer(s,4)

# 5 internal
s=prs.slides.add_slide(blank); title(s,'内部验证显示两个模型各有侧重','逻辑回归固定阈值 F1 略高，随机森林排序指标更好');
add_table(s,.75,1.65,6.2,2.0,['模型','F1','精确率','召回率','AP','ROC-AUC','Brier'],[['逻辑回归','0.812','0.818','0.806','0.870','0.925','0.098'],['随机森林','0.809','0.849','0.772','0.895','0.936','0.093'],['多数类基线','0.000','—','0.000','0.335','0.496','0.224']],col_widths=[1.3,0.8,1,1,0.8,1.0,0.8],font_size=12)
add_img(s,ROOT/'results_independent/figures/01_repeats.png',7.25,1.6,5.35,3.9)
box(s,.85,4.15,6.1,.85,'逻辑回归',18,NAVY,True,PP_ALIGN.CENTER,RGBColor(229,237,248),BLUE)
box(s,.85,5.15,6.1,.85,'随机森林  AP 更高，排序能力更强',18,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,.85,6.2,11.2,.45,'20 轮重复划分的平均 F1  逻辑回归 0.805  |  随机森林 0.796',15,GREY,False,PP_ALIGN.CENTER)
footer(s,5)

# 6 external
s=prs.slides.add_slide(blank); title(s,'外部验证中，随机森林的综合表现更好','清理后的外部集包含 647 条记录，其中 185 条 RB');
add_table(s,.7,1.55,5.8,2.15,['模型','TP','FP','FN','TN','F1','精确率','召回率','AP'],[['逻辑回归','135','33','50','429','0.765','0.804','0.730','0.789'],['随机森林','138','24','47','438','0.795','0.852','0.746','0.855']],col_widths=[1.15,.5,.5,.5,.5,.55,.75,.7,.55],font_size=11)
add_img(s,ROOT/'results_independent/figures/02_external.png',7.0,1.55,5.55,4.05)
box(s,.95,4.25,5.55,.72,'F1  +0.031',20,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,.95,5.12,5.55,.72,'AP  +0.066  |  Brier −0.014',18,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,.95,6.0,5.55,.58,'证据支持优势方向，尚不足以宣称稳定优于',14,GREY,False,PP_ALIGN.CENTER)
footer(s,6)

# 7 threshold budget
s=prs.slides.add_slide(blank); title(s,'模型得分可以支持有限预算下的优先排序','20% 名额对应外部集的 129 条候选物');
add_table(s,.8,1.55,5.25,2.0,['模型','RB 命中','命中率','RB 召回率','随机期望','提升倍数'],[['逻辑回归','109','0.845','0.589','36.9','2.96'],['随机森林','114','0.884','0.616','36.9','3.09']],col_widths=[1.35,.85,.95,1.15,1.0,.95],font_size=12)
add_img(s,ROOT/'results_independent/figures/03_budget.png',6.45,1.5,6.1,4.35)
box(s,.9,4.15,5.0,.9,'随机森林多找回 5 条 RB',20,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,.9,5.25,5.0,.9,'排序命中率接近随机的 3 倍',18,NAVY,True,PP_ALIGN.CENTER,RGBColor(235,241,247),NAVY)
box(s,.9,6.35,11.0,.35,'20% 是分析情景设定，不代表实际实验预算',13,GREY,False,PP_ALIGN.CENTER)
footer(s,7)

# 8 explain
s=prs.slides.add_slide(blank); title(s,'关键描述符对两个模型的贡献并不完全相同','置换重要性只解释预测贡献，不解释生物降解机制');
add_img(s,ROOT/'results_independent/figures/05_feature_importance.png',0.75,1.5,7.2,4.9)
box(s,8.25,1.65,4.2,.7,'逻辑回归前列',18,NAVY,True,PP_ALIGN.CENTER,RGBColor(229,237,248),BLUE)
box(s,8.25,2.45,4.2,.8,'nCb-  ·  HyWi_B(m)\nPsi_i_A  ·  C%  ·  LOC',17,NAVY,True,PP_ALIGN.CENTER,LIGHT,NAVY)
box(s,8.25,3.65,4.2,.7,'随机森林前列',18,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,8.25,4.45,4.2,.8,'SpMax_L  ·  SpMax_B(m)\nnN  ·  SM6_B(m)  ·  F02[C-N]',17,TEAL,True,PP_ALIGN.CENTER,LIGHT,TEAL)
box(s,8.25,5.75,4.2,.7,'相同信息与模型特异信息并存',17,GREY,True,PP_ALIGN.CENTER,RGBColor(247,247,247),MID)
footer(s,8)

# 9 reliability
s=prs.slides.add_slide(blank); title(s,'可靠性检查改变了结论的表达强度','点估计显示随机森林更好，重新拟合区间提醒我们保持谨慎');
add_table(s,.85,1.65,6.2,2.35,['比较对象','点估计','固定模型 95% 区间','重新拟合 95% 区间'],[['外部 F1 差','0.031','−0.002 至 0.065','−0.021 至 0.098'],['外部 AP 差','0.066','0.025 至 0.109','0.011 至 0.135'],['20% 命中数差','5','0 至 16','0 至 19']],col_widths=[1.6,1.1,1.75,1.75],font_size=12)
add_img(s,ROOT/'results_independent/figures/04_uncertainty.png',7.45,1.45,5.0,4.25)
box(s,.95,4.5,5.9,.68,'排序优势相对稳定',18,TEAL,True,PP_ALIGN.CENTER,RGBColor(225,246,242),TEAL)
box(s,.95,5.35,5.9,.85,'F1 差异依赖训练样本变化\n不能作强优越性结论',17,NAVY,True,PP_ALIGN.CENTER,RGBColor(235,241,247),NAVY)
footer(s,9)

# 10 conclusion
s=prs.slides.add_slide(blank); title(s,'结论与下一步');
box(s,.85,1.55,5.7,4.7,'',22,NAVY,True,PP_ALIGN.LEFT,LIGHT,NAVY)
box(s,1.15,1.82,4.8,.42,'结论',22,NAVY,True)
add_bullets(s,1.15,2.25,5.1,3.5,['41 个分子描述符能够支持易生物降解性初筛','随机森林在外部排序、概率误差和有限名额命中率方面更好','逻辑回归是透明、稳定的基线模型','结论限定为预测与筛选关联，不涉及机制或因果'],17)
box(s,7.0,1.55,5.45,4.7,'',22,TEAL,True,PP_ALIGN.LEFT,RGBColor(225,246,242),TEAL)
box(s,7.3,1.82,4.8,.42,'下一步',22,TEAL,True)
add_bullets(s,7.3,2.25,4.85,3.5,['完成论文 Word 与 PDF 定稿','补充真实独立外部数据并统一标签定义','保留数据核验、代码审计和 AI 使用说明','将代码、数据说明、论文和汇报材料同步 GitHub'],17)
box(s,1.05,6.55,11.3,.48,'谢谢  |  欢迎提问',18,WHITE,True,PP_ALIGN.CENTER,NAVY,NAVY)
footer(s,10)

prs.save(OUT/'biodegradation_presentation.pptx')
print(OUT/'biodegradation_presentation.pptx')
