from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.style import WD_STYLE_TYPE

ROOT = Path(__file__).resolve().parent
OUT = ROOT / 'paper'
OUT.mkdir(exist_ok=True)
DOCX = OUT / 'manuscript.docx'


def set_run_font(run, name='Noto Sans CJK SC', size=10.5, bold=False, italic=False):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'), name)
    run._element.get_or_add_rPr().rFonts.set(qn('w:ascii'), name)
    run._element.get_or_add_rPr().rFonts.set(qn('w:hAnsi'), name)
    run._element.get_or_add_rPr().rFonts.set(qn('w:cs'), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic


def style_para(p, first=True, spacing=1.5, before=0, after=4):
    pf = p.paragraph_format
    pf.line_spacing = spacing
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if first:
        pf.first_line_indent = Cm(0.74)


def add_p(doc, text='', first=True, align=None, bold_prefix=None):
    p = doc.add_paragraph()
    if bold_prefix and text.startswith(bold_prefix):
        r = p.add_run(bold_prefix)
        set_run_font(r, bold=True)
        r2 = p.add_run(text[len(bold_prefix):])
        set_run_font(r2)
    else:
        r = p.add_run(text)
        set_run_font(r)
    style_para(p, first=first)
    if align is not None:
        p.alignment = align
    return p


def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.style = f'Heading {level}' if level in (1,2,3) else 'Normal'
    r = p.add_run(text)
    set_run_font(r, name='Noto Sans CJK SC', size={1:15,2:13,3:11.5}.get(level, 11.5), bold=True)
    p.paragraph_format.space_before = Pt(10 if level==1 else 6)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    return p


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is None:
        shd = OxmlElement('w:shd'); tcPr.append(shd)
    shd.set(qn('w:fill'), fill)


def set_cell_text(cell, text, bold=False, size=9):
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(str(text)); set_run_font(r, size=size, bold=bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_table(doc, headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = 'Table Grid'
    hdr = table.rows[0].cells
    for i,h in enumerate(headers):
        set_cell_text(hdr[i], h, bold=True)
        shade(hdr[i], 'D9EAF7')
    for row in rows:
        cells = table.add_row().cells
        for i,v in enumerate(row): set_cell_text(cells[i], v)
    if widths:
        for row in table.rows:
            for i,w in enumerate(widths): row.cells[i].width = Cm(w)
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(6)
    return table


def add_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2); p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text); set_run_font(r, size=9, italic=True)
    return p


def add_figure(doc, path, caption, width=15.5):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(str(path), width=Cm(width))
    add_caption(doc, caption)


doc = Document()
sec = doc.sections[0]
sec.top_margin = Cm(2.2); sec.bottom_margin = Cm(2.2); sec.left_margin = Cm(2.5); sec.right_margin = Cm(2.5)

# base styles
styles = doc.styles
styles['Normal'].font.name = 'Noto Sans CJK SC'; styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), 'Noto Sans CJK SC'); styles['Normal']._element.rPr.rFonts.set(qn('w:cs'), 'Noto Sans CJK SC'); styles['Normal'].font.size = Pt(10.5)
for name in ['Heading 1','Heading 2','Heading 3']:
    styles[name].font.name='Noto Sans CJK SC'; styles[name]._element.rPr.rFonts.set(qn('w:eastAsia'),'Noto Sans CJK SC'); styles[name]._element.rPr.rFonts.set(qn('w:cs'),'Noto Sans CJK SC')

# title page
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(20); p.paragraph_format.space_after = Pt(10)
r=p.add_run('基于可解释机器学习的化合物易生物降解性预测与初筛决策研究'); set_run_font(r, name='Noto Sans CJK SC', size=18, bold=True)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r=p.add_run('以 UCI QSAR biodegradation 数据为例'); set_run_font(r, name='Noto Sans CJK SC', size=14, bold=True)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(8); p.paragraph_format.space_after = Pt(18)
r=p.add_run('作者：唐晨希'); set_run_font(r, size=11)

add_heading(doc, '摘要', 1)
add_p(doc, '化合物易生物降解性是环境化学品筛选中的重要属性。标准试验通常需要较长的培养和观测时间，因此在实验前利用分子结构描述符进行初步筛选具有实际价值。本研究以 UCI QSAR biodegradation 数据为对象，使用 41 个分子描述符建立逻辑回归和随机森林模型，比较线性关系与非线性特征交互对分类和排序的影响。研究采用分层分组五折交叉验证，保证完全重复的描述符组合不跨折，并使用 20 轮不同划分、结构相似性压力测试、重复记录敏感性分析和外部验证检查结论可靠性。开发集折外结果显示，逻辑回归 F1 为 0.812，随机森林 F1 为 0.809，但随机森林的平均精度和 Brier 分数更好。清理后的外部验证集中，随机森林 F1 为 0.795，逻辑回归为 0.765，随机森林在精确率、召回率和 20% 优先筛选命中率方面均有优势。基于验证折的置换重要性显示，两种模型关注的描述符既有重叠，也存在模型差异。重新拟合重抽样得到的模型 F1 差值区间覆盖零，说明随机森林的外部优势具有应用提示意义，但证据不足以支持其稳定优于逻辑回归的强结论。研究结果支持使用分子描述符开展易生物降解性初筛，同时应将模型解释限定为预测贡献，不能延伸为生物降解机制或因果关系。')
add_p(doc, '关键词：易生物降解性；QSAR；逻辑回归；随机森林；可解释机器学习；候选化合物初筛', first=False)

add_heading(doc, '1 引言', 1)
add_p(doc, '有机化合物进入环境后的降解行为关系到环境暴露和风险管理。OECD Test No. 301 将易生物降解性定义为在规定的好氧水相筛选试验中达到相应的降解标准，试验通常持续 28 天，并设置 10 天窗口和参考物质以检查试验过程[1]。这类标准化试验能够提供重要证据，但对大量候选化合物逐一开展实验会带来时间和资源压力。若能在实验前利用分子结构信息识别更可能达到标准的化合物，就可以为后续试验安排提供初步排序。')
add_p(doc, '定量构效关系方法以分子结构或由结构计算得到的描述符为输入，建立结构特征与目标属性之间的统计或机器学习关系。Mansouri 等基于化学描述符研究了化合物的易生物降解性预测问题，UCI Machine Learning Repository 随后公开了相应数据集[2,3]。该数据集包含 1,055 条记录和 41 个数值分子描述符，标签分为 RB 和 NRB。公开数据为比较模型提供了可复现基础，也使得数据划分、类别不平衡和重复记录处理成为分析质量的关键。')
add_p(doc, '本研究的初始问题是仅凭分子结构特征能否预测化合物是否达到易生物降解标准。为了使问题与候选化合物初筛场景更接近，研究进一步考察三个方面。第一，随机森林相对于逻辑回归能否提高对 RB 化合物的识别和排序能力。第二，哪些描述符对预测贡献较大，重要性在不同验证折中是否稳定。第三，在有限验证名额下，按模型得分排序能否优于随机选择。研究同时区分内部交叉验证、外部数据验证、固定模型重抽样和重新拟合重抽样，避免将一次划分结果解释为普遍规律。')

add_heading(doc, '2 材料与方法', 1)
add_heading(doc, '2.1 数据来源与样本', 2)
add_p(doc, '开发数据来自 UCI QSAR biodegradation 数据集[3]。数据包含 1,055 条记录，前 41 列为数值分子描述符，末列为类别标签。RB 编码为 1，NRB 编码为 0。开发集共有 356 条 RB 和 699 条 NRB，RB 占比为 33.7%。该比例使多数类基线具有较高准确率，因此研究不把准确率作为主要判断依据。')
add_p(doc, '外部数据来自 Elsayad 等研究提供的公开补充表[4]。表中有 670 条记录和相同的 41 个描述符。为避免训练集和验证集之间出现同一化合物或重复描述符组合，研究比较结构连接关系、描述符向量和有效 CAS 号，并检查外部表内部重复记录。共排除 22 条与开发集重叠的记录和 1 条外部重复记录，主外部验证集保留 647 条记录，其中 RB 为 185 条。该外部表与开发数据属于相近研究体系，因而可作为外部证据，却不能替代前瞻性独立验证。')

add_heading(doc, '2.2 数据整理与预处理', 2)
add_p(doc, '首先对原始文件进行字节哈希核验，并逐列核对 41 个描述符和标签。所有描述符均为有限数值，没有缺失值，因此未进行插补。完全相同的描述符向量被定义为同一分组，分组内标签在开发集中保持一致。逻辑回归的标准化步骤放入模型管道，并在每个训练折中估计均值和标准差。随机森林直接使用原始数值输入。标签、CAS、SMILES、原始 Train/Test 划分、行号和重复的类别列均不进入模型。')
add_p(doc, '主交叉验证使用分层五折分组划分。分层按 RB 与 NRB 比例平衡，分组约束保证相同描述符组合不会同时进入训练折和验证折。为检查结构近邻带来的乐观偏差，研究进一步以 Morgan 指纹计算 Tanimoto 相似度，并将相似度达到 0.70 的结构连通分量整体分配到同一折。完全重复记录删除后的结果作为敏感性分析。')

add_heading(doc, '2.3 模型与评价指标', 2)
add_p(doc, '逻辑回归用于建立线性基线。对标准化后的描述符向量 x，RB 概率表示为 P(Y=1|x)=1/[1+exp(-(β0+Σβjxj))]。模型采用 L2 正则化，C=1，求解器为 lbfgs。随机森林由 500 棵自助抽样决策树组成，每次分裂从全部特征的平方根数量中选择候选变量，叶节点最少保留 1 条记录。研究不开展测试集超参数搜索，以便将主要差异归因于模型结构而不是调参预算。')
add_p(doc, '以 RB 为正类，主要指标包括 F1、精确率、召回率和平均精度 AP。F1 综合精确率和召回率，AP 衡量不同阈值下的排序质量。ROC-AUC作为补充指标，Brier 分数用于评价概率预测误差。研究同时报告混淆矩阵中的 TP、FP、FN 和 TN。多数类基线始终将记录判为 NRB，用来说明类别分布对准确率的影响。')

add_heading(doc, '2.4 验证方案与有限预算分析', 2)
add_p(doc, '主内部结果为共享分层分组五折的折外预测。为观察划分变化带来的影响，研究使用连续 20 个随机种子重复完整五折流程，并报告模型指标的平均值和标准差。结构相似性压力测试使用结构连通分量进行分组，结果只用于可靠性检查。外部验证中，模型在完整开发集上重拟合，再对清理后的 647 条外部记录产生预测分数。')
add_p(doc, '主阈值固定为 0.50。作为辅助分析，研究只利用开发集折外分数在 0.10 至 0.90 的网格中选择 F1 最大的阈值，并将该阈值冻结后应用于外部集。有限预算场景假设只能优先核验外部集的 20%，即 129 条记录。按照模型概率从高到低排序，统计前 129 条中的 RB 命中数、命中率和相对随机期望的提升。这个名额是分析情景设定，不代表实际实验经费。')

add_heading(doc, '2.5 可解释性与可靠性检查', 2)
add_p(doc, '逻辑回归的标准化系数用于描述各描述符与模型线性评分的关联方向和相对大小。为了避免在拟合数据上直接解释模型，研究在每个验证折中只用训练折拟合模型，再在留出折计算置换重要性。置换重要性以 AP 的下降幅度表示，重复置换后汇总五个验证折的均值、分位数和正向折数。该指标反映预测贡献，不能直接解释为分子机制。')
add_p(doc, '可靠性检查包括原始数据哈希、特征和标签逐列核对、重复记录分组、20 轮重复交叉验证、结构相似性分组、删除完全重复记录、外部重叠清理、固定模型配对重抽样和重新拟合重抽样。固定模型重抽样 10,000 次，重新拟合重抽样 1,000 次，均报告 95% 百分位区间。所有主要结果均由独立脚本重新计算混淆矩阵、AP、AUC、Brier 分数和区间估计。')

add_heading(doc, '3 结果', 1)
add_heading(doc, '3.1 数据质量与样本结构', 2)
add_p(doc, '开发集中有 1,052 个唯一描述符分组，3 条记录属于完全重复描述符组合。结构相似性分析得到 959 个开发结构连通分量。外部表的 670 条记录中有 14 条与开发集存在相同描述符向量，13 条具有有效 CAS 重叠，最终共识别 22 条跨表重叠记录。清理后的外部集包含 647 条记录和 185 条 RB，RB 比例为 28.6%。全部 43,255 个开发集特征单元均为有效数值。')

add_heading(doc, '3.2 开发集折外表现', 2)
add_table(doc, ['模型','F1','精确率','召回率','AP','ROC-AUC','Brier'], [
    ['逻辑回归','0.812','0.818','0.806','0.870','0.925','0.098'],
    ['随机森林','0.809','0.849','0.772','0.895','0.936','0.093'],
    ['多数类基线','0.000','—','0.000','0.335','0.496','0.224'],
])
add_caption(doc, '表 1  开发集分层分组五折交叉验证的折外结果。阈值为 0.50。')
add_p(doc, '逻辑回归在固定阈值下的 F1 略高于随机森林，召回率高 0.034。随机森林的精确率高 0.031，AP 高 0.025，ROC-AUC 高 0.011，Brier 分数低 0.005。多数类基线的准确率为 0.663，但 F1 为 0，说明准确率无法反映本研究关注的 RB 识别能力。20 轮重复划分中，逻辑回归 F1 平均为 0.805，随机森林为 0.796；平均 AP 分别为 0.874 和 0.891。')
add_figure(doc, ROOT/'results_independent/figures/01_repeats.png', '图 1  20 轮分层分组交叉验证的折外 F1。每个点表示一次完整划分。')

add_heading(doc, '3.3 外部验证表现', 2)
add_table(doc, ['模型','TP','FP','FN','TN','F1','精确率','召回率','AP','Brier'], [
    ['逻辑回归','135','33','50','429','0.765','0.804','0.730','0.789','0.105'],
    ['随机森林','138','24','47','438','0.795','0.852','0.746','0.855','0.091'],
])
add_caption(doc, '表 2  清理后的外部验证集结果。外部样本量为 647，RB 为 185。')
add_p(doc, '外部验证中，随机森林 F1 比逻辑回归高 0.031，平均精度高 0.066，Brier 分数低 0.014。随机森林的 TP 多 3 条，FP 少 9 条，FN 少 3 条。图 2 左侧显示，随机森林在较高召回区间的精确率曲线总体更高。右侧校准图显示，两种模型的分箱预测率存在偏离，随机森林在高分箱中的观测 RB 比例高于平均预测分数。')
add_figure(doc, ROOT/'results_independent/figures/02_external.png', '图 2  外部验证中的精确率、召回率与概率校准。')

add_heading(doc, '3.4 阈值和有限预算筛选', 2)
add_p(doc, '利用开发集折外分数选择的 F1 最优阈值为逻辑回归 0.44 和随机森林 0.44。将该阈值冻结后应用于外部集，逻辑回归召回率由 0.730 提高到 0.762，随机森林召回率由 0.746 提高到 0.773，但精确率分别下降到 0.779 和 0.822。这一结果体现了阈值选择中的精确率和召回率权衡，因此本文主结果仍采用未调节的 0.50。')
add_table(doc, ['模型','优先比例','名额','RB 命中','命中率','RB 召回率','随机期望命中','提升倍数'], [
    ['逻辑回归','20%','129','109','0.845','0.589','36.9','2.96'],
    ['随机森林','20%','129','114','0.884','0.616','36.9','3.09'],
])
add_caption(doc, '表 3  外部验证集中按模型分数排序的 20% 优先筛选结果。')
add_p(doc, '在 20% 名额情景下，随机森林比逻辑回归多找回 5 条 RB，且两者均明显高于随机抽取的期望命中数。图 3 显示，前段排序曲线的累计命中增长快于随机基线，说明模型得分可以用于候选物优先级排序。该结论依赖外部样本的标签分布和结构范围，不能直接外推到其他化学空间。')
add_figure(doc, ROOT/'results_independent/figures/03_budget.png', '图 3  外部集按预测分数排序后的累计 RB 命中数。灰色带为随机抽取的 95% 范围。')

add_heading(doc, '3.5 描述符重要性', 2)
add_p(doc, '留出折置换重要性显示，逻辑回归前五个描述符为 nCb-、HyWi_B(m)、Psi_i_A、C% 和 LOC。随机森林前五个描述符为 SpMax_L、SpMax_B(m)、nN、SM6_B(m) 和 F02[C-N]。逻辑回归的重要性集中在少数描述符上，随机森林的重要性更分散。nCb-、HyWi_B(m)、Psi_i_A、SM6_B(m) 等变量在两个模型中均进入前列，说明模型之间存在部分共享信息。')
add_figure(doc, ROOT/'results_independent/figures/05_feature_importance.png', '图 4  仅在留出验证折计算的置换重要性。误差线为五个验证折重要性均值的 2.5% 和 97.5% 分位数。')

add_heading(doc, '3.6 可靠性与不确定性', 2)
add_table(doc, ['比较对象','点估计','固定模型 95% 区间','重新拟合 95% 区间'], [
    ['RF-LR 的外部 F1 差','0.031','−0.002 至 0.065','−0.021 至 0.098'],
    ['RF-LR 的外部 AP 差','0.066','0.025 至 0.109','0.011 至 0.135'],
    ['RF-LR 的 20% 命中数差','5','0 至 16','0 至 19'],
])
add_caption(doc, '表 4  随机森林减逻辑回归的外部差异及重抽样区间。')
add_p(doc, '固定模型重抽样显示，随机森林的 F1、AP 和 20% 命中率点估计均高于逻辑回归，其中 AP 差的区间不包含零。重新拟合重抽样同时考虑训练样本变化，F1 差区间为 −0.021 至 0.098，AP 差区间为 0.011 至 0.135。因而随机森林的排序优势相对更稳定，而固定阈值 F1 的优势对训练样本变化较敏感。')
add_figure(doc, ROOT/'results_independent/figures/04_uncertainty.png', '图 5  外部指标差异的三种重抽样区间。差异定义为随机森林减逻辑回归。')

add_heading(doc, '4 讨论', 1)
add_p(doc, '本研究首先回答了结构描述符能否支持易生物降解性初筛这一问题。多数类基线虽然准确率较高，但无法识别任何 RB。逻辑回归和随机森林都明显超过该基线，说明 41 个描述符包含可用于区分 RB 与 NRB 的信息。开发集折外 AP 和外部 AP 均高于随机基线，且外部 20% 优先筛选命中数大幅超过随机期望，表明模型分数具备排序价值。')
add_p(doc, '第二个问题是随机森林是否普遍优于逻辑回归。结果不能给出简单的单向结论。逻辑回归在开发集固定阈值 F1 和 20 轮平均 F1 中略占优势，随机森林在排序指标、概率误差和清理外部集 F1 中占优。该差异可能来自训练样本规模有限、特征之间存在非线性关系、外部样本的结构分布变化和阈值固定方式。重新拟合区间覆盖零，说明模型选择不应只依赖外部集的一次点估计。更稳妥的判断是，随机森林更适合作为排序模型，逻辑回归仍然是具有透明系数和稳定性的基线模型。')
add_p(doc, '第三个问题是哪些描述符对预测贡献较大。置换重要性给出了在留出折中的预测贡献，但特征之间可能相关，重要性会因模型结构和变量替代而变化。逻辑回归系数的正负方向描述的是模型评分关系，不能理解为某个结构属性导致了生物降解。随机森林的重要性尤其不能替代化学机制验证。若要讨论具体机制，还需要结合结构解释、实验测定和更有针对性的因果或机理研究。')
add_p(doc, '本研究有四点局限。第一，标签是标准筛选试验的二分类结果，无法给出降解速率、代谢产物或环境持久性。第二，外部验证表虽然没有纳入训练拟合，但来自相近研究体系，独立性低于真正的前瞻队列。第三，数据中已有描述符经过前期筛选，结果不能直接代表所有可能的分子表示。第四，20% 优先筛选名额是情景假设，真实实验决策还应考虑化合物成本、毒性、可获得性和安全限制。')
add_p(doc, '后续工作可以引入具有统一标签定义的第二个外部数据源，或者在获得可靠 SMILES 后比较描述符与分子指纹表示。任何扩展都应先完成标签 harmonization、结构重叠检查和预先定义的外部评估，避免通过不断增加模型和数据筛选提高表面分数。')

add_heading(doc, '5 结论', 1)
add_p(doc, '本研究建立了一个从研究问题、数据整理、模型比较、外部验证到初筛决策的可复现分析流程。41 个分子结构描述符能够支持化合物易生物降解性的初步预测。随机森林在外部集的排序能力、概率误差、精确率和 20% 优先筛选命中率方面表现更好，逻辑回归在内部固定阈值 F1 和划分稳定性方面具有相近表现。随机森林可以作为候选物排序的优先模型，逻辑回归可以作为透明的基线和结果核对模型。现有证据支持预测和筛选用途，尚不足以支持模型差异的普遍优越性，也不能据此推断生物降解机制或因果关系。')

add_heading(doc, '参考文献', 1)
refs = [
'[1] OECD. Test No. 301: Ready Biodegradability. OECD Guidelines for the Testing of Chemicals, Section 3. Paris: OECD Publishing, 1992. DOI: 10.1787/9789264070349-en.',
'[2] Mansouri K, Ringsted T, Ballabio D, Todeschini R, Consonni V. Quantitative Structure-Activity Relationship Models for Ready Biodegradability of Chemicals. Journal of Chemical Information and Modeling, 2013, 53(4): 867-878. DOI: 10.1021/ci4000213.',
'[3] Mansouri K, Ringsted T, Ballabio D, Todeschini R, Consonni V. QSAR biodegradation. UCI Machine Learning Repository, 2013. DOI: 10.24432/C5H60M.',
'[4] Elsayad AM, Nassef AM, Al-Dhaifallah M, Elsayad KA. Classification of Biodegradable Substances Using Balanced Random Trees and Boosted C5.0 Decision Trees. International Journal of Environmental Research and Public Health, 2020, 17(24): 9322. DOI: 10.3390/ijerph17249322.',
'[5] Breiman L. Random forests. Machine Learning, 2001, 45: 5-32. DOI: 10.1023/A:1010933404324.',
'[6] Hosmer DW, Lemeshow S, Sturdivant RX. Applied Logistic Regression. 3rd ed. Hoboken: Wiley, 2013.',
'[7] Pedregosa F, Varoquaux G, Gramfort A, et al. Scikit-learn: Machine Learning in Python. Journal of Machine Learning Research, 2011, 12: 2825-2830.'
]
for ref in refs:
    p=doc.add_paragraph(); p.paragraph_format.left_indent=Cm(0.74); p.paragraph_format.first_line_indent=Cm(-0.74); p.paragraph_format.space_after=Pt(3)
    r=p.add_run(ref); set_run_font(r, size=9.5)

add_heading(doc, '附录 A  AI 使用与核验说明', 1)
add_p(doc, '本研究使用 OpenAI ChatGPT 辅助完成研究问题拆解、分析方案讨论、Python 代码编写与修改、异常排查、图表说明和论文文字润色。AI 建议只作为工作草稿，所有进入论文的代码、数字、方法描述和参考文献均由作者检查。')
add_p(doc, '关键核验包括以下内容。第一，在 tcx 服务器的 Python 3.11 环境中独立运行数据获取、单元测试、分析、探索性分析、结果审计和绘图流程。第二，使用原始文件 SHA-256 哈希和逐列核对确认输入没有被替换。第三，使用独立验证脚本从逐行预测重新计算混淆矩阵、F1、AP、AUC、Brier 分数、预算命中数和重抽样区间。第四，人工检查所有图表的标题、坐标轴、图例和排版。第五，对模型优势使用重新拟合重抽样区间复核，保留了 F1 差值区间覆盖零这一限制。')
add_p(doc, '主要复现命令如下。代码仓库中提供原始数据、数据说明、源代码、测试、结果表和图表。运行环境为 Python 3.11，依赖版本记录在 requirements.txt 中。', first=True)
for cmd in ['cd biodegradation-ml', 'python3 -m pytest -q tests', 'bash tools/run_analysis.sh --server-fit', 'python3 verify.py --results results']:
    p=doc.add_paragraph(style=None); p.paragraph_format.left_indent=Cm(0.74); p.paragraph_format.space_after=Pt(1)
    r=p.add_run(cmd); set_run_font(r, name='Courier New', size=9)

# footer
for section in doc.sections:
    footer = section.footer
    p = footer.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run('化合物易生物降解性预测与初筛决策研究'); set_run_font(r, size=8)

doc.save(DOCX)
print(DOCX)
