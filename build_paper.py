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
    for row in table.rows:
        for c in row.cells:
            c.paragraphs[0].paragraph_format.keep_with_next = True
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
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(path), width=Cm(width))
    add_caption(doc, caption)


doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21); sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.2); sec.bottom_margin = Cm(2.2); sec.left_margin = Cm(2.5); sec.right_margin = Cm(2.5)

# base styles
styles = doc.styles
styles['Normal'].font.name = 'Noto Sans CJK SC'; styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), 'Noto Sans CJK SC'); styles['Normal']._element.rPr.rFonts.set(qn('w:cs'), 'Noto Sans CJK SC'); styles['Normal'].font.size = Pt(10.5)
for name in ['Heading 1','Heading 2','Heading 3']:
    styles[name].font.name='Noto Sans CJK SC'; styles[name]._element.rPr.rFonts.set(qn('w:eastAsia'),'Noto Sans CJK SC'); styles[name]._element.rPr.rFonts.set(qn('w:cs'),'Noto Sans CJK SC')

# title page
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(20); p.paragraph_format.space_after = Pt(10)
r=p.add_run('基于可解释机器学习的化合物易生物降解性\n预测与初筛决策研究'); set_run_font(r, name='Noto Sans CJK SC', size=18, bold=True)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r=p.add_run('以 UCI QSAR biodegradation 数据为例'); set_run_font(r, name='Noto Sans CJK SC', size=14, bold=True)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(8); p.paragraph_format.space_after = Pt(18)
r=p.add_run('作者：唐晨希'); set_run_font(r, size=11)

add_heading(doc, '摘要', 1)
add_p(doc, '实验核验名额有限时，能否根据分子结构优先找出易生物降解化合物？本研究利用 UCI 数据的 1,055 条记录和 41 个描述符，在分层分组五折交叉验证中比较逻辑回归与随机森林，另以剔除重叠及重复项后的 647 条记录验证。两模型折外 F1 分别为 0.812 和 0.809，外部 F1 分别为 0.765 和 0.795。重抽样并重新拟合 1,000 次后，随机森林减逻辑回归的 F1 差值 95% 区间为 −0.021 至 0.098，平均精度差值区间为 0.011 至 0.135。若仅核验得分最高的 129 条，逻辑回归命中 109 条，随机森林命中 114 条，随机抽取期望命中 36.9 条。留出折置换分析表明，两个模型最依赖的描述符不同。结果支持以随机森林为候选物排序提供参考，但不足以认定其在固定阈值下稳定优于逻辑回归。两模型对含卤化合物的漏判较多，低分候选仍需抽查。')
add_p(doc, '关键词：易生物降解性；QSAR；逻辑回归；随机森林；可解释机器学习；候选化合物初筛', first=False)

add_heading(doc, '1 引言', 1)
add_p(doc, '有机化合物进入环境后的降解行为关系到环境暴露和风险管理。OECD Test No. 301 将易生物降解性定义为在规定的好氧水相筛选试验中达到相应的降解标准，试验通常持续 28 天，具体达标判据随试验方法而异[1]。这类标准化试验能够提供重要证据，但对大量候选化合物逐一开展实验会带来时间和资源压力。若能在实验前利用分子结构信息识别更可能达到标准的化合物，就可以为后续试验安排提供初步排序。')
add_p(doc, '定量构效关系方法以分子结构或由结构计算得到的描述符为输入，建立结构特征与目标属性之间的统计或机器学习关系。Mansouri 等基于化学描述符研究了化合物的易生物降解性预测问题，UCI Machine Learning Repository 随后公开了相应数据集[2,3]。该数据集包含 1,055 条记录和 41 个数值分子描述符，标签分为 RB 和 NRB。公开数据为比较模型提供了可复现基础，也使得数据划分、类别不平衡和重复记录处理成为分析质量的关键。')
add_p(doc, '在微生物代谢通路研究中，候选底物的选择会影响后续核验工作量。易生物降解标签提供了化合物层面的筛查依据，但不指明参与反应的菌种、酶或通路。本研究的初始问题是仅凭分子结构特征能否预测化合物是否达到易生物降解标准。为了使问题与候选化合物初筛场景更接近，研究进一步考察三个方面。第一，随机森林相对于逻辑回归能否提高对 RB 化合物的识别和排序能力。第二，哪些描述符对预测贡献较大，重要性在不同验证折中是否稳定。第三，在有限验证名额下，按模型得分排序能否优于随机选择。研究同时区分内部交叉验证、外部数据验证、固定模型重抽样和重新拟合重抽样，避免将一次划分结果解释为普遍规律。')

add_heading(doc, '2 材料与方法', 1)
add_heading(doc, '2.1 数据来源与样本', 2)
add_p(doc, '开发数据来自 UCI QSAR biodegradation 数据集[3]。数据包含 1,055 条记录，前 41 列为数值分子描述符，末列为类别标签。RB 编码为 1，NRB 编码为 0。开发集共有 356 条 RB 和 699 条 NRB，RB 占比为 33.7%。该比例使多数类基线具有较高准确率，因此研究不把准确率作为主要判断依据。')
add_p(doc, '41 个输入变量具有不同量尺。碳原子百分比（C%）为连续量，氮原子数（nN）为离散计数，B01[C-Br] 表示是否存在相邻碳溴原子对，取值为 0 或 1。响应变量为二分类名义变量，编码仅标识类别。本文以 RB 为正类，以外部 F1 差（随机森林减逻辑回归）为主要比较量，零假设为总体差值等于零，双侧备择为差值不等于零。另考察按得分排序后能否提高优先名单中的 RB 比例。')
add_p(doc, '外部数据来自 Elsayad 等研究提供的公开补充表[4]。按补充表逐行统计，670 条记录中有 191 条 RB 和 479 条 NRB，与论文第 3.1 节文字所列的两类计数相反。本文据表中标签计数，并用开发表与 UCI 数据逐行比对确认编码方向。为避免训练集和验证集之间出现同一化合物或重复描述符组合，研究比较结构连接关系、描述符向量和有效 CAS 号，并检查外部表内部重复记录。共排除 22 条与开发集重叠的记录和 1 条外部重复记录，主外部验证集保留 647 条记录，其中 RB 为 185 条。该外部表与开发数据属于相近研究体系，因而可作为外部证据，却不能替代前瞻性独立验证。')

add_heading(doc, '2.2 数据整理与预处理', 2)
add_p(doc, '首先对原始文件进行字节哈希核验，并逐列核对 41 个描述符和标签。所有描述符均为有限数值，没有缺失值，因此未进行插补。完全相同的描述符向量被定义为同一分组，分组内标签在开发集中保持一致。逻辑回归的标准化步骤放入模型管道，并在每个训练折中估计均值和标准差。随机森林直接使用原始数值输入。标签、CAS、SMILES、原始 Train/Test 划分、行号和重复的类别列均不进入模型。')
add_p(doc, '主交叉验证使用分层五折分组划分。分层按 RB 与 NRB 比例平衡，分组约束保证相同描述符组合不会同时进入训练折和验证折。为检查结构近邻带来的乐观偏差，研究进一步以 Morgan 指纹计算 Tanimoto 相似度，并将相似度达到 0.70 的结构连通分量整体分配到同一折。完全重复记录删除后的结果作为敏感性分析。')

add_heading(doc, '2.3 模型与评价指标', 2)
add_p(doc, '采用 scikit-learn 实现分类器[7]。逻辑回归以线性对数优势为基线，L2 惩罚限制相关变量的系数波动[6]。对标准化后的描述符向量 x，RB 概率表示为 P(Y=1|x)=1/[1+exp(-(β0+Σβjxj))]。模型采用 L2 正则化，C=1，求解器为 lbfgs。随机森林通过平均多树概率捕捉非线性及交互，降低单树方差[5]。模型由 500 棵自助抽样决策树组成，每次分裂从全部特征的平方根数量中选择候选变量，叶节点最少保留 1 条记录。两模型均不加类别权重，固定随机种子 20261218，不在外部集上调参。')
add_p(doc, '以 RB 为正类，主要指标包括 F1、精确率、召回率和平均精度 AP。F1 = 2TP/(2TP+FP+FN)。AP 以召回率增量加权汇总各阈值的精确率。另报 ROC-AUC 和概率与实际标签的均方误差（Brier 分数，越低越好）。研究同时报告混淆矩阵中的 TP、FP、FN 和 TN。多数类基线用训练部分的 RB 比例为每条记录打分，在 0.50 阈值下全判为 NRB，用来说明类别分布对准确率的影响。')
add_p(doc, '为比较不同的分类假设，补充分析沿用主分析的五折划分，各模型只在训练折估计标准化参数。高斯朴素贝叶斯假定给定类别后各特征相互独立且服从高斯分布，计数和二元特征使这一近似受到限制。线性判别分析（LDA）假定类内多元正态且协方差矩阵相同，采用奇异值分解求解。支持向量机（RBF-SVM）用径向基核构造非线性边界，C=1，γ 采用 scale，启用训练数据内部的概率估计[9]。这三项探索性比较在主分析后补充，未据此修订主模型或阈值。')

add_heading(doc, '2.4 验证方案与有限预算分析', 2)
add_p(doc, '主内部结果为共享分层分组五折的折外预测。为观察划分变化带来的影响，研究使用连续 20 个随机种子重复完整五折流程，并报告模型指标的平均值和标准差。结构相似性压力测试使用结构连通分量进行分组，结果只用于可靠性检查。外部验证中，模型在完整开发集上重拟合，再对清理后的 647 条外部记录产生预测分数。')
add_p(doc, '主阈值固定为 0.50。作为辅助分析，研究只利用开发集折外分数在 0.10 至 0.90、步长 0.01 的网格中选择 F1 最大的阈值（并列时取较高者），并将该阈值冻结后应用于外部集。有限预算场景假设只能优先核验外部集的 20%，即 129 条记录。按照模型得分从高到低排序，并列时使用与标签无关的随机键，统计前 129 条中的 RB 命中数、命中率和相对随机期望的提升。按不放回随机抽取的超几何分布计算参照范围。名额为情景假设。')

add_heading(doc, '2.5 可解释性与可靠性检查', 2)
add_p(doc, '逻辑回归的标准化系数用于描述各描述符与模型线性评分的关联方向和相对大小。为了避免在拟合数据上直接解释模型，研究在每个验证折中只用训练折拟合模型，再在留出折计算置换重要性。置换重要性以 AP 的下降幅度表示，各变量重复置换 10 次后汇总五个验证折的均值、分位数和正向折数。该指标反映预测贡献，不能直接解释为分子机制。')
add_p(doc, '可靠性检查包括原始数据哈希、特征和标签逐列核对、重复记录分组、20 轮重复交叉验证、结构相似性分组、删除完全重复记录、外部重叠清理、固定模型配对重抽样和重新拟合重抽样。固定模型时按外部记录或结构簇分别配对重抽 10,000 次。重拟合时独立重抽开发集描述符组和外部记录，每次在相同样本上比较两模型，共 1,000 次。Bootstrap 区间取第 2.5 和 97.5 百分位，差值区间覆盖零时不判定优劣。另在开发集上比较仅分裂一次的树桩、不限深度的单树与随机森林，按折分别计算训练和验证 F1，再取五折算术平均，检查欠拟合与过拟合。')
add_p(doc, '探索性分析保留每个描述符组合的第一条记录。针对每个变量，以两组分布相同为零假设，进行双侧 Mann–Whitney U 检验，校正并列秩并采用连续性校正。秩二列相关系数取 2U/(n₁n₀)−1，U 以 RB 为第一组，负值表示 RB 组取值倾向较小。把 41 项检验视为一组，采用 Benjamini–Hochberg（BH）法校正，以校正后 p 值（记为 q）小于 0.05 为判据[8]。考虑特征间相关性，再用适用于一般依赖结构的 Benjamini–Yekutieli（BY）法复核[10]。结果仅描述单变量关联，不用于筛选模型输入。')

add_heading(doc, '3 结果', 1)
add_heading(doc, '3.1 数据质量与样本结构', 2)
add_p(doc, '开发集中有 1,052 个唯一描述符分组，其中有 3 对重复记录，去重后减少 3 条。结构相似性分析得到 959 个开发结构连通分量。外部表的 670 条记录中有 14 条与开发集存在相同描述符向量，13 条具有有效 CAS 重叠，最终共识别 22 条跨表重叠记录。清理后的外部集包含 647 条记录和 185 条 RB，RB 比例为 28.6%。全部 43,255 个开发集特征单元均为有效数值。')

add_heading(doc, '3.2 开发集折外表现', 2)
add_table(doc, ['模型','F1','精确率','召回率','AP','ROC-AUC','Brier'], [
    ['逻辑回归','0.812','0.818','0.806','0.870','0.925','0.098'],
    ['随机森林','0.809','0.849','0.772','0.895','0.936','0.093'],
    ['多数类基线','0.000','—','0.000','0.335','0.496','0.224'],
])
add_caption(doc, '表 1  开发集分层分组五折交叉验证的折外结果。阈值为 0.50。')
add_p(doc, '逻辑回归在固定阈值下的 F1 略高于随机森林，召回率高 0.034。随机森林的精确率高 0.031，AP 高 0.025，ROC-AUC 高 0.011，Brier 分数低 0.005。多数类基线的准确率为 0.663，但 F1 为 0，说明准确率无法反映本研究关注的 RB 识别能力。20 轮重复划分中，逻辑回归和随机森林的 F1 均值与标准差分别为 0.805 ± 0.007 和 0.796 ± 0.009，AP 分别为 0.874 ± 0.005 和 0.891 ± 0.004。')
add_figure(doc, ROOT/'results_independent/figures/01_repeats.png', '图 1  20 轮分层分组交叉验证的折外 F1。每个点表示一次完整划分。')

add_heading(doc, '3.3 五种分类器的补充比较', 2)
add_table(doc, ['模型','折外 F1','折外 AP','外部 F1','外部 AP'], [
    ['逻辑回归','0.812','0.870','0.765','0.789'],
    ['随机森林','0.809','0.895','0.795','0.855'],
    ['高斯朴素贝叶斯','0.668','0.660','0.689','0.710'],
    ['LDA','0.789','0.852','0.708','0.747'],
    ['RBF-SVM','0.816','0.889','0.768','0.800'],
])
add_caption(doc, '表 2  五种分类器的补充比较。所有模型使用同一组分层分组五折和清理后的外部验证集。')
add_p(doc, '五种模型中，RBF-SVM 的折外 F1 最高（0.816），外部 F1 为 0.768，低于随机森林的 0.795。高斯朴素贝叶斯在外部集找回 164 条 RB，同时误报 127 条，召回率为 0.886，精确率仅为 0.564。若核验成本较高，多找回的 26 条 RB 需付出比随机森林多核验 103 条假阳性的代价。仅凭这些结果无法区分分布假设、特征依赖和概率阈值各自的影响。')

add_p(doc, '按五折算术平均，树桩的训练与验证 F1 分别为 0.667 和 0.637，两者均低，符合欠拟合特征。不限深度单树训练 F1 为 1.000，验证 F1 仅 0.717，差距为 0.283。随机森林训练 F1 同为 1.000，验证 F1 升至 0.809，差距缩至 0.191。集成降低了本例的泛化落差，但仍需用未参与拟合的数据判断性能。')

add_heading(doc, '3.4 外部验证表现', 2)
add_table(doc, ['模型','TP','FP','FN','TN','F1','精确率','召回率','AP','Brier'], [
    ['逻辑回归','135','33','50','429','0.765','0.804','0.730','0.789','0.105'],
    ['随机森林','138','24','47','438','0.795','0.852','0.746','0.855','0.091'],
])
add_caption(doc, '表 3  清理后的外部验证集结果。外部样本量为 647，RB 为 185。')
add_p(doc, '外部验证中，随机森林 F1 比逻辑回归高 0.031，平均精度高 0.066，Brier 分数低 0.014。随机森林的 TP 多 3 条，FP 少 9 条，FN 少 3 条。两模型共同漏掉 40 条 RB。含卤子集中，两模型各自仅识别 17 条 RB 中的 3 条，召回率为 0.176。该组阳性样本少，结果提示需独立复核。图 2 左侧显示，随机森林在较高召回区间的精确率曲线总体更高。右侧校准图显示，两种模型的分箱预测率存在偏离，随机森林在高分箱中的观测 RB 比例高于平均预测分数。')
add_figure(doc, ROOT/'results_independent/figures/02_external.png', '图 2  外部验证中的精确率、召回率与概率校准。')

add_heading(doc, '3.5 阈值和有限预算筛选', 2)
add_p(doc, '利用开发集折外分数选择的 F1 最优阈值为逻辑回归 0.44 和随机森林 0.44。将该阈值冻结后应用于外部集，逻辑回归召回率由 0.730 提高到 0.762，随机森林召回率由 0.746 提高到 0.773，但精确率分别下降到 0.779 和 0.822。这一结果体现了阈值选择中的精确率和召回率权衡，因此本文主结果仍采用未调节的 0.50。')
add_table(doc, ['模型','优先比例','名额','RB 命中','命中率','RB 召回率','随机期望命中','提升倍数'], [
    ['逻辑回归','20%','129','109','0.845','0.589','36.9','2.96'],
    ['随机森林','20%','129','114','0.884','0.616','36.9','3.09'],
])
add_caption(doc, '表 4  外部验证集中按模型分数排序的 20% 优先筛选结果。')
add_p(doc, '两份名单重合 108 条，其中 96 条为 RB。各自独有的 21 条中，随机森林命中 18 条，逻辑回归命中 13 条。两模型均超过随机抽取的 95% 参照范围（28 至 46 条）。图 3 显示，前段排序曲线的累计命中增长快于随机基线，说明模型得分可以用于候选物优先级排序。该结论依赖外部样本的标签分布和结构范围，不能直接外推到其他化学空间。')
add_figure(doc, ROOT/'results_independent/figures/03_budget.png', '图 3  外部集按预测分数排序后的累计 RB 命中数。灰色带为随机抽取的 95% 范围。')

add_heading(doc, '3.6 描述符重要性', 2)
add_p(doc, '逻辑回归中，打乱被取代的苯环碳原子数（nCb-）后，验证折 AP 平均下降 0.118，其标准化回归系数为 −1.791。随机森林中，打乱分子图拉普拉斯矩阵最大特征值（SpMax_L）后，AP 平均下降 0.022，打乱质量加权 Burden 矩阵最大特征值 SpMax_B(m) 后下降 0.021。两模型各自排名前五的变量互不重合，且各自在五个验证折中的重要性均为正。氮原子数在逻辑回归中排第七，在随机森林中排第三。')
add_figure(doc, ROOT/'results_independent/figures/05_feature_importance.png', '图 4  仅在留出验证折计算的置换重要性。误差线为五个验证折重要性均值的 2.5% 和 97.5% 分位数。')
add_p(doc, '在 354 条 RB 与 698 条 NRB 中，41 项检验有 36 项达到 BH 阈值，BY 校正后保留 34 项。SpMax_B(m) 在两组中的中位数分别为 3.4955 和 3.8640，U 为 49,907.5，秩二列相关为 −0.596，BH 校正后 q < 0.001。相比之下，肼型氮计数 nN-N 的 q 为 0.0494，效应量仅为 −0.011，且未通过 BY 校正。由此可见，达到统计阈值的变量也可能只有很小的组间差异。')

add_heading(doc, '3.7 可靠性与不确定性', 2)
add_table(doc, ['比较对象','点估计','固定模型 95% 区间','重新拟合 95% 区间'], [
    ['RF-LR 的外部 F1 差','0.031','−0.002 至 0.065','−0.021 至 0.098'],
    ['RF-LR 的外部 AP 差','0.066','0.025 至 0.109','0.011 至 0.135'],
    ['RF-LR 的 20% 命中数差','5','0 至 16','0 至 19'],
])
add_caption(doc, '表 5  随机森林减逻辑回归的外部差异及重抽样区间。')
add_p(doc, '去重后，逻辑回归和随机森林的折外 F1 分别为 0.811 和 0.805。按相似结构分组后分别降至 0.798 和 0.789，提示近邻跨折可能使估计偏高。固定模型重抽样显示，随机森林的 F1、AP 和 20% 命中率点估计均高于逻辑回归，其中 AP 差的区间不包含零。重新拟合重抽样同时考虑训练样本变化，F1 差区间为 −0.021 至 0.098，AP 差区间为 0.011 至 0.135。因而随机森林的排序优势相对更稳定，而固定阈值 F1 的优势对训练样本变化较敏感。20% 名额下多命中的 5 条 RB 对应的重拟合区间为 0 至 19 条，不能排除两者持平。')
add_figure(doc, ROOT/'results_independent/figures/04_uncertainty.png', '图 5  外部指标差异的三种重抽样区间。差异定义为随机森林减逻辑回归。')

add_heading(doc, '4 讨论', 1)
add_p(doc, '本研究首先回答了结构描述符能否支持易生物降解性初筛这一问题。多数类基线虽然准确率较高，但无法识别任何 RB。逻辑回归和随机森林都明显超过该基线，说明 41 个描述符包含可用于区分 RB 与 NRB 的信息。开发集折外 AP 和外部 AP 均高于随机基线，且外部 20% 优先筛选命中数大幅超过随机期望，表明模型分数具备排序价值。')
add_p(doc, '对候选物排序的实际价值取决于漏判代价。在 129 个名额下，随机森林选出的名单中有 15 个假阳性，名单外仍有 71 条 RB。若把名额扩大到一半，随机森林命中 170 条，逻辑回归命中 173 条，领先顺序发生变化。可见全排序的 AP 优势不能保证每种名额下都多找回 RB。若研究目标强调尽可能少漏掉潜在底物，应在下一批候选物上预先规定漏判代价，并给低分样本留出抽查名额。')
add_p(doc, '逻辑回归在开发集固定阈值 F1 和 20 轮平均 F1 中略占优势，随机森林在排序指标、概率误差和清理外部集 F1 中占优。该差异可能来自训练样本规模有限、特征之间存在非线性关系、外部样本的结构分布变化和阈值固定方式。重新拟合区间覆盖零，说明模型选择不应只依赖外部集的一次点估计。更稳妥的判断是，随机森林更适合作为排序模型，逻辑回归仍然是具有透明系数和稳定性的基线模型。')
add_p(doc, '置换重要性给出了在留出折中的预测贡献，但特征之间可能相关，重要性会因模型结构和变量替代而变化。逻辑回归系数的正负方向描述的是模型评分关系，不能理解为某个结构属性导致了生物降解。随机森林的重要性尤其不能替代化学机制验证。若要讨论具体机制，还需要结合结构解释、实验测定和更有针对性的因果或机理研究。')
add_p(doc, '本研究有四点局限。第一，标签是标准筛选试验的二分类结果，无法给出降解速率、代谢产物或环境持久性。第二，外部验证表虽然没有纳入训练拟合，但来自相近研究体系，独立性低于真正的前瞻队列。第三，数据中已有描述符经过前期筛选，结果不能直接代表所有可能的分子表示。第四，20% 优先筛选名额是情景假设，真实实验决策还应考虑化合物成本、毒性、可获得性和安全限制。')
add_p(doc, '后续工作可以引入具有统一标签定义的第二个外部数据源，或者用现有 SMILES 计算分子指纹，比较描述符与分子指纹表示。任何扩展都应先统一标签定义并完成样本核对、结构重叠检查和预先定义的外部评估，避免通过不断增加模型和数据筛选提高表面分数。')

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
'[7] Pedregosa F, Varoquaux G, Gramfort A, et al. Scikit-learn: Machine Learning in Python. Journal of Machine Learning Research, 2011, 12: 2825-2830.',
'[8] Benjamini Y, Hochberg Y. Controlling the false discovery rate: a practical and powerful approach to multiple testing. Journal of the Royal Statistical Society Series B, 1995, 57(1): 289-300.',
'[9] Hastie T, Tibshirani R, Friedman J. The Elements of Statistical Learning. 2nd ed. New York: Springer, 2009.',
'[10] Benjamini Y, Yekutieli D. The control of the false discovery rate in multiple testing under dependency. The Annals of Statistics, 2001, 29(4): 1165–1188.'
]
for ref in refs:
    p=doc.add_paragraph(); p.paragraph_format.left_indent=Cm(0.74); p.paragraph_format.first_line_indent=Cm(-0.74); p.paragraph_format.space_after=Pt(3)
    r=p.add_run(ref); set_run_font(r, size=9.5)

add_heading(doc, '附录 A  AI 使用与核验说明', 1)
add_p(doc, '本研究使用 OpenAI ChatGPT 和 Codex 辅助拆解问题、编写和修改 Python 脚本、运行分析、生成图表、起草论文并整理汇报。采用了按重复描述符分组、逐行核对外部标签和配对重抽样等建议。主比较保留逻辑回归和随机森林，后加的分类器与单变量检验单列报告。')
add_p(doc, '在 tcx 服务器的 Python 3.11 环境完成实验。13 项测试核验了数据与指标等关键环节。verify.py 对输入哈希、标签及逐行预测进行独立检查，复算混淆矩阵、F1、AP、AUC、Brier 分数和排序命中数，并从 1,000 次重拟合记录复核百分位区间。依据区间结果，文中保留了外部 F1 差异方向仍有不确定性的结论。')
add_p(doc, 'AI 草稿曾将全部描述符视为连续量，并将检验总数误写为通过校正的数量。核对字段字典后区分连续量、计数和二元指标。tools/check_course.py 从原始秩和复算 U 与双侧 p 值，再用 SciPy 的校正函数交叉验证手写 BH 算法，确认 36 项通过。脚本还从五种模型的逐行预测复算 F1 和 AP。')
add_p(doc, '仓库地址为 https://github.com/booboox/biodegradation-ml 。代码仓库中提供原始数据、数据说明、源代码、测试、结果表和图表。运行环境为 Python 3.11，依赖版本记录在 requirements.txt 中。', first=True)
for cmd in ['cd biodegradation-ml', 'python3 -m pip install -r requirements.txt', 'bash tools/run_analysis.sh --server-fit', 'bash tools/run_analysis.sh --verify-only']:
    p=doc.add_paragraph(style=None); p.paragraph_format.left_indent=Cm(0.74); p.paragraph_format.space_after=Pt(1)
    r=p.add_run(cmd); set_run_font(r, name='Courier New', size=9)

add_heading(doc, '附录 B  论文结果与复现文件索引', 1)
add_table(doc, ['对应内容','仓库中的文件（相对路径）'], [
    ['表 1、表 3 与结构分组检验', 'results/metrics.csv'],
    ['表 2 与树深度诊断', 'results/course_extensions/ 下的 course_models_metrics.csv 和 complexity_folds.csv'],
    ['表 4 与图 3', 'results/budget.csv 和 cumulative.csv'],
    ['表 5 与图 5', 'results/intervals.csv'],
    ['图 1 与图 2', 'results/repeat_metrics.csv、external_clean.csv 和 calibration.csv'],
    ['图 4 的平均重要性及正向折数', 'results_independent/interpretation/ 下的 permutation_importance.csv'],
    ['单变量检验和两种校正', 'results/course_extensions/ 下的 descriptor_tests_bh.csv'],
])
add_caption(doc, '文件索引中的路径以仓库根目录为起点，同一行的文件位于同一目录。')

# footer
for section in doc.sections:
    footer = section.footer
    p = footer.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run('化合物易生物降解性预测与初筛决策研究    ·    '); set_run_font(r, size=8)
    field=OxmlElement('w:fldSimple'); field.set(qn('w:instr'),'PAGE'); p._p.append(field)

doc.core_properties.author='唐晨希'
doc.core_properties.title='基于可解释机器学习的化合物易生物降解性预测与初筛决策研究'
doc.core_properties.comments=''
doc.save(DOCX)
print(DOCX)
