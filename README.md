# 基于可解释机器学习的化合物易生物降解性预测与初筛决策研究

唐晨希 · 《人工智能与数据科学：生物医药中的方法与实践》

在候选底物的实验核验名额有限时，能否用 41 个分子描述符优先找出达到易生物降解标准的化合物？

[论文 PDF](paper/manuscript.pdf) · [论文 Word](paper/manuscript.docx) · [汇报 PPTX](slides/biodegradation_presentation.pptx) · [汇报 PDF](slides/biodegradation_presentation.pdf) · [逐页讲稿](slides/speaker-notes.md) · [评分项与证据](docs/rubric.md) · [AI 使用说明](AI_USE.md)

## 主要发现

开发集 1,055 条，外部补充表 670 条，剔除跨表重叠 22 条和重复 1 条后保留 647 条，其中达标（RB）185 条。两模型共用五折分组、输入变量和 0.50 主阈值。

|模型|折外 F1|外部 F1|外部 AP|前 129 条命中 RB|名单外 RB|
|---|---:|---:|---:|---:|---:|
|L2 逻辑回归|0.812|0.765|0.789|109|76|
|随机森林|0.809|0.795|0.855|114|71|

随机抽取 129 条期望命中 36.9 条。按开发组和外部记录重抽、重拟合 1,000 次，森林减回归的 AP 差 95% 区间为 [0.011, 0.135]，F1 差为 [−0.021, 0.098]，命中数差为 [0, 19]。森林排序值得参考，但不能保证任意名额下都更优。两模型在含卤子组均仅找回 3/17 条 RB，低分候选仍需核验。结果不推断降解机制、代谢通路或因果关系。

## 数据与证据

- [数据出处、许可与校验值](data/README.md) 和 [字段字典](data/dictionary.csv) 对应随仓库提供的两份原始文件。
- [主分析方案](docs/analysis-plan.md)、[探索分析](docs/exploration.md) 与 [结果解读](docs/results-summary.md) 区分主要比较和后续验证。原方案为工作记录，未做公开预注册。
- [逐行预测与主要结果](results/) 和 [同数据独立复跑](results_independent/) 包含重抽样表、折号、置换重要性和论文图。复跑不能代替对新数据的前瞻验证。
- [课程补充分析](results/course_extensions/) 包括高斯朴素贝叶斯、LDA、RBF-SVM 与两个主模型的对照、树复杂度实验、41 项秩和检验和 BH/BY 校正。补充方法在主分析后增加，未用于更改阈值或筛选特征。

## 在 Linux 计算服务器复现

本项目的训练、统计、制图与结果审计均使用 tcx 的 CPU。使用 Python 3.11，依赖见 [requirements.txt](requirements.txt)。已包含数据，原始文件完整时不需要重新下载。

```bash
git clone https://github.com/booboox/biodegradation-ml.git
cd biodegradation-ml
python3.11 -m venv .venv
source .venv/bin/activate
python3 -m pip install -r requirements.txt
python3 -m pytest -q tests
bash tools/run_analysis.sh --verify-only
python3 tools/check_submission.py
python3 -m tools.check_slide_charts
```

快速核验从存档分数重算指标，交叉检查秩和检验与 BH 校正。最后两条命令核对论文和 PPT 的五张结果表、11 页备注标题，以及六张图表的内嵌工作簿和统计结果。以下命令完整重拟合，耗时主要来自 1,000 次重抽样。

```bash
bash tools/run_analysis.sh --server-fit
```

脚本打印新的 `.build/run-XXXXXXXX/` 目录。主分析及补充结果在其 `results/` 下，置换重要性在 `interpretation/` 下，五幅图在 `figures/` 下。运行不覆盖归档。主结果对照 `results/metrics.csv`、`budget.csv`、`intervals.csv`，补充结果对照 `results/course_extensions/`。补充模型入口为 `src/course_extensions.py`，旧探索脚本 `src/extension.py` 不参与论文结果生成。

## 生成论文与幻灯片

汇报定稿在 WPS 演示中保存，并由 WPS 导出高清 PDF。第 2 页沿用开题原图。六张图表各带一份内嵌工作簿，可在 WPS 图表工具中编辑数据。幻灯片使用宋体（Songti SC）与苹方（PingFang SC），异机放映可直接使用 PDF。

以下命令可从仓库根目录重建演示稿与论文，运行会替换同名文件。排版使用归档数据和固定表值，更换数据后请同步更新文字、表格和图片。论文使用 Noto Sans CJK SC。命令行 PDF 转换需要 LibreOffice，字体和图表布局可能与 WPS 略有差异。

```bash
python3 -m pip install -r requirements-docs.txt
python3 build_paper.py
python3 build_slides.py
soffice --headless --convert-to pdf --outdir paper paper/manuscript.docx
soffice --headless --convert-to pdf --outdir slides slides/biodegradation_presentation.pptx
```
