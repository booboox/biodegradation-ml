# 化合物易生物降解性预测与初筛决策研究

本项目围绕以下问题展开

> 在相同的分子结构描述符和严格无信息泄漏的验证条件下，随机森林相对于逻辑回归能否提高对易生物降解化合物的识别和排序能力，哪些描述符对预测贡献较大，以及模型排序是否适合有限预算初筛。

## 项目内容

- UCI QSAR biodegradation 数据核验与样本重叠审计
- 逻辑回归和随机森林的分层分组五折交叉验证
- 20 轮重复划分和结构相似性压力测试
- 公开外部验证表的重叠清理与外部评估
- F1、精确率、召回率、AP、ROC-AUC 和 Brier 分数
- 概率阈值敏感性和 20% 优先筛选分析
- 留出折置换重要性
- 固定模型、结构簇和重新拟合重抽样区间
- 论文初稿、图表和 AI 使用说明

## 目录

```text
biodegradation-ml/
├── data/                     原始数据和数据来源说明
├── src/                      数据、模型、评估和解释代码
├── tests/                    数据与指标核验测试
├── results/                  可审计的主结果表
├── results_independent/      tcx 服务器独立复跑结果和图表
├── docs/                     分析方案和结果摘要
├── paper/                    Word 论文、PDF 和渲染预览
├── tools/                    复现实验脚本
└── requirements.txt          Python 依赖
```

## 复现方式

主模型是 scikit-learn 的逻辑回归和随机森林。它们主要使用 CPU，因此实验统一在 `tcx` 服务器的 Python 3.11 环境运行，未在本机拟合。服务器上的完整运行命令如下

```bash
cd ~/qsar-course-20261218
source .venv/bin/activate
bash tools/run_analysis.sh --server-fit
python3 -m src.interpretation --out .build/interpretation
```

数据、预测和汇总结果可以使用独立审计脚本复核

```bash
python3 verify.py --results results
```

## 主要结果

- 开发集折外 F1 为 0.812（逻辑回归）和 0.809（随机森林）
- 清理后的外部验证集 F1 为 0.765（逻辑回归）和 0.795（随机森林）
- 外部集 20% 优先筛选命中 109 条（逻辑回归）和 114 条（随机森林）RB
- 重新拟合重抽样下的外部 F1 差值区间为 −0.021 至 0.098，覆盖零

详细解释见 `docs/results-summary.md`，论文见 `paper/manuscript.docx` 和 `paper/rendered/manuscript.pdf`。
