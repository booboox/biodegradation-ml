# 评分项与提交证据

本表按课程评分标准定位可检查的证据，分值为各项上限。实际成绩由授课教师评定。

|维度|分值|论文与汇报位置|可复核的证据与限制|
|---|---:|---|---|
|研究问题与意义|10|引言，PPT 1–2|将候选底物优先核验转化为 129 个名额能找回多少 RB。明确与代谢研究的联系及标签边界。|
|数据处理与方法设计|20|第 2 节，PPT 3–4|[字典](../data/dictionary.csv) 区分变量类型。[重叠审计](../results/external_audit.csv) 记录逐行保留规则。[方案](analysis-plan.md) 说明分组、阈值和模型参数。|
|分析结果与可靠性|25|第 3 节，PPT 5–10|[指标表](../results/metrics.csv)、[子组](../results/subgroups.csv)、[区间](../results/intervals.csv) 和 [预算对照](../results/budget.csv) 覆盖多数类、重复划分、结构分组、外部数据和重抽样。|
|研究解释与结论|15|第 4–5 节，PPT 7–11|区分整体 AP 和有限名单命中，报告含卤子组漏判与预算改变后的次序反转。外部表并非前瞻验证。|
|AI 使用与可复现性|10|附录 A、B，PPT 11|[AI 说明](../AI_USE.md) 给出纠错实例。[运行入口](../tools/run_analysis.sh) 生成五幅图，另可从逐行结果快速核验。|
|学术论文写作|10|[Word](../paper/manuscript.docx)、[PDF](../paper/manuscript.pdf)|含摘要、关键词、引言、方法、结果、讨论、结论、10 条参考文献、5 张结果表、5 幅图和附录。|
|课堂汇报|10|[PPTX](../slides/biodegradation_presentation.pptx) 与 [讲稿](../slides/speaker-notes.md)|11 页安排 9 分 30 秒，留出 30 秒停顿。实际时长取决于讲述速度。|

## 课堂方法与研究问题

|课程主题|在本研究中解决的问题|证据|
|---|---|---|
|变量与数据类型|为什么 RB 编为 1 仍是分类问题？|第 2.1 节，C%、nN 和 B01[C-Br] 的量尺对照|
|统计检验与假设设计|单个描述符在两组中的分布有什么差异？|第 2.5、3.6 节，秩和检验、效应大小|
|多重检验校正|同时比较 41 项如何处理假发现？|[BH 与 BY](../results/course_extensions/descriptor_tests_bh.csv)|
|机器学习与朴素贝叶斯|高召回率会带来多少误报？|[外部混淆计数](../results/course_extensions/course_models_metrics.csv)|
|线性模型、LDA 与逻辑回归|线性边界与 L2 惩罚各有什么作用？|第 2.3 节和表 2|
|SVM|非线性核在外部数据上能否保持领先？|第 3.3 节，折外与外部对照|
|集成学习与 Bootstrap|森林如何平均多树预测？样本变化怎样影响结论？|第 2.3、2.5 节与表 5，区分模型内抽样和评估重抽样|
|欠拟合与过拟合|训练 F1 同为 1 的模型泛化表现是否相同？|[训练与验证逐折对照](../results/course_extensions/complexity_folds.csv)|
|正则化与验证策略|怎样避免重复样本和阈值选择泄漏？|第 2.2–2.4 节，[折号](../results/folds.csv) 与 [模型实现](../src/models.py)|
