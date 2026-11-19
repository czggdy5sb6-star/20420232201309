# Golub 白血病差异表达：交付与复现

主文件为 `Golub白血病差异表达_完整论文_嵌入图表.docx`，阅读定稿为 `Golub白血病差异表达_期刊排版.pdf`。摘要通栏，正文双栏，紧凑表格单栏、宽表与大图通栏；含结构式摘要、Research in context、引言、方法、结果、讨论和参考文献。表格按所给四篇PDF实际页面重做：浅粉底、细红框、无内部竖线、下置注释和表题、合并均值差与95%CI。HTML版将图像作为base64嵌入，单独复制文件仍能显示图片。Markdown为可编辑文本底稿。

## 数据边界

唯一实测数据是相邻项目 `6. multiple-test/6. multiple-test/data/leukemia.csv`。没有合并其他数据。所给四份Lancet PDF仅作结构与排版参考；检索文献仅用于背景与讨论。原notebook的正态模拟作为单独的人工计算实验保留，不能称为新增患者或实测表达数据。

## 运行顺序

在本目录启动PowerShell：

```powershell
$env:MPLCONFIGDIR = (Join-Path $PWD '.mplconfig')
py analysis_golub_article.py
py reproduce_original_notebook.py
py build_golub_manuscript.py
```

分析及文档生成脚本在本环境的Python 3.9下执行，所用numpy 1.26.4、pandas 2.0.3、scipy 1.13.1、matplotlib 3.7.5；另需python-docx、IPython。课程原requirements要求的scipy≥1.15不支持当前Python 3.9，因此使用兼容版本。Welch区间和BH实现均保留；自实现BH与SciPy实现对全部7129项核对一致。

## 原notebook覆盖

|原实验|文章位置|完整输出|
|---|---|---|
|A 全零、第一次运行|表2、表3、表S1、图1|simulation-all-null.csv、null-summary.csv、null-variation.csv|
|B 强/弱信号，各1000次|表4、图2|simulation-signal_1.0.csv、simulation-signal_0.5.csv、signal-summary.csv|
|C0 数据哈希、维度、分组|方法、表1|dataset-summary.json、已执行notebook|
|C1 全家族Welch与三种规则|表5、图3|discovery.csv、discovery_counts.csv|
|C2 先选20项再校正的错误示例|表6|selection-bias.csv全部20项、已执行notebook完整显示|
|C3 效应、区间、候选锁定|表7|locked-candidates.csv、discovery.csv|
|C4 同方向且10项Bonferroni验证|表8、图4、图5A/B|replication.csv|
|新增：秩检验、截尾均值|表9|sensitivity.csv|
|新增：逐一样本删除|表10|sensitivity.csv|
|新增：PCA及效应排序|图6及正文|pca_coordinates.csv、top_effect_sizes.csv|

所有CSV、图像及原notebook完整执行版均在 `golub_analysis_outputs` 中。原notebook仅替换路径与输出位置，其10个代码单元均实际执行，发现与验证CSV通过逐列一致性核对。输出notebook含数据表与图像。

## 主要结论

- 发现集：原始p≤0.05为1694项；Bonferroni为26项；BH为535项。
- 前10锁定候选：10项方向一致，7项通过主验证。
- 其中6项同时通过主Welch、Mann–Whitney及20%截尾Welch的各自10项Bonferroni阈值；U22376_cds2_s_at在截尾检验下未通过。
- 未进行探针—基因映射，不把探针数称为基因数，不作未经核验的机制解释。历史留出不是新的外部队列，统计关联不是临床有效性。

## 排版检查的边界

修订后已使用本机Microsoft Word实际导出PDF，渲染全部页面检查表格、图像、分栏和留白。PDF固定分页，可优先查看；Word/WPS版本及字体替换可能影响可编辑稿分页。参考论文渲染页及修订稿页面预览位于layout_review；旧版文档备份位于layout_review/previous_version。
