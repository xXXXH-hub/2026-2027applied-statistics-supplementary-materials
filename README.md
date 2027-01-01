# 论文附件说明

## 1. 当前目录与文件

| 位置                 | 保留内容                                                     |
| ------------------ | -------------------------------------------------------- |
| [data](data)       | 处理后的地块分析CSV、数据Excel工作簿                                   |
| [第一章](第一章)         | 图1-1的2019—2024年逐点来源CSV与PNG；研究技术路线draw.io图源与PNG           |
| [第二章](第二章)         | 预处理复核结果JSON；数据预处理与核验流程的draw.io图源及PNG                     |
| [第三章](第三章)         | 统计分析与图表.xlsx；固定种子抽样记录、描述统计、回归结果CSV；完整计算结果JSON；5张统计图      |
| [第四章](第四章)         | 逐村或工区删除的系数核对CSV及敏感性图                                     |
| [scripts](scripts) | 10个数据整理、计算、绘图、Excel生成代码及配置文件，具体用途见第4节                    |
| [展示系统](展示系统)       | index.html、打开系统.cmd、app_template.html、build_dashboard.py |

## 2. 数据与结果的使用口径

地块数据来自清流县公开防控方案附表3-1的疫情发生明细，共335条记录，其中新增125条、结转210条，覆盖8个乡镇、52个村或工区分组，明细面积合计33795.97亩。该面积是登记清单合计；文件中的方案年度不等于逐地块全年连续观测。

固定抽样以新增、结转为两个层，分别抽取37条、63条，合计100条，随机种子为20261226。样本记录直接面积合计10526.75亩，按分层扩展权重得到的总体面积估计为35227.95亩，两者不能混用。Welch比较、乡镇调整回归及村级CR1推断使用完整335条记录，差值方向统一为“新增减结转”。

展示系统的“登记概览”和“地块明细”支持乡镇、类别、检索词与固定样本的组合筛选；“统计结果”页展示保存的固定分析结果，不随筛选条件重新拟合模型。网页、CSV与计算结果之间的对应关系，可通过记录ID、来源页码及输入文件指纹核查。

图1-1的全国病虫害资料单独用于引言背景展示，其逐点来源见[来源CSV](第一章/图1-1_全国林业病虫害_2019-2024年_逐点来源.csv)，不参与清流县地块抽样和回归计算。

## 4. scripts中10个文件的用途

| 文件                                                                 | 用途与依赖                                                                            |
| ------------------------------------------------------------------ | -------------------------------------------------------------------------------- |
| [prepare_data.py](scripts/prepare_data.py)                         | 从官方网页和PDF取数、核验、整理数据，并调用build_workbook.mjs生成数据Excel；需要网络、lxml、pdfplumber及相应Node环境 |
| [build_workbook.mjs](scripts/build_workbook.mjs)                   | 生成数据Excel，由prepare_data.py调用；依赖Node及@oai/artifact-tool                           |
| [chapter3_analysis.py](scripts/chapter3_analysis.py)               | 描述统计、固定分层抽样、总量估计、Welch检验、OLS回归、村级CR1推断及诊断；依赖NumPy、SciPy、Matplotlib               |
| [chapter4_results_plot.py](scripts/chapter4_results_plot.py)       | 读取完整计算结果，整理逐村删除系数并绘制敏感性图                                                         |
| [plot_intro_six_years.py](scripts/plot_intro_six_years.py)         | 生成引言中2019—2024年全国林业病虫害多折线图及来源数据文件                                                |
| [build_chapter3_workbook.mjs](scripts/build_chapter3_workbook.mjs) | 根据计算结果生成分析工作簿及原生图表；依赖Node及@oai/artifact-tool                                     |
| [export_excel_charts.ps1](scripts/export_excel_charts.ps1)         | 调用Windows本机Excel导出乡镇构成图和均值图；需要安装Microsoft Excel                                  |
| [paper_presentation.py](scripts/paper_presentation.py)             | 提供分析和绘图脚本调用的共用配色等辅助功能                                                            |
| [research_theme.json](scripts/research_theme.json)                 | 深蓝、青绿、珊瑚橙等颜色配置，被Python辅助模块及分析工作簿生成器读取                                            |
| [requirements_chapter3.txt](scripts/requirements_chapter3.txt)     | 原分析环境的依赖清单；其中python-docx用于早期Word写入流程，当前统计计算不依赖该功能                                |
