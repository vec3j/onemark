原始 SCADA 数据不是天然适合机器学习的。原始数据可能分散在不同文件中，具有不同的空间尺度（风机级别、风电场级别），还存在缺失值、重复记录和时间不一致的问题。

因此，必须先通过：

\boxed{ \text{读取} \rightarrow \text{时间对齐} \rightarrow \text{分组聚合} \rightarrow \text{数据合并} \rightarrow \text{特征构造} \rightarrow \text{质量检查} }

才能得到真正可以用于时间序列模型训练的数据集。
