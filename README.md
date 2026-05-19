# parse-order-classification

将每日订单分类日志导出为 XLSX 工作簿。

## 使用方式

```bash
python3 parse_order_classification.py YYYYMMDD
```

需要使用次一交易日日志补全隔夜仓出场数据时：

```bash
python3 parse_order_classification.py YYYYMMDD --next-date YYYYMMDD
```

也可以直接指定一个或多个日志文件，并通过 `--xlsx` 指定输出文件：

```bash
python3 parse_order_classification.py --xlsx OUT.xlsx LOG1 [LOG2 ...]
```

## 日志目录

日期模式下，脚本默认从当前脚本同级的 `logs` 目录读取日志，目录结构如下：

```text
logs/
  99998/algotrading_YYYYMMDD.log
  99999/algotrading_YYYYMMDD.log
  ccyf1/algotrading_YYYYMMDD.log
  qgyf1/algotrading_YYYYMMDD.log
```

例如执行 `python3 parse_order_classification.py 20260408` 时，脚本会查找 `logs/99998/algotrading_20260408.log`、`logs/99999/algotrading_20260408.log`、`logs/ccyf1/algotrading_20260408.log` 和 `logs/qgyf1/algotrading_20260408.log`。

如果日志不在默认目录，可以通过 `--log-root DIR` 指定日志根目录；该目录下仍需按账户名放置对应的 `algotrading_YYYYMMDD.log` 文件。

## 输出文件

日期模式下，输出文件默认写入脚本同级目录，文件名为 `parse_order_classification_YYYYMMDD.xlsx`。如需指定输出路径，可使用 `--xlsx OUT.xlsx`。
