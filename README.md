# 注意：本版最新使用说明

**最新三轮结果独立字段、三个历史年度分别匹配，请优先阅读 [`README_三阶段独立结果与多年匹配.md`](README_三阶段独立结果与多年匹配.md)。**

以下为原项目历史使用说明，部分字段名 `record-2024/record_direct/编号-b` 仅描述旧版本，最终输出以最新说明为准。

---

# relation_latest_cli

这个项目支持命令行运行，不需要再进代码里改路径。

## 一、一键完整流程，推荐用这个

完整流程会先做 A/B 历年招生计划目录批量对照，再处理三个关系明细 Sheet 的 `direct_key` 数据，最后输出带 `match_word / record_direct / eid_direct` 的最终文件。

```bash
python Matched_of_cmd.py \
  --a-dir "/Users/bangongyi/Desktop/24年招生计划清洗/Merge/Tim/25" \
  --b-dir "/Users/bangongyi/Desktop/24年招生计划清洗/Merge/Tim/24" \
  --output-dir "/Users/bangongyi/Desktop/24年招生计划清洗/Merge/Tim/Spark"
```

常用参数：

```bash
python Matched_of_cmd.py \
  --a-dir "/path/25" \
  --b-dir "/path/24" \
  --output-dir "/path/output" \
  --current-year 2025 \
  --history-year 2024 \
  --output-suffix "-final" \
  --max-workers 2
```

参数说明：

| 参数 | 作用 |
|---|---|
| `--a-dir` | A目录，当前年数据目录，例如 2025 年数据 |
| `--b-dir` | B目录，历史年数据目录，例如 2024 年数据 |
| `--output-dir` | 最终输出目录，只保存最终 Excel |
| `--current-year` | 当前年/A文件年份；不传则自动取最大年份 |
| `--history-year` | 历史年/B文件年份；不传则自动识别非当前年 |
| `--output-suffix` | 最终输出文件后缀，默认 `-final` |
| `--max-workers` | 并行省份数量，内存压力大就改成 `1` |
| `--keep-temp` | 保留第 1 步临时中间目录，方便排查问题 |

查看帮助：

```bash
python Matched_of_cmd.py --help
```

## 二、只跑第 1 步 A/B 对照

如果你只想生成第 1 步 A/B 对照结果，可以运行：

```bash
python ab_compare_first_script.py \
  --a-dir "/path/25" \
  --b-dir "/path/24" \
  --output-a-dir "/path/ab_output" \
  --max-workers 2 \
  --save-b-output false \
  --save-report false
```

查看帮助：

```bash
python ab_compare_first_script.py --help
```

## 三、只跑第 2 步 direct_key 后处理

如果你已经有第 1 步输出文件，只想重新生成 `match_word / record_direct / eid_direct`，可以运行：

```bash
python run_relation_direct_match.py \
  --input "/path/ab_output" \
  --output-dir "/path/final_output" \
  --current-year 2025 \
  --history-year 2024 \
  --output-suffix "-final"
```

查看帮助：

```bash
python run_relation_direct_match.py --help
```

## 四、输出说明

完整流程最终输出文件在：

```text
--output-dir
```

默认最终文件后缀是：

```text
-final
```

例如第 1 步临时文件名是：

```text
guangdong-result.xlsx
```

最终输出为：

```text
guangdong-result-final.xlsx
```

三个关系明细 Sheet 会新增/覆盖：

```text
match_word
record_direct
eid_direct
```

生成 `match_word` 时，如果同一行 `专业标签` 包含 `公费师范` 或 `优师`，会自动补充 `师范类`；已有 `师范类` 时不会重复追加。

主表末尾也会根据 A 文件当前年份的编号回填：

```text
match_word
record_direct
eid_direct
```

## 五、保留原来的运行方式

如果不传命令行参数，脚本仍然会使用代码里的默认路径配置运行。也就是说，原来的 Jupyter/直接运行方式没有废掉。



## v2 命令行兼容说明

一键入口支持两个等价输出参数：

```bash
python Matched_of_cmd.py --a-dir /path/25 --b-dir /path/24 --output-a-dir /path/out
```

`--output-a-dir` 是为了兼容服务端旧调用参数，内部等同于 `--output-dir`。


## 文件名省份识别

本版支持中文省份名和拼音省份名两种文件名：

```text
河北.xlsx / 2024-河北.xlsx
hebei.xlsx / 2024_hebei_result.xlsx / he-bei.xlsx
chongqing.xlsx / shaanxi.xlsx / shanxi.xlsx / nei_meng_gu.xlsx
```

注意：山西使用 `shanxi`，陕西使用 `shaanxi`。


## v4 省份拼音兼容说明

本版输入文件名和输出文件名使用服务端省份拼音 key：`beijing`、`tianjin`、`hebei`、`shanxi`、`neimenggu`、`liaoning`、`jilin`、`heilongjiang`、`shanghai`、`jiangsu`、`zhejiang`、`anhui`、`fujian`、`jiangxi`、`shandong`、`henan`、`hubei`、`hunan`、`guangdong`、`guangxi`、`hainan`、`chongqing`、`sichuan`、`guizhou`、`yunnan`、`sanxi`、`gansu`、`qinghai`、`ningxia`、`xinjiang`。

特别注意：`shanxi` 识别为山西，`sanxi` 识别为陕西；同时兼容历史写法 `shaanxi` 作为陕西。
