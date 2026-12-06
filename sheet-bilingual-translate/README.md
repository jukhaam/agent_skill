# sheet-bilingual-translate

批量把 **CSV / Excel** 表格中的英文字段名和描述列翻译成中文，或把中文列翻译成英文（**中英互译**），在原列后**紧邻插入译文列**，其余列顺次后移，生成中英对照表。

Batch-translate column names and descriptions in **CSV / Excel** tables **between Chinese and English**, inserting each translated column **immediately next to** its source and shifting the remaining columns right.

支持 `.csv`、`.xlsx`、`.xlsm`；方向可选 `en2zh`（英译中，默认）与 `zh2en`（中译英）。诞生于 CENTER-TBI 变量字典（2930 个变量）的实战翻译。

Supports `.csv`, `.xlsx`, `.xlsm`, with `en2zh` (English→Chinese, default) and `zh2en` (Chinese→English) directions. Born from a real-world translation of the CENTER-TBI variable dictionary (2,930 variables).

[中文](#中文文档) · [English](#english)

<a id="chinese"></a>

## 中文文档

### 为什么不用简单的机翻脚本？

大规模表格翻译最容易翻车的地方不是"翻得慢"，而是**翻错且看不出来**：

- 把多句用 `||` 拼在一起翻译，翻译通道会合并/截断相邻句子，导致译文整体错位。错位后每句仍是通顺译文，肉眼极难发现。
- 变量名直译会出笑话：`Inj`（损伤）→"注射"，`ISS`（损伤严重度评分）→"国际空间站"。

这个 skill 的做法：

1. **逐条翻译 + 8 路并发**（约 2700 条 3–4 分钟），绝不拼接翻译
2. **先去重**（2930 行里只有 2718 个唯一文本）
3. **缓存落盘，按方向分文件**（中断可续跑，改需求只翻新文本）
4. **变量名用词典规则化翻译**（前缀 + 驼峰词根 + 人工缩写映射；中译英反向复用同一份词典）
5. **随机抽检 + 定点查易错词**的质量校验
6. **Excel 用标准库读写**，不依赖 openpyxl / pandas
7. **目标语言校验**：英译中必须含中文、中译英不得残留中文，可疑译文直接置空
8. **人工词典最高优先级**：补进 `MANUAL` 的术语无条件覆盖旧缓存，重跑即生效

### 目录结构

```
sheet-bilingual-translate/
├── SKILL.md                    # WorkBuddy skill 定义（触发条件、铁律、标准流程）
├── README.md                   # 本文件（中英双语）
├── CHANGELOG.md                # 版本记录
├── LICENSE                     # MIT 许可
├── scripts/
│   ├── translate_table.py      # 主脚本：CSV/Excel 读写 + 去重/并发/缓存/词典/校验
│   └── selftest.py             # 离线自检（不联网、不改包内文件）
├── assets/
│   └── dict_template.json      # 可复用词典：27 前缀 + 1600+ 医学词根 + 人工术语（双向复用）
└── references/
    └── pitfalls.md             # 踩坑记录：通道对比、错位机理、额度限制
```

### 安装

#### 作为 WorkBuddy skill 使用（推荐）

把整个 `sheet-bilingual-translate/` 目录复制到：

```
~/.workbuddy/skills/
```

下次对话中直接说"把这张 Excel 表的 Name 和 Label 中英互译"即可自动触发。

#### 作为独立命令行工具使用

无需安装，Python 3 标准库直接运行：

```bash
python scripts/translate_table.py \
  --input "输入表.xlsx" \
  --outdir "输出目录" \
  --direction en2zh \
  --dict "assets/dict_template.json" \
  --workers 8 --qc 15
```

中译英只需要把方向换成 `zh2en`，缓存会自动分开：

```bash
python scripts/translate_table.py \
  --input "中文表.csv" --outdir "输出目录" \
  --direction zh2en --dict "assets/dict_template.json"
```

支持多个 `--input` 一次处理多张表；输出文件名后缀统一为 `_中英对照`，CSV 输入输出 CSV，Excel 输入输出 `.xlsx`。

### 参数说明

| 参数 | 说明 |
|---|---|
| `--input` | 输入表格路径（`.csv` / `.xlsx` / `.xlsm`），可重复指定多个 |
| `--outdir` | 输出目录（脚本只写复制件，不改原文件） |
| `--direction` | `en2zh`=英译中（默认）；`zh2en`=中译英 |
| `--sheet` | Excel 工作表名称或 1-based 序号；`all`=逐个工作表分别输出；默认第一个 |
| `--dict` | 词典 JSON 路径（中英双向复用） |
| `--cache` | 译文缓存路径（默认 `translation_cache_<方向>.json`，两个方向不混用） |
| `--name-col` / `--label-col` | 列名不是 `Name`/`Label` 时指定 |
| `--workers` | 并发数，默认 8 |
| `--qc` | 随机抽检条数，默认 15 |

依赖：Python 3 标准库即可（`urllib`、`csv`、`json`、`re`、`zipfile`、`xml.etree` 等），**无需 pip 安装**。翻译走有道网页版接口，需联网。旧版 `.xls` 请先另存为 `.xlsx`。

补充行为：CSV 编码按 utf-8-sig → gb18030 → utf-8 自动回退；额外列不会丢弃；同名输入文件不会互相覆盖。Excel 含公式或合并单元格会给出警告，输出按值写出、**不保留公式/样式/合并单元格**，所有单元格按文本写入以避免编号丢前导零。变量名词典未命中的词会写入 `未命中词典_<方向>.txt`。改完脚本可跑 `python scripts/selftest.py` 做离线自检。

### 词典格式

`assets/dict_template.json` 结构：

```json
{
  "PREFIX": { "Subject": "受试者", "Imaging": "影像" },
  "ROOT":   { "age": "年龄", "inj": "损伤" },
  "MANUAL": { "Brain Injury ISS": "脑损伤严重度评分", "GCS": "GCS" }
}
```

- `PREFIX`：表名/协议前缀
- `ROOT`：驼峰词根（小写键）
- `MANUAL`：整词人工映射，优先级最高，用于缩写和易错词
- 中译英时脚本自动反向复用这份词典（词根转为驼峰，缩写保留 `MANUAL` 写法），不需要另做英文词典

换领域时复制一份模板，按实际变量补全词条即可。

### 铁律

1. 绝不把多句拼在一起翻译；若必须批量，校验"返回段数 == 请求段数"，否则整批逐条重译
2. 先去重再翻译
3. 结果写缓存 JSON，按方向分文件，支持中断续跑
4. 变量名列不直译，用词典（双向复用）
5. 只生成复制件到新目录，绝不改动原文件
6. Excel 读写只用标准库，不引入第三方依赖
7. 目标语言校验：英译中必须含中文、中译英不得残留中文，可疑译文置空
8. `MANUAL` 无条件覆盖旧缓存，补词后重跑即刻生效

### 来源

CENTER-TBI 数据申请与变量字典整理项目实战总结（2026-12）。词典中的医学词根与缩写来自该项目 2930 个变量的逐条核对。

<a id="english"></a>

## English

### Why not just use a simple machine-translation script?

The real danger in large-scale table translation is not slowness — it is **being wrong without noticing**:

- Concatenating multiple sentences with `||` before translating makes the translation channel merge or truncate adjacent sentences, shifting the entire translation out of alignment. After the shift, every sentence still reads fluently, so the error is nearly invisible to the eye.
- Literal translation of variable names produces howlers: `Inj` (injury) becomes "注射" (injection), and `ISS` (Injury Severity Score) becomes "国际空间站" (International Space Station).

How this skill works:

1. **Translate one item at a time with 8-way concurrency** (~2,700 items in 3–4 minutes); never concatenate items
2. **Deduplicate before translating** (only 2,718 unique strings among 2,930 rows)
3. **Persist a translation cache per direction** (resume after interruption; only new strings are translated)
4. **Translate variable names rule-based with a dictionary** (prefix + CamelCase roots + manual abbreviation mapping; the same dictionary is reused in reverse for Chinese→English)
5. **Quality checks: random sampling + targeted checks of error-prone terms**
6. **Excel I/O uses only the standard library** — no openpyxl / pandas required
7. **Target-language sanity check**: en2zh output must contain Chinese, zh2en must not; suspicious output is blanked out
8. **Manual dictionary always wins**: entries added to `MANUAL` override stale cached translations on the next run

### Directory structure

```
sheet-bilingual-translate/
├── SKILL.md                    # WorkBuddy skill definition (triggers, hard rules, workflow)
├── README.md                   # This file (bilingual)
├── CHANGELOG.md                # Version history
├── LICENSE                     # MIT license
├── scripts/
│   ├── translate_table.py      # Main script: CSV/Excel I/O + dedupe / concurrency / cache / dictionary / QC
│   └── selftest.py             # Offline self-check (no network, no changes to package files)
├── assets/
│   └── dict_template.json      # Reusable bilingual dictionary: 27 prefixes + 1,600+ medical roots + manual terms
└── references/
    └── pitfalls.md             # Pitfall notes: channel comparison, misalignment mechanism, rate limits
```

### Installation

#### As a WorkBuddy skill (recommended)

Copy the whole `sheet-bilingual-translate/` directory into:

```
~/.workbuddy/skills/
```

In the next conversation, simply say something like "translate the Name and Label columns of this Excel sheet between Chinese and English" and the skill will trigger automatically.

#### As a standalone command-line tool

No installation needed — Python 3 standard library only:

```bash
python scripts/translate_table.py \
  --input "input.xlsx" \
  --outdir "output_dir" \
  --direction en2zh \
  --dict "assets/dict_template.json" \
  --workers 8 --qc 15
```

For Chinese→English, just switch `--direction zh2en`; the cache file is separated automatically:

```bash
python scripts/translate_table.py \
  --input "中文表.csv" --outdir "output_dir" \
  --direction zh2en --dict "assets/dict_template.json"
```

Multiple `--input` flags can be supplied to process several tables at once. Outputs use the `_中英对照` suffix; CSV inputs produce CSV outputs, Excel inputs produce `.xlsx`.

### Parameters

| Parameter | Description |
|---|---|
| `--input` | Input table path (`.csv` / `.xlsx` / `.xlsm`); may be repeated |
| `--outdir` | Output directory (the script only writes copies; originals are never modified) |
| `--direction` | `en2zh` = English→Chinese (default); `zh2en` = Chinese→English |
| `--sheet` | Excel sheet name or 1-based index; `all` = one output per sheet; defaults to the first sheet |
| `--dict` | Path to the bilingual dictionary JSON |
| `--cache` | Translation cache path (default `translation_cache_<direction>.json`; directions never share a cache) |
| `--name-col` / `--label-col` | Use when column names are not `Name` / `Label` |
| `--workers` | Number of concurrent workers, default 8 |
| `--qc` | Number of random quality-check samples, default 15 |

Dependencies: Python 3 standard library only (`urllib`, `csv`, `json`, `re`, `zipfile`, `xml.etree`, etc.); no pip install required. Translation uses the Youdao web endpoint and requires an internet connection. Legacy `.xls` files should be saved as `.xlsx` first.

Extra behavior: CSV encoding falls back utf-8-sig → gb18030 → utf-8; extra columns are kept; same-named inputs never overwrite each other. Excel files containing formulas or merged cells trigger a warning — output is value-based and **does not preserve formulas/styles/merged cells**, and all cells are written as text to avoid losing leading zeros in IDs. Unmatched variable-name roots are written to `未命中词典_<direction>.txt`. After changing the script, run `python scripts/selftest.py` for an offline check.

### Dictionary format

Structure of `assets/dict_template.json`:

```json
{
  "PREFIX": { "Subject": "受试者", "Imaging": "影像" },
  "ROOT":   { "age": "年龄", "inj": "损伤" },
  "MANUAL": { "Brain Injury ISS": "脑损伤严重度评分", "GCS": "GCS" }
}
```

- `PREFIX`: table-name / protocol prefixes
- `ROOT`: CamelCase roots (lowercase keys)
- `MANUAL`: whole-term manual mappings, highest priority, for abbreviations and error-prone terms
- For Chinese→English, the script reuses the same dictionary in reverse (roots become CamelCase; abbreviations keep their `MANUAL` spelling) — no separate English dictionary needed

For another domain, copy the template and fill in entries for the actual variables.

### Hard rules

1. Never translate multiple sentences concatenated together; if batching is unavoidable, verify "returned segments == requested segments", otherwise retranslate the whole batch item by item
2. Deduplicate before translating
3. Write results to a JSON cache separated by direction to support resumable runs
4. Never translate variable-name columns literally — use the dictionary (bidirectional reuse)
5. Only write copies into a new directory; never modify the original files
6. Excel I/O relies only on the standard library; no third-party dependencies
7. Target-language sanity check: en2zh must contain Chinese, zh2en must not; suspicious output is blanked
8. `MANUAL` always overrides a stale cache — fixing a term and re-running takes effect immediately

### Source

Compiled from the CENTER-TBI data application and variable-dictionary compilation project (2026-12). The medical roots and abbreviations in the dictionary were verified item by item against the project's 2,930 variables.
