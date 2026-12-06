# sheet-bilingual-translate

**表格中英互译：快速、准确、可续跑。数千行数分钟完成，且不会出现"译错却难以察觉"的问题。**

Batch CN↔EN translation for spreadsheets — **fast, accurate, resumable**. Thousands of rows in minutes, without the silent errors ordinary machine translation leaves behind.

处理数千行表格时，普通机翻脚本的主要风险不是速度，而是**译错却难以发现**：多句拼接翻译会导致译文整体错位，而每句读起来仍然通顺；变量名直译则会产生明显错误，例如 `Inj`（损伤）被译为"注射"、`ISS`（损伤严重度评分）被译为"国际空间站"。本 skill 针对上述问题设计：

- **快速**：8 路并发 + 先去重 + 变量名本地词典 + 缓存续跑，只翻译新增文本；2930 行实测 3–4 分钟（见"为什么快？"）
- **准确**：逐条翻译，不拼接，从根本上避免译文错位
- **规则化译名**：1600+ 医学词根 + 27 个表前缀，变量名不依赖机翻
- **缩写人工映射**：GCS / GOSE / GUPI / AIS / NIfTI / ISS 等保留通用写法
- **目标语言校验 + 随机抽检**：英译中必含中文，中译英不得残留中文；可疑译文置空
- **零第三方依赖**：纯 Python 标准库读写 CSV / Excel，无需 pip install

输入 `.csv` / `.xlsx` / `.xlsm`，支持 `en2zh`（英译中，默认）与 `zh2en`（中译英）双向；译文列**紧贴原列插入**，其余列顺次后移。

Supports `.csv` / `.xlsx` / `.xlsm` in both directions (`en2zh` default, `zh2en` optional); translated columns are inserted **immediately next to** their source.

[中文](#中文文档) · [English](#english)

<a id="chinese"></a>

## 中文文档

### 设计要点

大规模表格翻译的主要风险不是速度，而是**译文错位且难以察觉**：用 `||` 拼接多句再翻译，通道可能合并或截断相邻句子，造成整体错位；错位后每句仍通顺，肉眼几乎无法发现。变量名直译同样容易出错，如 `Inj` → "注射"、`ISS` → "国际空间站"。

本 skill 的处理方式：

1. 逐条翻译 + 8 路并发（约 2700 条 3–4 分钟），不拼接
2. 先去重，唯一文本只翻译一次
3. 缓存按方向分文件落盘，支持中断续跑；需求变更时只翻译新增文本
4. 变量名采用词典规则化翻译（前缀 + 驼峰词根 + 人工缩写映射；中译英反向复用）
5. 随机抽检 + 定点检查易错词
6. Excel 读写仅用标准库，不依赖 openpyxl / pandas
7. 目标语言校验：英译中必须含中文，中译英不得残留中文；可疑译文置空
8. `MANUAL` 优先级最高，补词后重跑即覆盖旧缓存

### 为什么快？

核心是三点：减少工作量、并行执行、避免重复。

1. **8 路并发**：同时发送 8 个请求，吞吐接近 8 倍；实测 2700 条约 3–4 分钟。
2. **先去重**：重复语句或标签只请求一次，结果直接复用。
3. **磁盘缓存**：已翻译文本写入 JSON 缓存，二次运行零请求；中断可续跑，变更只重译变化项。

### 目录结构

```
sheet-bilingual-translate/
├── SKILL.md                    # skill 定义（触发条件、铁律、标准流程）
├── README.md                   # 本文件（中英双语）
├── CHANGELOG.md                # 版本记录
├── LICENSE                     # MIT 许可
├── scripts/
│   ├── translate_table.py      # 主脚本：CSV/Excel 读写 + 去重/并发/缓存/词典/校验
│   └── selftest.py             # 离线自检（不联网、不改包内文件）
├── assets/
│   └── dict_template.json      # 可复用词典：27 前缀 + 1600+ 脑科学词根 + 人工术语
└── references/
    └── pitfalls.md             # 优化记录：通道对比、错位机理、额度限制
```

### 安装

#### 作为 WorkBuddy skill 使用（推荐）

将整个 `sheet-bilingual-translate/` 目录复制到：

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

中译英只需将方向换成 `zh2en`，缓存自动分开：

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

补充说明：CSV 编码按 utf-8-sig → gb18030 → utf-8 自动回退；额外列保留；同名输入不会互相覆盖。Excel 含公式或合并单元格时会给出警告，输出按值写出，**不保留公式、样式或合并单元格**，所有单元格按文本写入以避免编号丢失前导零。词典未命中的变量名词根写入 `未命中词典_<方向>.txt`。修改脚本后运行 `python scripts/selftest.py` 做离线自检。

### 词典格式

`assets/dict_template.json` 结构：

```json
{
  "PREFIX": { "Subject": "受试者", "Imaging": "影像" },
  "ROOT":   { "age": "年龄", "inj": "损伤" },
  "MANUAL": { "Brain Injury ISS": "脑损伤严重度评分", "GCS": "GCS" }
}
```

- `PREFIX`：表名 / 协议前缀
- `ROOT`：驼峰词根（小写键）
- `MANUAL`：整词人工映射，优先级最高，用于缩写和易错词
- 中译英时脚本自动反向复用这份词典（词根转为驼峰，缩写保留 `MANUAL` 写法），无需另做英文词典

换领域时复制一份模板，按实际变量补全词条即可。

### 铁律

1. 绝不将多句拼接翻译；若必须批量，校验"返回段数 == 请求段数"，否则整批逐条重译
2. 先去重再翻译
3. 结果写入缓存 JSON，按方向分文件，支持中断续跑
4. 变量名列不直译，使用词典（双向复用）
5. 只生成复制件到新目录，绝不改动原文件
6. Excel 读写只用标准库，不引入第三方依赖
7. 目标语言校验：英译中必须含中文，中译英不得残留中文，可疑译文置空
8. `MANUAL` 无条件覆盖旧缓存，补词后重跑即刻生效

<a id="english"></a>

## English

### Design rationale

The main risk in large-scale table translation is not speed — it is **being wrong without noticing**. Concatenating multiple sentences with `||` before translating can cause the channel to merge or truncate adjacent sentences, shifting the entire translation out of alignment; every sentence still reads fluently, so the error is nearly invisible. Literal translation of variable names is similarly error-prone: `Inj` (injury) becomes "注射" (injection), and `ISS` (Injury Severity Score) becomes "国际空间站" (International Space Station).

How this skill handles it:

1. Translate one item at a time with 8-way concurrency (~2,700 items in 3–4 minutes); never concatenate
2. Deduplicate first; each unique string is translated only once
3. Persist a translation cache per direction (resume after interruption; only new strings are translated when requirements change)
4. Translate variable names rule-based with a dictionary (prefix + CamelCase roots + manual abbreviation mapping; the same dictionary is reused in reverse for zh2en)
5. Random sampling + targeted checks of error-prone terms
6. Excel I/O uses only the standard library — no openpyxl / pandas
7. Target-language sanity check: en2zh output must contain Chinese, zh2en must not; suspicious output is blanked
8. `MANUAL` always wins — entries added to `MANUAL` override stale cached translations on the next run

### Why so fast?

Three principles: do less, do it in parallel, and never do it twice.

1. **8-way concurrency**: 8 requests at once, close to 8× throughput; measured ~2,700 items in 3–4 minutes.
2. **Deduplicate first**: repeated labels issue a single request and duplicate results are reused directly.
3. **On-disk cache**: translated strings are saved to a JSON cache; the next run reads them with zero requests. Resume after interruption; only changed items are re-translated.

### Directory structure

```
sheet-bilingual-translate/
├── SKILL.md                    # Skill definition (triggers, hard rules, workflow)
├── README.md                   # This file (bilingual)
├── CHANGELOG.md                # Version history
├── LICENSE                     # MIT license
├── scripts/
│   ├── translate_table.py      # Main script: CSV/Excel I/O + dedupe / concurrency / cache / dictionary / QC
│   └── selftest.py             # Offline self-check (no network, no changes to package files)
├── assets/
│   └── dict_template.json      # Reusable bilingual dictionary: 27 prefixes + 1,600+ neuroscience roots + manual terms
└── references/
    └── pitfalls.md             # Optimization notes: channel comparison, misalignment mechanism, rate limits
```

### Installation

#### As a WorkBuddy skill (recommended)

Copy the whole `sheet-bilingual-translate/` directory into:

```
~/.workbuddy/skills/
```

In the next conversation, simply say something like "translate the Name and Label columns of this Excel sheet between Chinese and English" and the skill triggers automatically.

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

For Chinese→English, switch `--direction zh2en`; the cache file is separated automatically:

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

Extra behavior: CSV encoding falls back utf-8-sig → gb18030 → utf-8; extra columns are kept; same-named inputs never overwrite each other. Excel files containing formulas or merged cells trigger a warning — output is value-based and **does not preserve formulas, styles, or merged cells**, and all cells are written as text to avoid losing leading zeros in IDs. Unmatched variable-name roots are written to `未命中词典_<direction>.txt`. After changing the script, run `python scripts/selftest.py` for an offline check.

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
