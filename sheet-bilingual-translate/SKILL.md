---
name: sheet-bilingual-translate
description: 批量将 CSV / Excel（.xlsx/.xlsm）表格中的字段名与描述列做中英互译——英译中或中译英，在原列旁紧邻插入译文列、其余列顺次后移，并生成可中断续跑的译文缓存。适用于"把表格的 Name/Label 翻译成中文""Excel 变量名和标签中英互译""生成中英对照表""给表格加中文/英文列"，以及 "translate this CSV/Excel to Chinese" "translate this sheet from Chinese to English" "add Chinese/English columns beside each column" "bilingual CN-EN table" 等中英文指令，或任何大规模表格中英互译任务。内置有道逐条并发翻译、脑科学词根词典、缩写人工映射、目标语言校验与质量抽检，避免批量拼接造成的译文错位。
---

# 表格批量中英互译（CSV / Excel）

将整表字段名与描述列在中英文之间互译，译文列紧贴原列插入，其余列顺次后移，原文件保持只读。

## 何时使用

- 把一张或多张表格（`.csv` / `.xlsx` / `.xlsm`）的 `Name`、`Label` 等列批量中英互译
- 需要"原列 + 紧邻译文列 + 其余列后移"的对照格式，且不能改动原文件
- 数据量大（几百至几千行），既要快也要准

仅翻译个别词句时直接用通用能力，无需启动本 skill。

## 铁律（违反任意一条都可能翻车）

1. **逐条翻译，绝不拼接。** 用 `||` 等把多句拼成一条请求，通道会合并或截断相邻句子，导致译文整体错位；错位后每句仍通顺，肉眼极难发现。确需批量时必须校验"返回段数 == 请求段数"，否则整批逐条重译。
2. **先去重再翻译。** 只翻唯一文本再映射回原行，重复内容不重复请求。
3. **译文写入 JSON 缓存**（键=原文，值=译文），按方向分文件（`en2zh` / `zh2en` 不混用），支持中断续跑、只翻新增文本。
4. **变量名（Name）列不直译。** 用"前缀词典 + 驼峰词根词典"规则化拼装；中译英反向复用同一词典；缩写保留通用写法（GCS/GOSE/GUPI/AIS/NIfTI/ISS 等）。机翻会把 `Inj`（损伤）译成"注射"、把 `ISS` 译成"国际空间站"。
5. **只在新目录生成复制件，绝不改动原文件。**
6. **Excel 读写仅用标准库**（`zipfile` + `ElementTree`），不依赖 openpyxl/pandas；`.xls` 请先另存为 `.xlsx`；公式与合并单元格不保留，脚本会警告。
7. **目标语言必校验。** 英译中须含中文、中译英不得残留中文；可疑译文置空，交 `MANUAL` 词典补齐，不带病交付。
8. **人工词典优先级最高。** `MANUAL` 无条件覆盖缓存旧译，补词后重跑即生效。

详细机理与通道对比见 `references/pitfalls.md`。

## 标准流程

### 第 1 步：确认输入、方向与列
- 输入表格路径（可多个）。CSV 编码按 utf-8-sig → gb18030 → utf-8 自动回退。
- 方向：`en2zh`（英译中，默认）或 `zh2en`（中译英）。
- 多工作表用 `--sheet`（名称或 1-based 序号）指定，`--sheet all` 逐表输出；默认只读第一个。
- 列名默认 `Name` / `Label`，不同则用 `--name-col` / `--label-col` 指定。
- 输出目录建议 `项目名_中英对照_日期`。

### 第 2 步：准备词典（变量名列强烈建议）
- 复制 `assets/dict_template.json` 到工作目录，按需增删词条。
- 结构：`{"PREFIX": {...}, "ROOT": {...}, "MANUAL": {...}}`
  - `PREFIX`：协议/表名前缀，如 `Subject → 受试者`
  - `ROOT`：驼峰词根（小写键），如 `inj → 损伤`
  - `MANUAL`：整词人工映射，优先级最高，用于缩写与易错词
- 模板内置 1600+ 脑科学词根与常见缩写；中译英自动反向复用，无需另做英文词典。

### 第 3 步：运行脚本
```bash
python <skill>/scripts/translate_table.py \
  --input "输入表.csv" --input "输入表.xlsx" \
  --outdir "输出目录" --direction en2zh \
  --dict "词典.json" --workers 8 --qc 15
```
- `--direction zh2en` 切换中译英，缓存自动分文件；`--sheet all` 逐工作表单独输出。
- 脚本流程：去重 → 8 路并发逐条翻译 → 失败重试 → 目标语言校验 → 缓存落盘 → 生成对照表 → 空值统计 + 随机抽检。
- 首次 2700 条约 3–4 分钟；中断后重跑同一命令自动跳过已翻文本。
- 输出 `原名_中英对照.csv` / `.xlsx`，在 `Name` / `Label` 后插入 `Name_中文` / `Label_中文`（或 `_英文`），其余列后移。
- 词典未命中的变量名写入 `未命中词典_<方向>.txt`，照着补词根即可。
- 有空值就把对应术语加入 `MANUAL` 重跑（无条件覆盖旧缓存）。

### 第 4 步：质量校验（必做）
- 看脚本输出的随机抽检，确认中英对应。
- 定点查易错词（ISS、GCS、GOSE、Inj、consent 等）。
- 空值数应为 0，不为 0 就补词典。
- 只做抽检 + 定点，不做全量肉眼核对。

### 第 5 步：交付
- 用 present_files 展示生成的对照表。
- 说明哪些词走了人工词典、哪些保留国际缩写，以及所用翻译方向。

## 资源

- `scripts/translate_table.py`：主脚本（CSV/Excel 读写 + 去重/并发/缓存/词典/校验一体）
- `assets/dict_template.json`：可复用脑科学词根词典（PREFIX/ROOT/MANUAL，双向复用）
- `references/pitfalls.md`：通道对比、错位机理、额度限制、Excel 注意事项等实战经验
- `scripts/selftest.py`：离线自检（不联网、不改包内文件），改完脚本先跑 `python scripts/selftest.py`
