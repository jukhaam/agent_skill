# Changelog

## 2.0.0 (2026-12-06)

- skill 与目录更名为 `sheet-bilingual-translate`，明确支持 CSV / Excel 与中英互译
- 新增 `--direction en2zh|zh2en`，默认英译中；目标列改为 `_中文` / `_英文`
- Excel（`.xlsx` / `.xlsm`）读写改用标准库 `zipfile` + `ElementTree`，零第三方依赖
- 新增 `--sheet`（名称或 1-based 序号，支持 `all` 逐工作表输出）
- 缓存按方向分文件；`MANUAL` 词典改为无条件覆盖旧缓存
- 中译英兜底正则限定当前原文，避免抓到同页其他词条
- 新增目标语言校验，可疑译文置空并计入空值统计
- CSV 编码按 utf-8-sig → gb18030 → utf-8 自动回退；额外列不再丢弃
- 同名输入文件不会互相覆盖输出；变量名词典未命中项导出为清单
- Excel 含公式/合并单元格时给出明确警告
- 新增离线自检 `scripts/selftest.py`、MIT `LICENSE`

## 1.0.0 (2026-12-05)

- 初始版本：CENTER-TBI 2930 变量字典英译中实战流程
- 逐条并发翻译、去重、缓存续跑、医学词根词典、随机抽检
