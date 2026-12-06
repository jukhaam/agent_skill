# -*- coding: utf-8 -*-
"""离线自检：不联网、不改动 skill 包内文件。

运行：python scripts/selftest.py
"""
import importlib.util
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
SPEC = importlib.util.spec_from_file_location("translate_table", os.path.join(HERE, "translate_table.py"))
tt = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(tt)


def check(name, condition):
    if not condition:
        raise AssertionError("FAILED: " + name)
    print("PASS:", name)


def main():
    tmp = tempfile.mkdtemp(prefix="sheet_translate_selftest_")

    # 1. CSV 编码自动回退（中文 Windows Excel 导出的 GBK）
    gbk = os.path.join(tmp, "gbk.csv")
    with open(gbk, "w", encoding="gbk", newline="") as f:
        f.write("Name,Label\nInj,损伤严重度\n")
    _, rows = tt.read_csv(gbk)
    check("CSV GBK 编码回退", rows[0]["Label"] == "损伤严重度")

    # 2. CSV 多出来的列不丢
    extra = os.path.join(tmp, "extra.csv")
    with open(extra, "w", encoding="utf-8", newline="") as f:
        f.write("Name,Label\nInj,损伤,备注\n")
    cols2, rows2 = tt.read_csv(extra)
    check("CSV 额外列保留", len(cols2) == 3 and rows2[0][cols2[2]] == "备注")

    # 3. XLSX 写入后读回
    xlsx = os.path.join(tmp, "round.xlsx")
    cols = ["Name", "Label", "Other"]
    rows = [{"Name": "Inj", "Label": "injury severity", "Other": "1"},
            {"Name": "GOSE", "Label": "glasgow outcome scale", "Other": "2"}]
    tt.write_xlsx(xlsx, cols, rows)
    c3, r3 = tt.read_xlsx(xlsx)
    check("XLSX 读写往返", c3 == cols and r3 == rows)
    check("工作表清单", tt.list_sheet_names(xlsx) == ["Sheet1"])
    try:
        tt.read_xlsx(xlsx, 2)
        bad_sheet = False
    except ValueError:
        bad_sheet = True
    check("非法工作表序号报错", bad_sheet)

    # 4. 列插入顺序：原列后紧跟译文列
    src = os.path.join(tmp, "cols.csv")
    with open(src, "w", encoding="utf-8", newline="") as f:
        f.write("Name,Label,Other\nInj,injury severity,1\n")
    cache_path = os.path.join(tmp, "cache.json")
    cache = {"injury severity": "损伤严重度"}
    json.dump(cache, open(cache_path, "w", encoding="utf-8"), ensure_ascii=False)
    outdir = os.path.join(tmp, "out")
    tt.process_table(src, outdir, "en2zh", "Name", "Label", {}, {}, {},
                     cache, cache_path, 1, "youdao", 0)
    outcsv = os.path.join(outdir, "cols_中英对照.csv")
    c4, r4 = tt.read_csv(outcsv)
    check("译文列紧邻原列", c4 == ["Name", "Name_中文", "Label", "Label_中文", "Other"])
    check("译文内容来自缓存", r4[0]["Label_中文"] == "损伤严重度")

    # 5. 人工词典无条件覆盖旧缓存
    c5 = {"损伤严重度": "旧错译"}
    n = tt.apply_manual(c5, {"损伤严重度": "Injury Severity Score"})
    check("MANUAL 覆盖非空缓存", n == 1 and c5["损伤严重度"] == "Injury Severity Score")

    # 6. 目标语言校验
    check("英译中语言校验", tt.valid_translation("损伤严重度", "en2zh", ()))
    check("中译英语言校验", tt.valid_translation("Injury Severity Score", "zh2en", ()))
    check("中译英残留中文被拦截", not tt.valid_translation("损伤严重度", "zh2en", ()))
    check("人工词典纯缩写不误伤", tt.valid_translation("GCS", "en2zh", ("GCS",)))

    # 7. 词典双向复用
    p, r, m = tt.load_dict(os.path.join(os.path.dirname(HERE), "assets", "dict_template.json"))
    check("中译英驼峰变量名",
          tt.translate_name("受试者.损伤日期", {"Subject": "受试者"},
                            {"date": "日期", "inj": "损伤"}, {}, "zh2en") == "Subject.InjDate")
    check("中译英缩写保留",
          tt.translate_name("格拉斯哥昏迷评分", p, r, m, "zh2en") == "GCS")

    # 8. 同名输入不互相覆盖
    d1, d2, out2 = os.path.join(tmp, "d1"), os.path.join(tmp, "d2"), os.path.join(tmp, "out2")
    os.makedirs(d1); os.makedirs(d2)
    for d in (d1, d2):
        with open(os.path.join(d, "variables.csv"), "w", encoding="utf-8", newline="") as f:
            f.write("Name,Label\nInj,injury severity,1\n")
    cache2 = os.path.join(tmp, "cache2.json")
    json.dump({"injury severity": "损伤严重度"}, open(cache2, "w", encoding="utf-8"), ensure_ascii=False)
    sc = os.path.join(HERE, "translate_table.py")
    proc = subprocess.run(
        [sys.executable, sc, "--input", os.path.join(d1, "variables.csv"),
         "--input", os.path.join(d2, "variables.csv"), "--outdir", out2,
         "--cache", cache2, "--qc", "0"],
        capture_output=True, text=True, encoding="utf-8")
    csv_outputs = [f for f in os.listdir(out2) if f.endswith(".csv")]
    check("同名输入均生成", proc.returncode == 0 and len(csv_outputs) == 2)

    print("\n全部自检通过")


if __name__ == "__main__":
    main()
