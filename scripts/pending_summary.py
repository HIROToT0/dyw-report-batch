# -*- coding: utf-8 -*-
"""跨批次汇总"待人工补录"清单。

背景(2026-11-27): 连续三批都出现委托单字段缺失导致编不了的报告
(试验日期/方量/累计养护温度), 都是**只读字段**, 脚本侧补不进去。
攒多了要一次性转给业务系统, 所以做跨批次汇总。

汇总来源:
  1) docs/待人工确认_*.csv / docs/待人工补录_*.csv   (历次手工生成的工单)
  2) docs/预检清单.csv  里的"缺数据待补"/"状态未就绪" 分类

输出: docs/待人工补录_汇总.csv
     同一个报告编号只留一行, 并标出是否已解决(系统里已 downloadFlag=1 或已编完)

用法:
    python pending_summary.py                # 汇总 docs/ 下所有工单
    python pending_summary.py --csv a.csv,b.csv
"""
import csv
import glob
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

DOCS = os.path.join(os.getcwd(), "docs")
OUT = os.path.join(DOCS, "待人工补录_汇总.csv")
KEYS = ["报告编号", "委托单号", "报告状态", "问题", "影响", "需谁处理",
        "补齐后重跑命令", "来源文件"]


def norm(row):
    """把不同批次工单的字段名统一。"""
    out = {}
    for k, v in row.items():
        kk = (k or "").strip()
        if kk in ("报告编号", "编号"):
            out["报告编号"] = (v or "").strip()
        elif kk in ("委托单号", "orderNo"):
            out["委托单号"] = (v or "").strip()
        elif kk in ("报告状态", "状态"):
            out["报告状态"] = (v or "").strip()
        elif kk in ("问题", "说明"):
            out["问题"] = (v or "").strip()
        elif kk in ("影响",):
            out["影响"] = (v or "").strip()
        elif kk in ("需谁处理", "处理建议"):
            out["需谁处理"] = (v or "").strip()
        elif "重跑命令" in kk:
            out["补齐后重跑命令"] = (v or "").strip()
    return out


def collect():
    rows, seen = [], {}
    files = sorted(glob.glob(os.path.join(DOCS, "待人工确认_*.csv")) +
                   glob.glob(os.path.join(DOCS, "待人工补录_*.csv")))
    for f in files:
        try:
            with open(f, encoding="utf-8-sig", newline="") as fh:
                for r in csv.DictReader(fh):
                    d = norm(r)
                    code = d.get("报告编号", "")
                    if not re.match(r"^DWYHY\d{14}$", code):
                        continue
                    d["来源文件"] = os.path.basename(f)
                    if code in seen:
                        # 已有记录, 只补来源
                        seen[code]["来源文件"] += " + " + d["来源文件"]
                        continue
                    rows.append(d)
                    seen[code] = d
        except Exception as e:
            print("读取失败 %s: %s" % (f, e))
    return rows


def mark_state(rows):
    """回系统查当前状态: 已上传(人工补过了)/待编制(还没补)。"""
    try:
        from dyw_client import DywClient
    except ImportError:
        return
    try:
        c = DywClient()
        c.login()
    except Exception as e:
        print("登录失败, 跳过状态回查: %s" % e)
        return
    for r in rows:
        code = r["报告编号"]
        try:
            j = c.post("/ptcompile/getReportInfo.do",
                       data={"reportCode": code, "reportId": "551"}).json()
            d = j.get("data") or {}
            oi = d.get("orderInfo") or {}
            flag = d.get("downloadFlag")
            st = oi.get("reportStatus") or ""
            if flag == "1":
                r["当前状态"] = "已上传(可能已补)"
            elif st == "IN":
                r["当前状态"] = "状态未就绪(IN)"
            else:
                r["当前状态"] = "待编制(%s)" % (st or "?")
            if not r.get("委托单号"):
                r["委托单号"] = oi.get("orderNo") or ""
        except Exception as e:
            r["当前状态"] = "查询失败:%s" % repr(e)[:40]


def main():
    rows = collect()
    if not rows:
        print("没有找到待人工补录的记录")
        return 0
    mark_state(rows)
    fields = KEYS + ["当前状态"]
    os.makedirs(DOCS, exist_ok=True)
    with open(OUT, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    print("汇总 %d 份 -> %s" % (len(rows), OUT))
    print()
    for r in rows:
        print("  %-20s %-20s %s" % (r["报告编号"], r.get("当前状态", ""),
                                    (r.get("问题") or "")[:46]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
