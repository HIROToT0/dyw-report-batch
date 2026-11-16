# -*- coding: utf-8 -*-
"""把合并册打包成"可直接拖到微信/企微聊天窗口"的形式。

背景(2026-11-16): 合并册 PDF 在对话里被渲染成预览视图, 拖不出来。
所以额外产出三种形态, 主公挑能拖的:
  1) 分册  —— 按书签数对半分, 每册约 8MB, 单独文件最好发
  2) ZIP   —— 册子 + 下载清单 + 验收表 打成一包
  3) 清单  —— 每册的编号范围, 方便对方核对收到的是哪一段

默认不拆分(parts=1), 只把合并册本身整理到输出目录并附一份分册清单,
让主公在对话里直接以【单个文件卡片】形式拿��, 方便拖到微信。
需要分册时显式加 --parts N。

用法:
    python pack_for_send.py --pdf <合并册.pdf> --outdir <输出目录>            # 单册
    python pack_for_send.py --pdf <合并册.pdf> --outdir <输出目录> --parts 2  # 分册
"""
import argparse
import csv
import os
import zipfile
import shutil

from pypdf import PdfReader, PdfWriter


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", required=True, help="合并册 PDF 路径")
    ap.add_argument("--outdir", default="outputs", help="输出目录")
    ap.add_argument("--parts", type=int, default=1,
                    help="分成几册(默认1=不拆, 主公要求就一个PDF方便)")
    ap.add_argument("--zip", dest="make_zip", action="store_true", help="同时打 ZIP 包")
    ap.add_argument("--extra", default="", help="ZIP 里额外附带的文件(逗号分隔)")
    ap.add_argument("--zip-full", action="store_true",
                    help="ZIP 里也放完整册(体积翻倍, 对方可自行合成一册)")
    a = ap.parse_args()

    if not os.path.exists(a.pdf):
        print("文件不存在: %s" % a.pdf)
        return 1
    os.makedirs(a.outdir, exist_ok=True)
    base = os.path.splitext(os.path.basename(a.pdf))[0]
    stem = base.replace("_合并_", "_合并_").replace("_合并", "_合并")

    r = PdfReader(a.pdf)
    starts = sorted(r.get_destination_page_number(x) for x in r.outline)
    titles = {r.get_destination_page_number(x): x['/Title'] for x in r.outline}
    if not starts:
        print("这个 PDF 没有书签, 无法按份切分")
        return 1

    # 按份数均分(每份是一段连续页, 不切断任何一份报告)
    n = max(1, a.parts)
    per = (len(starts) + n - 1) // n
    groups = [starts[i:i + per] for i in range(0, len(starts), per)]

    parts = []
    if len(groups) == 1 and a.parts <= 1:
        # 不拆分: 直接把原册放进输出目录, 保持"就一个文件"
        dst = os.path.join(a.outdir, os.path.basename(a.pdf))
        if os.path.abspath(dst) != os.path.abspath(a.pdf):
            shutil.copyfile(a.pdf, dst)
        parts = [(dst, len(groups), starts[0] + 1,
                  starts[-1] + (len(r.pages) - starts[-1]))]
        print("单册: %s  %.2f MB" % (os.path.basename(dst),
                                    os.path.getsize(dst) / 1048576))
        groups = []
    for i, g in enumerate(groups, 1):
        p0 = g[0]
        p1 = min(g[-1] + 1, len(r.pages))
        w = PdfWriter()
        for p in range(p0, p1):
            w.add_page(r.pages[p])
        for sp in g:
            w.add_outline_item(titles[sp], sp - p0)
        fp = os.path.join(a.outdir, "%s_第%d册.pdf" % (base, i))
        w.write(fp)
        parts.append((fp, len(g), p0 + 1, p1))
        print("第%d册: %d份  第%d-%d页  %.1f MB  %s" % (
            i, len(g), p0 + 1, p1,
            os.path.getsize(fp) / 1048576, os.path.basename(fp)))

    # 册子清单: 让对方能核对收到的是哪一段
    cl = os.path.join(a.outdir, "%s_分册清单.csv" % base)
    with open(cl, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["册序", "文件名", "份数", "起页", "止页", "首个编号", "末个编号", "大小MB"])
        for i, (fp, cnt, p0, p1) in enumerate(parts, 1):
            codes = [titles[sp] for sp in starts if p0 - 1 <= sp < p1]
            w.writerow([i, os.path.basename(fp), cnt, p0, p1,
                        codes[0] if codes else "", codes[-1] if codes else "",
                        round(os.path.getsize(fp) / 1048576, 2)])
    print("分册清单: %s" % cl)

    if a.make_zip:
        zp = os.path.join(a.outdir, "%s_合并包.zip" % base)
        with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
            # 默认只装分册 + 清单: 完整册和分册内容重复, 一起装体积翻倍。
            # 想连完整册一起带(方便对方合成册), 加 --zip-full。
            if a.zip_full:
                z.write(a.pdf, "%s.pdf" % base)
            for fp, _, _, _ in parts:
                z.write(fp, os.path.basename(fp))
            z.write(cl, os.path.basename(cl))
            for extra in [x for x in a.extra.split(",") if x.strip()]:
                if os.path.exists(extra):
                    z.write(extra, os.path.basename(extra))
        print("ZIP: %.2f MB  %s%s" % (
            os.path.getsize(zp) / 1048576, os.path.basename(zp),
            " (含完整册+分册)" if a.zip_full else " (仅分册+清单)"))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
