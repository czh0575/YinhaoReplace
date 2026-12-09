# -*- coding: utf-8 -*-
"""
命令行入口。

用法示例：
    python -m quote_font_fixer.cli 文档.docx
    python -m quote_font_fixer.cli 文档.docx -o 输出.docx
    python -m quote_font_fixer.cli 文档.docx --unify 仿宋
    python -m quote_font_fixer.cli 文档目录/ --out-dir 修复结果/
"""

from __future__ import annotations

import argparse
import os
import sys
from typing import List

from .core import FixOptions, FixReport
from .docx_io import fix_docx

DOCX_EXT = (".docx",)


def collect_files(paths: List[str]) -> List[str]:
    """展开输入路径，收集所有 .docx 文件。"""
    out: List[str] = []
    for p in paths:
        if os.path.isdir(p):
            for root, _dirs, files in os.walk(p):
                for f in sorted(files):
                    if f.lower().endswith(DOCX_EXT):
                        out.append(os.path.join(root, f))
        elif os.path.isfile(p):
            if p.lower().endswith(DOCX_EXT):
                out.append(p)
            else:
                print("跳过非 docx 文件：%s" % p)
        else:
            print("路径不存在：%s" % p)
    return out


def main(argv: List[str] = None) -> int:
    parser = argparse.ArgumentParser(
        prog="quote_font_fixer",
        description="修复 Word 文档中的中文引号字体（把窄的西文引号换成正文字体的引号）",
    )
    parser.add_argument("inputs", nargs="+", help="待处理的 .docx 文件或目录")
    parser.add_argument("-o", "--output", help="输出文件（单文件模式）")
    parser.add_argument("--out-dir", help="输出目录（批量模式）")
    parser.add_argument("--unify", metavar="FONT",
                        help="统一使用指定字体处理所有引号，如 --unify 仿宋")
    parser.add_argument("--strategy", choices=["auto", "unify", "para"], default=None,
                        help="字体策略：auto=按引号内文字(默认)，unify=统一字体，para=段落正文字体")
    parser.add_argument("--no-single", action="store_true", help="不处理单引号 ‘’")
    parser.add_argument("--straight", action="store_true", help="同时处理半角直引号 \" '")
    parser.add_argument("--keep-format", action="store_true",
                        help="引号 run 不保留原字号/颜色等格式（默认保留）")
    parser.add_argument("--inplace", action="store_true", help="原地覆盖原文件")
    parser.add_argument("-q", "--quiet", action="store_true", help="仅输出结果摘要")
    args = parser.parse_args(argv)

    if args.unify and args.strategy and args.strategy != "unify":
        print("错误：--unify 已隐含 unify 策略，--strategy 参数冲突", file=sys.stderr)
        return 2

    strategy = args.strategy or ("unify" if args.unify else "auto")
    options = FixOptions(
        strategy=strategy,
        unified_font=args.unify or "宋体",
        handle_single_quotes=not args.no_single,
        handle_straight_quotes=args.straight,
        preserve_other_format=not args.keep_format,
    )

    files = collect_files(args.inputs)
    if not files:
        print("没有找到可处理的 .docx 文件", file=sys.stderr)
        return 1

    total = FixReport()
    failed = 0

    for src in files:
        try:
            if args.inplace:
                dst = src
            elif args.output and len(files) == 1:
                dst = args.output
            elif args.out_dir:
                os.makedirs(args.out_dir, exist_ok=True)
                base = os.path.splitext(os.path.basename(src))[0]
                dst = os.path.join(args.out_dir, base + "_fixed.docx")
            else:
                base, ext = os.path.splitext(src)
                dst = base + "_fixed" + ext

            report, dst = fix_docx(src, dst, options)
            total.merge(report)

            if not args.quiet:
                print("=" * 60)
                print("文件：%s" % src)
                print("输出：%s" % dst)
                print(report.summary())
            else:
                print("%s -> %s（引号 %d，修复 %d）"
                      % (os.path.basename(src), os.path.basename(dst),
                         report.total_quotes, report.fixed_quotes))
        except Exception as exc:
            failed += 1
            print("处理失败：%s —— %s" % (src, exc), file=sys.stderr)

    print("-" * 60)
    print("汇总：共处理 %d 个文件，检测引号 %d 个，修复 %d 个，失败 %d 个"
          % (len(files), total.total_quotes, total.fixed_quotes, failed))
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
