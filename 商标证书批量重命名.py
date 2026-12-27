#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
商标注册证 PDF 批量重命名工具（macOS 版，零第三方依赖）

功能：
    读取每个 PDF 首页右上角的“第XXXXXXXX号”，把文件重命名为
    “第XXXXXXXX号商标证书.pdf”。

用法：
    python3 商标证书批量重命名.py <文件夹>            # 仅预览，不改动文件
    python3 商标证书批量重命名.py <文件夹> --apply    # 确认后真正执行改名

示例：
    python3 商标证书批量重命名.py ~/Downloads/商标证书
    python3 商标证书批量重命名.py ~/Downloads/商标证书 --apply
    python3 商标证书批量重命名.py ~/Downloads/商标证书 --apply --template "{number}商标证书"
    python3 商标证书批量重命名.py ~/Downloads/商标证书 -r --on-conflict suffix

说明：
    1. 优先读取 PDF 自身文字层及其坐标（不依赖 OCR，准确率高）。
    2. 若 PDF 无文字层（扫描件 / 图片型），自动调用 macOS 自带的 Vision 做中文 OCR。
    3. 默认只预览；加 --apply 才改名。执行时默认生成一份 CSV 留痕记录。
    4. 仅支持 macOS（依赖系统自带的 PDFKit / Vision，无需 pip install）。
"""
from __future__ import annotations

import argparse
import csv
import datetime as _dt
import json
import os
import re
import subprocess
import sys
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

DEFAULT_TEMPLATE = "第{number}号商标证书"
DEFAULT_SUFFIX = ".pdf"

# 由 Python 写入临时文件后交给 osascript 执行的 JXA 脚本：
# extract 模式：返回首页宽高、全文、逐字符坐标
# ocr 模式：用 Vision 对首页做文字识别，返回文字块及归一化坐标
JXA_HELPER = r"""
ObjC.import('Foundation');
ObjC.import('PDFKit');
ObjC.import('AppKit');
ObjC.import('Vision');

function ocrFirstPage(page) {
  try {
    var img = page.thumbnailOfSizeForBox($.NSMakeSize(1240, 1754), 0);
    if (!img || img.isNil()) return {ok: false, error: 'PDF 页面渲染失败'};
    var rep = $.NSBitmapImageRep.imageRepWithData(img.TIFFRepresentation);
    var cg = rep.CGImage;
    var handler = $.VNImageRequestHandler.alloc.initWithCGImageOptions(cg, $());
    var req = $.VNRecognizeTextRequest.alloc.init;
    req.recognitionLevel = 0;
    req.recognitionLanguages = $.NSArray.arrayWithArray(['zh-Hans', 'en-US']);
    req.usesLanguageCorrection = true;
    var ok = handler.performRequestsError($.NSArray.arrayWithObject(req), null);
    if (!ok) return {ok: false, error: 'Vision OCR 执行失败'};
    var res = req.results;
    var lines = [];
    for (var i = 0; i < res.count; i++) {
      var obs = res.objectAtIndex(i);
      var cand = obs.topCandidates(1);
      if (!cand || cand.count === 0) continue;
      var str = ObjC.unwrap(cand.objectAtIndex(0).string);
      var bb = obs.boundingBox;
      lines.push([str, Number(bb.origin.x), Number(bb.origin.y),
                  Number(bb.size.width), Number(bb.size.height)]);
    }
    return {ok: true, lines: lines};
  } catch (e) {
    return {ok: false, error: String(e)};
  }
}

function run(argv) {
  var mode = argv[0];
  var paths = Array.prototype.slice.call(argv, 1);
  var out = [];
  for (var k = 0; k < paths.length; k++) {
    var p = paths[k];
    var res = {path: p, ok: false};
    try {
      var doc = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(p));
      if (!doc || doc.isNil()) {
        res.error = 'PDF 无法打开或已损坏';
        out.push(res);
        continue;
      }
      res.pages = Number(doc.pageCount);
      if (doc.pageCount < 1) {
        res.error = 'PDF 没有页面';
        out.push(res);
        continue;
      }
      var page = doc.pageAtIndex(0);
      if (mode === 'extract') {
        var box = page.boundsForBox(0);
        res.width = Number(box.size.width);
        res.height = Number(box.size.height);
        var s = page.string;
        if (s && !s.isNil()) {
          var js = ObjC.unwrap(s);
          res.text = js;
          // 按“右上角”矩形直接取该区域文字（PDFKit 会返回“第 号 12345678”这类顺序，交给 Python 兼容解析）
          var sel = page.selectionForRect($.NSMakeRect(
            res.width * 0.45, res.height * 0.72, res.width * 0.53, res.height * 0.25));
          if (sel && !sel.isNil()) {
            var rt = sel.string;
            if (rt && !rt.isNil()) res.regionText = ObjC.unwrap(rt);
          }
          var chars = [];
          var n = Number(page.numberOfCharacters);
          var len = Math.min(n, js.length);
          for (var i = 0; i < len; i++) {
            var ch = js.charAt(i);
            if (ch === '\n' || ch === '\r') continue;
            var b = page.characterBoundsAtIndex(i);
            chars.push([ch, Number(b.origin.x), Number(b.origin.y),
                        Number(b.size.width), Number(b.size.height)]);
          }
          res.chars = chars;
        }
        res.ok = true;
      } else if (mode === 'ocr') {
        var r = ocrFirstPage(page);
        res.ok = r.ok;
        res.lines = r.lines || [];
        if (!r.ok) res.error = r.error;
      } else {
        res.error = '未知模式: ' + mode;
      }
      out.push(res);
    } catch (e) {
      res.error = String(e);
      out.push(res);
    }
  }
  return JSON.stringify(out);
}
"""

CERT_RE = re.compile(r"第\s*([0-9]{5,15})\s*号")
FULLWIDTH_TRANS = str.maketrans("０１２３４５６７８９", "0123456789")
ILLEGAL_CHARS_RE = re.compile(r'[\\/:*?"<>|\r\n\t]')


@dataclass
class ExtractResult:
    path: str
    ok: bool
    pages: int = 0
    width: float = 0.0
    height: float = 0.0
    text: str = ""
    region_text: str = ""
    chars: list = field(default_factory=list)
    lines: list = field(default_factory=list)
    error: str = ""
    number: str = ""
    method: str = ""
    message: str = ""


def run_helper(helper_path: str, mode: str, paths: list[str]) -> list[dict]:
    """一次性把所有文件路径交给 JXA 助手，返回解析后的 JSON 列表。"""
    if not paths:
        return []
    cmd = ["osascript", "-l", "JavaScript", helper_path, mode, *paths]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0:
        raise RuntimeError(
            "调用系统 PDF 解析组件失败：" + (proc.stderr.strip() or "未知错误")
        )
    raw = proc.stdout.strip()
    if not raw:
        raise RuntimeError("系统 PDF 解析组件没有返回结果")
    # 正常只会输出一行 JSON；若前置混入提示信息，截取 JSON 数组部分
    start = raw.find("[")
    end = raw.rfind("]")
    if start == -1 or end == -1 or end < start:
        raise RuntimeError("系统 PDF 解析组件返回格式异常：" + raw[:200])
    return json.loads(raw[start : end + 1])


def normalize_digits(s: str) -> str:
    return s.translate(FULLWIDTH_TRANS)


def extract_from_region_text(region_text: str) -> tuple[str, str]:
    """解析右上角矩形选区的文字。兼容“第12345678号”“第 号 12345678”等不同输出顺序。"""
    if not region_text or not region_text.strip():
        return "", "右上角未找到文字"
    compact = re.sub(r"\s+", "", normalize_digits(region_text))
    for pattern in (
        r"第(\d{5,15})号",
        r"第号(\d{5,15})",
        r"第(\d{5,15})",
        r"(\d{5,15})号",
    ):
        m = re.search(pattern, compact)
        if m:
            return m.group(1), ""
    # 只要区域内同时出现了“第”“号”，就取其中第一段 5~15 位数字
    if "第" in compact and "号" in compact:
        m = re.search(r"\d{5,15}", compact)
        if m:
            return m.group(0), ""
    return "", "右上角文字中未匹配到“第XX号”"


def extract_from_text_layout(chars: list, width: float, height: float) -> tuple[str, str]:
    """
    从文字层坐标中定位右上角“第XXXX号”。
    返回 (编号, 失败原因)。
    """
    if not chars or width <= 0 or height <= 0:
        return "", "PDF 无文字层"

    # 1) 只保留右上区域的可见字符：横向位于右半边，纵向位于上方 25%
    region = []
    for ch, x, y, w, h in chars:
        if not str(ch).strip():
            continue
        cy = y + max(h, 0.0) / 2.0
        if cy >= height * 0.72 and x >= width * 0.45:
            region.append((str(ch), float(x), float(y), float(w), float(h)))
    if not region:
        return "", "右上角未找到文字"

    # 2) 按纵向坐标分行（容忍“第”“号”与数字之间的轻微基线差）
    region.sort(key=lambda c: -c[2])
    rows: list[list[tuple]] = []
    for item in region:
        placed = False
        for row in rows:
            row_y = sum(c[2] for c in row) / len(row)
            if abs(item[2] - row_y) <= max(8.0, height * 0.012):
                row.append(item)
                placed = True
                break
        if not placed:
            rows.append([item])

    # 3) 每行按横向坐标排序后拼文本，做正则匹配
    for row in rows:
        row.sort(key=lambda c: c[1])
        line = normalize_digits("".join(c[0] for c in row))
        m = CERT_RE.search(re.sub(r"\s+", "", line))
        if m:
            return m.group(1), ""

    return "", "右上角文字中未匹配到“第XX号”"


def extract_from_ocr(lines: list) -> tuple[str, str]:
    """从 OCR 文字块中提取右上角证书编号。lines: [text, x, y, w, h]（归一化坐标）"""
    if not lines:
        return "", "OCR 未识别到文字"

    # 1) 右上角文字块优先：中心点位于右半边且顶部 30%
    top_right = []
    for item in lines:
        try:
            text, x, y, w, h = item[0], float(item[1]), float(item[2]), float(item[3]), float(item[4])
        except (IndexError, TypeError, ValueError):
            continue
        cx, cy = x + w / 2.0, y + h / 2.0
        if cy >= 0.72 and cx >= 0.50:
            top_right.append((str(text), x, y, w, h))
    if top_right:
        top_right.sort(key=lambda c: -c[2])
        rows: list[list[tuple]] = []
        for item in top_right:
            placed = False
            for row in rows:
                row_y = sum(c[2] for c in row) / len(row)
                if abs(item[2] - row_y) <= 0.025:
                    row.append(item)
                    placed = True
                    break
            if not placed:
                rows.append([item])
        for row in rows:
            row.sort(key=lambda c: c[1])
            line = normalize_digits("".join(c[0] for c in row))
            m = CERT_RE.search(re.sub(r"\s+", "", line))
            if m:
                return m.group(1), ""

    # 2) 退而求其次：把全部 OCR 文本按阅读顺序拼起来找“第…号”
    all_text = normalize_digits("\n".join(str(item[0]) for item in lines if item))
    m = CERT_RE.search(all_text)
    if m:
        return m.group(1), ""
    return "", "OCR 文字中未匹配到“第XX号”"


def classify(res: dict) -> ExtractResult:
    """判断一份 PDF 的识别结果（仅文字层部分）。"""
    item = ExtractResult(
        path=res.get("path", ""),
        ok=bool(res.get("ok")),
        pages=int(res.get("pages") or 0),
        width=float(res.get("width") or 0.0),
        height=float(res.get("height") or 0.0),
        text=res.get("text") or "",
        region_text=res.get("regionText") or "",
        chars=res.get("chars") or [],
        lines=res.get("lines") or [],
        error=res.get("error") or "",
    )
    if not item.ok:
        item.message = item.error or "PDF 解析失败"
        return item

    # 优先用右上角选区文字
    number, reason = extract_from_region_text(item.region_text)
    if number:
        item.number = number
        item.method = "文字层"
        item.message = ""
        return item

    # 其次用逐字符坐标重建右上角文字
    number, layout_reason = extract_from_text_layout(item.chars, item.width, item.height)
    if number:
        item.number = number
        item.method = "文字层"
        item.message = ""
        return item

    # 再次：全文正则（个别证书文字顺序规整）
    compact = normalize_digits(re.sub(r"\s+", "", item.text))
    m = CERT_RE.search(compact)
    if m:
        item.number = m.group(1)
        item.method = "文字层-全文"
        item.message = ""
        return item

    item.message = reason or layout_reason
    return item


def extract_all(pdfs: list[Path]) -> list[ExtractResult]:
    """先批量读文字层，识别失败或无文字层的再统一走 OCR。"""
    if not pdfs:
        return []
    helper_fd, helper_path = tempfile.mkstemp(suffix="_tm_cert_helper.js")
    os.close(helper_fd)
    try:
        Path(helper_path).write_text(JXA_HELPER, encoding="utf-8")
        str_paths = [str(p.resolve()) for p in pdfs]
        raw_results = run_helper(helper_path, "extract", str_paths)
        results = [classify(r) for r in raw_results]

        # 文字层未识别出编号的（包括扫描件、文字层乱码等）统一走 OCR 兜底
        need_ocr_idx = [
            i for i, r in enumerate(results)
            if r.ok and not r.number
        ]
        if need_ocr_idx:
            ocr_paths = [str(pdfs[i].resolve()) for i in need_ocr_idx]
            ocr_raw = run_helper(helper_path, "ocr", ocr_paths)
            by_path = {r.get("path"): r for r in ocr_raw}
            for i in need_ocr_idx:
                r = results[i]
                o = by_path.get(str(pdfs[i].resolve()))
                if not o:
                    continue
                if not o.get("ok"):
                    if not r.message:
                        r.message = o.get("error") or "OCR 失败"
                    continue
                number, reason = extract_from_ocr(o.get("lines") or [])
                if number:
                    r.number = number
                    r.method = "OCR"
                    r.error = ""
                    r.message = ""
                else:
                    if not r.message:
                        r.message = reason
        return results
    finally:
        try:
            os.unlink(helper_path)
        except OSError:
            pass


def collect_pdfs(target: Path, recursive: bool) -> list[Path]:
    if target.is_file():
        return [target] if target.suffix.lower() == ".pdf" else []
    files: list[Path] = []
    if recursive:
        for root, dirs, names in os.walk(target):
            dirs[:] = [d for d in dirs if not d.startswith(".")]
            for name in names:
                if name.startswith("."):
                    continue
                p = Path(root) / name
                if p.is_file() and p.suffix.lower() == ".pdf":
                    files.append(p)
    else:
        for p in target.iterdir():
            if p.is_file() and not p.name.startswith(".") and p.suffix.lower() == ".pdf":
                files.append(p)
    return sorted(files, key=lambda p: str(p).lower())


def sanitize_filename(name: str) -> str:
    name = ILLEGAL_CHARS_RE.sub("_", name).strip().rstrip(".")
    return name or "未命名"


def build_target_name(src: Path, number: str, template: str) -> str:
    base = template.format(number=number, raw=f"第{number}号")
    return sanitize_filename(base) + DEFAULT_SUFFIX


def unique_target(target: Path, reserved: set[str]) -> Path:
    """给冲突文件追加 (2)(3)… 后缀（同时避开本批次已预定的文件名）。"""
    stem, suffix = target.stem, target.suffix
    idx = 2
    while True:
        cand = target.with_name(f"{stem}({idx}){suffix}")
        if not cand.exists() and str(cand).casefold() not in reserved:
            return cand
        idx += 1


def write_log(log_path: Path, rows: list[dict]) -> None:
    fieldnames = ["序号", "原文件名", "新文件名", "证书编号", "识别方式", "状态", "说明"]
    log_path.parent.mkdir(parents=True, exist_ok=True)
    with log_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for i, row in enumerate(rows, 1):
            writer.writerow({
                "序号": i,
                "原文件名": row["old"],
                "新文件名": row["new"],
                "证书编号": row["number"],
                "识别方式": row["method"],
                "状态": row["status"],
                "说明": row["note"],
            })


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="按商标注册证 PDF 右上角的“第XX号”批量重命名为“第XX号商标证书.pdf”（macOS，免安装依赖）",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例：\n"
            "  预览（不改名）: python3 商标证书批量重命名.py ./待整理\n"
            "  执行改名      : python3 商标证书批量重命名.py ./待整理 --apply\n"
            "  只要数字+商标证书: python3 商标证书批量重命名.py ./待整理 --apply --template \"{number}商标证书\"\n"
            "  包含子文件夹  : python3 商标证书批量重命名.py ./待整理 -r --apply\n"
        ),
    )
    parser.add_argument("target", help="存放商标证书 PDF 的文件夹（也可直接指定单个 PDF）")
    parser.add_argument("--apply", action="store_true", help="真正执行重命名；不加时仅预览")
    parser.add_argument("-r", "--recursive", action="store_true", help="递归处理子文件夹")
    parser.add_argument(
        "--template",
        default=DEFAULT_TEMPLATE,
        help=f"新文件名模板，可用占位符 {{number}}（纯数字）和 {{raw}}（第X号）。默认：{DEFAULT_TEMPLATE}",
    )
    parser.add_argument(
        "--on-conflict",
        choices=["skip", "suffix"],
        default="skip",
        help="目标文件名已存在时：skip=跳过并记录（默认）；suffix=自动加(2)等后缀",
    )
    parser.add_argument("--log", default="", help="CSV 记录输出路径（默认：当前目录 重命名记录_时间.csv）")
    args = parser.parse_args(argv)

    if sys.platform != "darwin":
        print("❌ 本脚本依赖 macOS 自带的 PDFKit / Vision，请在 macOS 上运行。", file=sys.stderr)
        return 2

    target = Path(args.target).expanduser()
    if not target.exists():
        print(f"❌ 路径不存在：{target}", file=sys.stderr)
        return 2

    pdfs = collect_pdfs(target, args.recursive)
    if not pdfs:
        print("没有找到 PDF 文件。")
        return 0

    # 校验模板占位符
    try:
        args.template.format(number="12345678", raw="第12345678号")
    except (KeyError, IndexError, ValueError) as e:
        print(f"❌ --template 模板有误：{e}（仅支持 {{number}} 和 {{raw}}）", file=sys.stderr)
        return 2

    print(f"扫描目录：{target}")
    print(f"共发现 {len(pdfs)} 个 PDF，正在识别证书编号……\n")
    results = extract_all(pdfs)

    rows: list[dict] = []
    renamed = 0
    skipped = 0
    todo: list[tuple[Path, Path, ExtractResult, dict]] = []
    reserved: set[str] = set()  # 本批次已预定的目标文件名（避免多个文件改成同名互相覆盖）

    for r in results:
        src = Path(r.path)
        if not r.number:
            skipped += 1
            rows.append({
                "old": src.name, "new": "", "number": "", "method": r.method,
                "status": "跳过", "note": r.message or "未识别到证书编号",
            })
            continue

        target_name = build_target_name(src, r.number, args.template)
        dst = src.with_name(target_name)

        if src.name == dst.name:
            skipped += 1
            rows.append({
                "old": src.name, "new": dst.name, "number": r.number, "method": r.method,
                "status": "跳过", "note": "文件名已是目标名称",
            })
            continue

        exists_on_disk = dst.exists() and dst.resolve() != src.resolve()
        reserved_in_batch = str(dst).casefold() in reserved
        if exists_on_disk or reserved_in_batch:
            if args.on_conflict == "skip":
                skipped += 1
                rows.append({
                    "old": src.name, "new": dst.name, "number": r.number, "method": r.method,
                    "status": "跳过",
                    "note": "目标文件已存在（冲突）" if exists_on_disk else "本批次已有其他文件使用该名称（冲突）",
                })
                continue
            dst = unique_target(dst, reserved)

        reserved.add(str(dst).casefold())
        row = {
            "old": src.name, "new": dst.name, "number": r.number, "method": r.method,
            "status": "待重命名" if not args.apply else "待执行", "note": "",
        }
        rows.append(row)
        todo.append((src, dst, r, row))

    if not args.apply:
        # 预览：逐条打印
        for row in rows:
            if row["status"] == "待重命名":
                print(f"✅ {row['old']}\n   → {row['new']}   [{row['number']} · {row['method']}]")
            else:
                print(f"⚠️  跳过：{row['old']}   （{row['note']}）")
        print(f"\n预览完成：可重命名 {len(todo)} 个，跳过 {skipped} 个。")
        print("确认无误后，在命令末尾加 --apply 执行（执行后会生成 CSV 留痕记录）。")
        return 0

    # 执行重命名
    done_pairs: list[tuple[str, str]] = []
    for src, dst, r, row in todo:
        if dst.exists():
            skipped += 1
            row["status"] = "跳过"
            row["note"] = "执行前发现目标文件已存在（冲突）"
            print(f"⚠️  跳过：{src.name} → {dst.name}（目标文件已存在）")
            continue
        try:
            os.rename(src, dst)
            renamed += 1
            row["status"] = "已重命名"
            done_pairs.append((src.name, dst.name))
        except OSError as e:
            skipped += 1
            row["status"] = "失败"
            row["note"] = str(e)
            print(f"❌ 改名失败：{src.name} → {dst.name}  ({e})")

    print(f"\n执行完成：成功 {renamed} 个，跳过/失败 {skipped} 个。")

    # 写留痕记录
    timestamp = _dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = Path(args.log).expanduser() if args.log else Path.cwd() / f"重命名记录_{timestamp}.csv"
    try:
        write_log(log_path, rows)
        print(f"留痕记录已保存：{log_path.resolve()}")
    except OSError as e:
        print(f"⚠️ 记录文件写入失败：{e}", file=sys.stderr)

    # 列出实际成功的名称，方便核对
    if done_pairs:
        print("\n已重命名清单：")
        for old_name, new_name in done_pairs:
            print(f"  {old_name} → {new_name}")

    return 0 if renamed or not todo else 1


if __name__ == "__main__":
    raise SystemExit(main())
