#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
run.py — 法律意見書技能主執行入口

本腳本用以執行 Markdown 轉 DOCX 排版，並依輸出格式，
自動串接並呼叫 docx-to-odt 技能之轉換腳本產出 ODT 檔案。

用法：
  python scripts/run.py <draft.md> [--template <tpl.docx>] [--output <out.docx>] [--format docx|odt|both | --odt]
"""

import sys
import os
import argparse
import shutil
import subprocess
import tempfile

import output_format

XREF_BM_PREFIX = '_Ref9'
NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS_TEXT = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0'

def _norm(t):
    return ''.join(t.split())

def _docx_xref_targets(docx_path):
    """自 DOCX 取出交互參照書籤及其所在段落之文字（依文件順序）。"""
    import zipfile
    from lxml import etree
    with zipfile.ZipFile(docx_path) as z:
        root = etree.fromstring(z.read('word/document.xml'))
    W = '{%s}' % NS_W
    out = []
    for p in root.iter(W + 'p'):
        names = [b.get(W + 'name') for b in p.iter(W + 'bookmarkStart')
                 if (b.get(W + 'name') or '').startswith(XREF_BM_PREFIX)]
        if names:
            text = ''.join(t.text or '' for t in p.iter(W + 't'))
            out.append((names, _norm(text)))
    return out

def restore_xref_bookmarks(docx_path, odt_path):
    """docx-to-odt 轉檔會移除所有書籤，致交互參照失效；依 DOCX 之書籤位置補回 ODT。
    回傳 (補回數, 找不到之書籤清單)。"""
    import zipfile
    from lxml import etree
    targets = _docx_xref_targets(docx_path)
    if not targets:
        return 0, []
    with zipfile.ZipFile(odt_path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    T = '{%s}' % NS_TEXT
    data = dict((i.filename, d) for i, d in items)
    root = etree.fromstring(data['content.xml'])
    paras = [e for e in root.iter(T + 'h', T + 'p')]
    texts = [_norm(''.join(e.itertext())) for e in paras]
    pos, done, missing = 0, 0, []
    for names, text in targets:
        hit = None
        for k in range(pos, len(paras)):
            if texts[k] == text:
                hit = k
                break
        if hit is None:
            missing.extend(names)
            continue
        el = paras[hit]
        pos = hit + 1
        for name in names:
            bs = etree.Element(T + 'bookmark-start')
            bs.set(T + 'name', name)
            bs.tail, el.text = el.text, None
            el.insert(0, bs)
            be = etree.SubElement(el, T + 'bookmark-end')
            be.set(T + 'name', name)
            done += 1
    data['content.xml'] = etree.tostring(root, xml_declaration=True, encoding='UTF-8')
    tmp = odt_path + '.xref.tmp'
    with zipfile.ZipFile(tmp, 'w') as zout:
        for info, _ in items:
            zout.writestr(info, data[info.filename])
    _replace_with_retry(tmp, odt_path)
    return done, missing

def _replace_with_retry(src, dst, tries=20, wait=0.5):
    """Windows 上剛寫好的檔案常被 雲端同步、防毒或索引程式短暫鎖住，取代失敗時稍候重試；
    仍不能改名時，改以覆寫內容方式寫回。"""
    import time, shutil
    last = None
    for _ in range(tries):
        try:
            os.replace(src, dst)
            return
        except PermissionError as e:
            last = e
            try:
                shutil.copyfile(src, dst)
                os.remove(src)
                return
            except PermissionError as e2:
                last = e2
            time.sleep(wait)
    raise last

# 確保 stdout 使用 UTF-8
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

def main():
    parser = argparse.ArgumentParser(description='法律意見書技能執行入口')
    parser.add_argument('draft', help='Markdown 草稿路徑')
    parser.add_argument('--template', help='Word 模板路徑')
    parser.add_argument('--output', help='輸出路徑（ODT 之副檔名自動改為 .odt）')
    group = parser.add_mutually_exclusive_group()
    group.add_argument('--format', dest='fmt', choices=output_format.FORMATS, default=None,
                       help='輸出格式；未指定時依 draft-pleading 的個人設定，未設定則為 docx')
    group.add_argument('--odt', action='store_true', help='同時產出 DOCX 與 ODT（等同 --format both）')
    args = parser.parse_args()

    draft_path = os.path.abspath(args.draft)
    if not os.path.exists(draft_path):
        print(f"[ERROR] 找不到草稿檔案: {draft_path}", file=sys.stderr)
        sys.exit(1)

    # --odt 為既有參數：Word 與 ODT 兩份都留
    fmt = output_format.choose_format('both' if args.odt else args.fmt)

    # 1. 決定輸出路徑；只輸出 ODT 時，Word 檔寫入暫存資料夾，不碰工作目錄原有的 docx
    stem = os.path.splitext(os.path.abspath(args.output) if args.output else draft_path)[0]
    odt_out = stem + ".odt"
    temp_dir = tempfile.mkdtemp(prefix='legal-opinion-')
    try:
        if fmt == 'odt':
            docx_out = os.path.join(temp_dir, os.path.basename(stem) + ".docx")
        elif args.output and not args.output.lower().endswith('.odt'):
            docx_out = os.path.abspath(args.output)
        else:
            docx_out = stem + ".docx"

        # 2. 呼叫 build_opinion.py 進行排版
        script_dir = os.path.dirname(os.path.abspath(__file__))
        builder_script = os.path.join(script_dir, "build_opinion.py")
    
        cmd_build = [sys.executable, builder_script, draft_path, "--output", docx_out]
        if args.template:
            cmd_build.extend(["--template", os.path.abspath(args.template)])
        
        print(f"正在執行 Markdown 轉 DOCX 排版...")
        res = subprocess.run(cmd_build, capture_output=True, text=True, encoding='utf-8')
        if res.returncode != 0:
            print(f"[ERROR] DOCX 產出失敗！", file=sys.stderr)
            print(res.stderr, file=sys.stderr)
            sys.exit(res.returncode)
        
        print(res.stdout.strip())

        # 3. 串接 ODT 轉換，並補回交互參照書籤（docx-to-odt 會移除書籤，須在暫存 Word 刪除前完成）
        missing = []
        if fmt != 'docx':
            def restore(tmp_odt):
                done, lost = restore_xref_bookmarks(docx_out, str(tmp_odt))
                missing.extend(lost)
                if done:
                    print(f"[OK] 交互參照書籤已補回 {done} 個")

            if not output_format.convert_to_odt(docx_out, odt_out, post_process=restore):
                sys.exit(1)
        if missing:
            print(f"[ERROR] 下列交互參照書籤無法補回：{'、'.join(missing)}", file=sys.stderr)
            sys.exit(3)
        if fmt != 'docx':
            print(f"成功產出 ODT 檔: {odt_out}")
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

if __name__ == "__main__":
    main()
