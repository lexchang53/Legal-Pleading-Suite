#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_outline_docx.py — 通用多層次大綱排版引擎 (v3)

使用 python-docx 載入模板，執行錨點反查、Markdown 解析與動態編號重設，
產出帶有四層中文/阿拉伯數字編號與懸掛縮排的 Word 或 ODT 檔。

v3 更新：
  - 簡化 Markdown 解析，僅支援 Heading 1/2 與四層大綱前綴。
  - Fallback 樣式回歸為 'Normal'。
  - 保留核心的多層次編號 Override 邏輯與論述縮排機制。
"""

import sys
import os
import re
import argparse
import copy
import shutil
import tempfile
import zipfile

import output_format
from docx import Document
from docx.oxml.ns import qn, nsmap as oxml_nsmap
from docx.oxml import OxmlElement
from docx.shared import Twips
from lxml import etree

# 確保 stdout 使用 UTF-8
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

# ==============================================================================
# 常數與規則定義
# ==============================================================================

NSMAP = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

# 錨點預設樣式名稱
ANCHOR_STYLE = '通用_層級1'

# 層級樣式與縮排設定
LEVEL_STYLES = {
    '通用_層級1': 0,
    '通用_層級2': 1,
    '通用_層級3': 2,
    '通用_層級4': 3,
}

BODY_INDENT_MAP = {
    0: 567,   # 一、 下方的論述段落
    1: 850,   # (一) 下方的論述段落
    2: 850,   # 1.   下方的論述段落
    3: 1134,  # (1)  下方的論述段落
}

# Markdown 前綴匹配
LEVEL_PATTERNS = [
    (re.compile(r'^([一二三四五六七八九十百千]+)、\s*(.*)'), '通用_層級1', 0),
    (re.compile(r'^[\(（]([一二三四五六七八九十百千]+)[\)）]\s*(.*)'), '通用_層級2', 1),
    (re.compile(r'^(\d+)\.\s+(.*)'), '通用_層級3', 2),
    (re.compile(r'^\((\d+)\)\s*(.*)'), '通用_層級4', 3),
]

BOLD_PATTERN = re.compile(r'\*\*(.+?)\*\*')

# ==============================================================================
# 區塊資料模型
# ==============================================================================

class Block:
    def __init__(self, style, text, ilvl=None, needs_num=False, raw_text=None, restart=False):
        self.style = style
        self.text = text
        self.ilvl = ilvl               # 0~3
        self.needs_num = needs_num
        self.raw_text = raw_text or text
        self.restart = restart         # 第一層編號是否從「一」重新起算

# ==============================================================================
# 核心排版邏輯
# ==============================================================================

def find_and_remove_anchor(doc):
    """反查錨點樣式對應的編號 ID。"""
    anchor_para = None
    for p in doc.paragraphs:
        if p.style.name == ANCHOR_STYLE:
            anchor_para = p
            break

    if anchor_para is None:
        raise RuntimeError(f"模板中找不到 '{ANCHOR_STYLE}' 樣式的錨點段落")

    # 取得 numId 與 abstractNumId
    pPr = anchor_para._element.get_or_add_pPr()
    num_id = None
    if pPr.numPr is not None and pPr.numPr.numId is not None:
        num_id = pPr.numPr.numId.val
    else:
        # 從樣式鏈反查
        num_id = _trace_num_id_from_style(doc, anchor_para.style)

    abstract_num_id = _get_abstract_num_id(doc, num_id)
    anchor_para._element.getparent().remove(anchor_para._element)
    return num_id, abstract_num_id

def _trace_num_id_from_style(doc, style):
    curr = style
    while curr:
        pPr = curr._element.find('.//w:pPr', NSMAP)
        if pPr is not None:
            numPr = pPr.find('w:numPr', NSMAP)
            if numPr is not None:
                nid = numPr.find('w:numId', NSMAP)
                if nid is not None: return int(nid.get(qn('w:val')))
        if curr.base_style: curr = curr.base_style
        else: break
    raise RuntimeError("無法從樣式鏈取得編號 ID")

def _get_abstract_num_id(doc, num_id):
    numbering = doc.part.numbering_part.numbering_definitions._numbering
    for num in numbering.findall('.//w:num', NSMAP):
        if int(num.get(qn('w:numId'))) == num_id:
            return int(num.find('w:abstractNumId', NSMAP).get(qn('w:val')))
    raise RuntimeError(f"找不到對應的 abstractNumId (numId={num_id})")

def create_override_num(doc, abstract_num_id):
    """建立新的編號實例以重新起算。"""
    numbering = doc.part.numbering_part.numbering_definitions._numbering
    max_id = max([int(n.get(qn('w:numId'))) for n in numbering.findall('.//w:num', NSMAP)] + [0])
    new_id = max_id + 1
    
    num_el = etree.SubElement(numbering, qn('w:num'))
    num_el.set(qn('w:numId'), str(new_id))
    etree.SubElement(num_el, qn('w:abstractNumId')).set(qn('w:val'), str(abstract_num_id))
    
    for lvl in range(4):
        ov = etree.SubElement(num_el, qn('w:lvlOverride'))
        ov.set(qn('w:ilvl'), str(lvl))
        etree.SubElement(ov, qn('w:startOverride')).set(qn('w:val'), '1')
    return new_id

def setup_page_rules(doc):
    """設定行編號與懸尾控制。"""
    for sec in doc.sections:
        sectPr = sec._sectPr
        ln = sectPr.find(qn('w:lnNumType'))
        if ln is None:
            # python-docx 沒有提供 lnNumType 的存取方法，自行建立；
            # 依 OOXML 規定的順序，放在 pgSz、pgMar、paperSrc、pgBorders 之後，其餘頁面設定之前
            ln = OxmlElement('w:lnNumType')
            before = [e for e in sectPr if e.tag in {qn(t) for t in (
                'w:headerReference', 'w:footerReference', 'w:footnotePr', 'w:endnotePr',
                'w:type', 'w:pgSz', 'w:pgMar', 'w:paperSrc', 'w:pgBorders')}]
            if before:
                before[-1].addnext(ln)
            else:
                sectPr.insert(0, ln)
        ln.set(qn('w:countBy'), '1')
        ln.set(qn('w:restart'), 'newPage')

def disable_hanging_punctuation(p):
    """關閉段落懸尾。"""
    pPr = p._element.get_or_add_pPr()
    for el in pPr.findall(qn('w:overflowPunct')): pPr.remove(el)
    etree.SubElement(pPr, qn('w:overflowPunct')).set(qn('w:val'), '0')

def apply_body_indent(p, ilvl):
    """套用論述段落縮排。"""
    indent = BODY_INDENT_MAP.get(ilvl, 0)
    if indent > 0:
        p.paragraph_format.left_indent = Twips(indent)

# ==============================================================================
# 解析與寫入
# ==============================================================================

def parse_markdown(path):
    with open(path, 'r', encoding='utf-8') as f:
        lines = f.readlines()
    
    blocks = []
    for line in lines:
        line = line.strip()
        if not line: continue
        
        # Heading 1 & 2
        if line.startswith('# '):
            blocks.append(Block('Heading 1', line[2:].strip()))
            continue
        if line.startswith('## '):
            blocks.append(Block('Heading 2', line[3:].strip()))
            continue
            
        # 大綱前綴
        matched = False
        for pattern, style, ilvl in LEVEL_PATTERNS:
            m = pattern.match(line)
            if m:
                # 草稿寫「一、」者重新起算，其餘接續前一個第一層編號
                restart = ilvl == 0 and m.group(1) == '一'
                blocks.append(Block(style, m.group(2).strip(), ilvl=ilvl, needs_num=True, restart=restart))
                matched = True
                break
        if matched: continue
        
        # 預設 Normal
        blocks.append(Block('Normal', line))
    return blocks

def write_block(doc, block, num_id):
    # 處理粗體 runs
    p = doc.add_paragraph(style=block.style if block.style in [s.name for s in doc.styles] else 'Normal')
    text = block.text
    parts = []
    last = 0
    for m in BOLD_PATTERN.finditer(text):
        if m.start() > last: parts.append((text[last:m.start()], False))
        parts.append((m.group(1), True))
        last = m.end()
    if last < len(text): parts.append((text[last:], False))
    
    for t_part, is_bold in (parts if parts else [(text, False)]):
        run = p.add_run(t_part)
        if is_bold: run.bold = True
        
    # 設定編號
    if block.needs_num and block.ilvl is not None:
        pPr = p._element.get_or_add_pPr()
        for old in pPr.findall(qn('w:numPr')): pPr.remove(old)
        numPr = etree.SubElement(pPr, qn('w:numPr'))
        etree.SubElement(numPr, qn('w:ilvl')).set(qn('w:val'), str(block.ilvl))
        etree.SubElement(numPr, qn('w:numId')).set(qn('w:val'), str(num_id))
    
    disable_hanging_punctuation(p)
    return p

# ==============================================================================
# ODT 後處理
# ==============================================================================

def restore_odt_restarts(odt_path, restarts):
    """
    docx-to-odt 會把清單改建為大綱編號，第一層的重新起算因而消失，在此補回。
    restarts 為各第一層段落是否重新起算（依文件順序）；段落數不符時回傳 False。
    """
    style_ns = '{urn:oasis:names:tc:opendocument:xmlns:style:1.0}'
    text_ns = '{urn:oasis:names:tc:opendocument:xmlns:text:1.0}'
    with zipfile.ZipFile(str(odt_path)) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    root = etree.fromstring(next(d for i, d in items if i.filename == 'content.xml'))

    names = {'通用_層級1', '通用_5f_層級1'}
    names |= {s.get(style_ns + 'name') for s in root.iter(style_ns + 'style')
              if s.get(style_ns + 'parent-style-name') in names}
    level1 = [h for h in root.iter(text_ns + 'h') if h.get(text_ns + 'style-name') in names]
    if len(level1) != len(restarts):
        print(f"[ERROR] ODT 的第一層標題有 {len(level1)} 個，草稿有 {len(restarts)} 個，無法核對編號")
        return False
    for h, restart in zip(level1, restarts):
        if restart:
            h.set(text_ns + 'restart-numbering', 'true')
            h.set(text_ns + 'start-value', '1')

    content = etree.tostring(root, xml_declaration=True, encoding='UTF-8')
    with zipfile.ZipFile(str(odt_path), 'w') as z:
        for info, data in items:
            z.writestr(info, content if info.filename == 'content.xml' else data)
    return True

# ==============================================================================
# 主程式
# ==============================================================================

def main():
    parser = argparse.ArgumentParser(description='通用多層次大綱排版引擎 (v3)')
    parser.add_argument('draft', help='Markdown 路徑')
    parser.add_argument('--template', help='模板路徑')
    parser.add_argument('--output', help='輸出路徑（副檔名依輸出格式決定）')
    parser.add_argument('--format', dest='fmt', choices=output_format.FORMATS, default=None,
                        help='輸出格式；未指定時依 draft-pleading 的個人設定，未設定則為 docx')
    args = parser.parse_args()
    fmt = output_format.choose_format(args.fmt)

    tpl_path = args.template or os.path.join(os.path.dirname(__file__), '..', 'assets', 'outline-base.docx')
    doc = Document(tpl_path)
    
    # 1. 初始化
    anchor_num_id, abstract_num_id = find_and_remove_anchor(doc)
    # 清空 body (除了 sectPr)
    body = doc.element.body
    for c in list(body):
        if c.tag != qn('w:sectPr'): body.remove(c)
    setup_page_rules(doc)
    
    # 2. 解析
    blocks = parse_markdown(args.draft)
    
    # 3. 寫入
    curr_num_id = anchor_num_id
    last_ilvl = None
    
    for b in blocks:
        # 草稿寫「一、」時（例如進入新的部分），整組編號重新起算
        if b.restart:
            curr_num_id = create_override_num(doc, abstract_num_id)
            
        p = write_block(doc, b, curr_num_id)
        
        # 論述縮排
        if b.style == 'Normal' and last_ilvl is not None:
            apply_body_indent(p, last_ilvl)
            
        if b.needs_num: last_ilvl = b.ilvl
        elif b.style != 'Normal': last_ilvl = None
        
    stem = os.path.splitext(args.output)[0] if args.output else os.path.splitext(args.draft)[0] + "_output"
    stem = os.path.abspath(stem)
    temp_dir = tempfile.mkdtemp(prefix='outline-docx-')
    try:
        # 只輸出 ODT 時，Word 檔寫入暫存資料夾，不碰工作目錄原有的 docx
        docx_out = (os.path.join(temp_dir, 'outline.docx') if fmt == 'odt' else stem + '.docx')
        doc.save(docx_out)
        if fmt != 'odt':
            print(f"成功產出: {docx_out}")
        if fmt != 'docx':
            restarts = [b.restart for b in blocks if b.ilvl == 0]
            if not output_format.convert_to_odt(
                    docx_out, stem + '.odt',
                    post_process=lambda odt: restore_odt_restarts(odt, restarts)):
                sys.exit(1)
            print(f"成功產出: {stem}.odt")
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

if __name__ == "__main__":
    main()
