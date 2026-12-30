#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
odt_to_md.py — 將書狀 ODT（或 DOCX）轉回 draft-pleading 格式的 Markdown 草稿

用途：使用者在 Writer／Word 直接修改書狀後，把修改後的檔案轉回 md，
讓修改補充模式可以繼續以 md 為準。輸出格式依 references/phase5-draft-rules.md。

用法：
    python odt_to_md.py <書狀.odt|書狀.docx> [--output 路徑] [--diff 舊草稿.md] [--force]

    預設輸出：與來源同資料夾、同檔名，副檔名改為 .md。
    既有同名 .md 不覆蓋，除非加 --force。來源檔一律唯讀，不會被修改。
    --diff：轉換後列出與指定 md 的差異（忽略空白行）。

    --no-verify：不以 LibreOffice 實際排版結果核對（預設會核對）。

編號重建：
    排版引擎產出的檔案中，「一、(一) 1. (1)」是 Writer／Word 自動編號，文字裡沒有。
    ODT 清單內的段落依清單深度決定層級，不在清單內的才依段落樣式「通用_層級1～4」；上層出現時下層歸零。
    第五層以下（如「<1>」「甲、」）的編號樣式取自 ODT 的清單定義；DOCX 只支援四層。
    另支援 Writer 的 <text:list> 巢狀清單、start-value、手動取消編號。
    每份清單（含以 continue-list／continue-numbering 接續的片段）各有獨立計數器，
    中間插入的項目符號清單（如證人問答）不會使主清單編號歸零；項目符號輸出為「- 」。
    遇「理由／事實與理由」等區塊標題或「壹、貳、」大標題時全部歸零（與 build_pleading.py 一致）。

目錄／理由大綱：
    僅供紙本與 PDF 閱讀，md 不保留，也不核對其內容；定稿時由 pleading-toc-attachments 重新產生。

忠實轉換：
    行內粗體輸出為 **…**；文字（省略號、引號、錯字）一律照原文，不做任何修正。
    轉換後檢查：頂層編號是否連續，並以 LibreOffice 排出的文字逐字核對（含自動編號，
    略過目錄），不一致處列為 [WARN]／[VERIFY]。
"""

import argparse
import difflib
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

try:
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')
except Exception:
    pass

# ----------------------------------------------------------------------------
# 共用常數
# ----------------------------------------------------------------------------

LEVEL_STYLES = {'通用_層級1': 0, '通用_層級2': 1, '通用_層級3': 2, '通用_層級4': 3}

DECL_WORDS = {'訴之聲明', '聲明', '減縮後訴之聲明', '聲明事項', '反訴聲明', '上訴聲明', '答辯聲明',
              '抗告聲明', '追加聲明', '變更聲明', '聲請審查客體', '應受判決事項之聲明', '主要爭點'}
REASON_WORDS = {'事實與理由', '理由', '聲請理由'}

MAJOR_HEADING = re.compile(r'^[壹貳參肆伍陸柒捌玖拾]+、')
DATE_ONLY = re.compile(r'^(?:中華民國|民國)?\s*\d+\s*年\s*\d+\s*月\s*\d+\s*日$')
ROC_DATE = re.compile(r'^中華民國\s*\d+\s*年')
SIGNATURE = re.compile(r'^[一-鿿]{1,8}[：:]')
EVIDENCE_LINE = re.compile(r'^([^\d\s：:]+)(\d+)[：:]')
INTRO_LINE = re.compile(r'^(為就|為).*事[：:]\s*$')
REPRESENTATIVE = re.compile(r'(代理人|辯護人|輔佐人|代收人)$')
TOC_TITLE = re.compile(r'^\s*(?:理由|事實與理由|上訴理由)?\s*(?:目\s*錄|大\s*綱)\s*$')

CN_DIGITS = '零一二三四五六七八九'
STEMS = '甲乙丙丁戊己庚辛壬癸'
MAX_LEVELS = 10  # Writer 清單最多十層


def to_cjk(n: int) -> str:
    """1～99 的國字數字（十、十一、二十、二十一……）。"""
    if n <= 0:
        return str(n)
    if n < 10:
        return CN_DIGITS[n]
    if n < 100:
        tens, ones = divmod(n, 10)
        s = ('' if tens == 1 else CN_DIGITS[tens]) + '十'
        return s + (CN_DIGITS[ones] if ones else '')
    return str(n)


def number_prefix(level: int, n: int, fmt=None) -> str:
    """第一至四層用書狀固定格式；第五層以下依清單定義 fmt=(前綴, 編號格式, 後綴)，如「<1>」「甲、」。"""
    if level >= 4:
        pre, num, suf = fmt or ('', '1', '.')
        if num.startswith('甲') and n <= len(STEMS):
            label = STEMS[n - 1]
        elif num.startswith('一'):
            label = to_cjk(n)
        else:
            label = str(n)
        return f'{pre}{label}{suf} '
    if level == 0:
        return f'{to_cjk(n)}、'
    if level == 1:
        return f'({to_cjk(n)}) '
    if level == 2:
        return f'{n}. '
    return f'({n}) '


def decode_odf_name(name):
    if not name:
        return name
    return re.sub(r'_([0-9a-fA-F]{2})_', lambda m: chr(int(m.group(1), 16)), name)


# ----------------------------------------------------------------------------
# 段落模型
# ----------------------------------------------------------------------------

class Para:
    """kind: 'title' | 'party' | 'level' | 'body' | 'block' | 'qa' | 'table' | 'empty'"""

    def __init__(self, text, style, level=None, numbered=True, start_value=None,
                 list_id=None, bullet=False, toc=None, fmt=None):
        self.text = text
        self.style = style or ''
        self.level = level
        self.numbered = numbered
        self.start_value = start_value
        self.list_id = list_id
        self.bullet = bullet
        self.toc = toc or []
        self.fmt = fmt  # 第五層以下的編號格式


# ----------------------------------------------------------------------------
# ODT 讀取
# ----------------------------------------------------------------------------

def read_odt(path):
    from lxml import etree
    ns_text = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0'
    ns_style = 'urn:oasis:names:tc:opendocument:xmlns:style:1.0'
    ns_office = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0'
    ns_table = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0'
    T = '{%s}' % ns_text
    S = '{%s}' % ns_style

    with zipfile.ZipFile(path) as z:
        content = etree.fromstring(z.read('content.xml'))
        styles = etree.fromstring(z.read('styles.xml'))

    ns_fo = 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0'
    XML_ID = '{http://www.w3.org/XML/1998/namespace}id'

    # 樣式表：name -> (parent, list-style-name 是否被明確設為空)
    table = {}
    # 文字樣式：name -> (parent, 粗體 True/False/None)
    text_styles = {}
    # 清單樣式：name -> {層級(1起算): 'bullet' | 'number' | 'none'}
    list_kinds = {}
    # 清單樣式：name -> {層級: (前綴, 編號格式, 後綴)}
    list_formats = {}
    # 段落樣式的粗體：name -> (parent, 粗體 True/False/None)
    para_bold = {}

    def weight_of(st):
        tp = st.find(S + 'text-properties')
        if tp is None:
            return None
        vals = [tp.get('{%s}font-weight' % ns_fo), tp.get(S + 'font-weight-asian')]
        vals = [v for v in vals if v]
        if not vals:
            return None
        return any(v == 'bold' or (v.isdigit() and int(v) >= 600) for v in vals)

    for root in (styles, content):
        for st in root.iter(S + 'style'):
            fam = st.get(S + 'family')
            name = st.get(S + 'name')
            if fam == 'paragraph':
                lsn = st.get(S + 'list-style-name')
                table[name] = (st.get(S + 'parent-style-name'), lsn)
                para_bold[name] = (st.get(S + 'parent-style-name'), weight_of(st))
            elif fam == 'text':
                text_styles[name] = (st.get(S + 'parent-style-name'), weight_of(st))
        for ls in root.iter(T + 'list-style'):
            kinds = {}
            formats = {}
            for lv in ls:
                tag = etree.QName(lv).localname
                n = int(lv.get(T + 'level', '1'))
                if tag == 'list-level-style-bullet':
                    kinds[n] = 'bullet'
                elif tag == 'list-level-style-number':
                    kinds[n] = 'number' if lv.get(S + 'num-format') else 'none'
                    formats[n] = (lv.get(S + 'num-prefix') or '', lv.get(S + 'num-format') or '',
                                  lv.get(S + 'num-suffix') or '')
            list_kinds[ls.get(S + 'name')] = kinds
            list_formats[ls.get(S + 'name')] = formats

    def chain_bold(style_name, styles_map, default):
        seen = set()
        cur = style_name
        while cur and cur not in seen:
            seen.add(cur)
            parent, bold = styles_map.get(cur, (None, None))
            if bold is not None:
                return bold
            cur = parent
        return default

    def is_bold(style_name, inherited=False):
        return chain_bold(style_name, text_styles, inherited)

    def resolve(style_name):
        """回傳 (可辨識的樣式名稱, 是否取消編號)。沿 parent 鏈往上找到已知樣式。"""
        no_num = False
        cur = style_name
        seen = set()
        first = True
        while cur and cur not in seen:
            seen.add(cur)
            decoded = decode_odf_name(cur)
            parent, lsn = table.get(cur, (None, None))
            if first and lsn == '':
                no_num = True
            first = False
            if decoded in LEVEL_STYLES or decoded.startswith('書狀_') or decoded in ('Standard',):
                return decoded, no_num
            cur = parent
        return decode_odf_name(style_name), no_num

    def text_of(el):
        """段落文字；粗體文字段以 ** 標示（相鄰粗體段合併）。"""
        segs = []  # (text, bold)

        def rec(e, bold):
            if e.text:
                segs.append((e.text, bold))
            for c in e:
                tag = etree.QName(c).localname
                if tag == 'tab':
                    segs.append(('\t', bold))
                elif tag == 's':
                    segs.append((' ' * int(c.get(T + 'c', '1') or 1), bold))
                elif tag == 'line-break':
                    segs.append(('\n', bold))
                elif tag in ('note', 'annotation', 'tracked-changes', 'deletion', 'bookmark',
                             'bookmark-start', 'bookmark-end', 'soft-page-break', 'sequence-decls'):
                    pass
                elif tag in ('frame', 'custom-shape', 'rect', 'g'):
                    # 文字方塊／圖形：不併入段落文字，另列警告
                    box = ' '.join(s.strip() for s in c.itertext() if s.strip())
                    if box:
                        frames.append(box)
                elif tag == 'span':
                    sn = c.get(T + 'style-name')
                    rec(c, is_bold(sn, bold) if sn in text_styles else bold)
                else:
                    rec(c, bold)
                if c.tail:
                    segs.append((c.tail, bold))

        base = chain_bold(el.get(T + 'style-name'), para_bold, False) if el.get(T + 'style-name') else False
        rec(el, base)
        return join_bold(segs)

    def table_paragraphs(tbl):
        return [text_of(p).replace('**', '') for p in tbl.iter(T + 'p')]

    def table_rows(tbl):
        rows = []
        for tr in tbl.iter('{%s}table-row' % ns_table):
            cells = []
            for td in tr:
                if etree.QName(td).localname != 'table-cell':
                    continue
                cells.append(' '.join(text_of(p).replace('**', '').strip() for p in td.iter(T + 'p')).strip())
            row = ' '.join(c for c in cells if c)
            if row:
                rows.append(row)
        return rows

    frames = []
    paras = []
    body = content.find('.//{%s}text' % ns_office)
    id_map = {}          # xml:id -> 清單編號
    last_by_style = {}   # 清單樣式 -> 最近一份清單編號（continue-numbering 用）
    next_id = [0]

    def walk(el, list_depth, in_header_item, top_style, list_id):
        for c in el:
            tag = etree.QName(c).localname
            ns = etree.QName(c).namespace
            if ns == ns_text and tag == 'list':
                if list_depth == 0:
                    style = c.get(T + 'style-name')
                    cont_list = c.get(T + 'continue-list')
                    if cont_list and cont_list in id_map:
                        lid = id_map[cont_list]
                    elif c.get(T + 'continue-numbering') == 'true' and style in last_by_style:
                        lid = last_by_style[style]
                    else:
                        next_id[0] += 1
                        lid = next_id[0]
                    if c.get(XML_ID):
                        id_map[c.get(XML_ID)] = lid
                    last_by_style[style] = lid
                    walk(c, 1, False, style, lid)
                else:
                    walk(c, list_depth + 1, False, top_style, list_id)
            elif ns == ns_text and tag in ('list-item', 'list-header'):
                sv = c.get(T + 'start-value')
                if sv:
                    paras.append(Para('', '__start_value__', level=list_depth - 1,
                                      start_value=int(sv), list_id=list_id))
                walk(c, list_depth, tag == 'list-header', top_style, list_id)
            elif ns == ns_text and tag in ('p', 'h'):
                sname, no_num = resolve(c.get(T + 'style-name'))
                txt = text_of(c)
                kind = list_kinds.get(top_style, {}).get(list_depth) if list_depth > 0 else None
                if kind == 'bullet' and not in_header_item and sname not in LEVEL_STYLES:
                    paras.append(Para(txt, sname, numbered=False, list_id=list_id, bullet=True))
                    continue
                level = LEVEL_STYLES.get(sname)
                if list_depth > 0 and not in_header_item:
                    # 實際編號由清單深度決定；在 Writer 改過層級後，段落樣式名稱可能仍是舊層級
                    level = list_depth - 1
                numbered = (level is not None and not no_num and not in_header_item
                            and kind != 'none')
                paras.append(Para(txt, sname, level=level, numbered=numbered, list_id=list_id,
                                  fmt=list_formats.get(top_style, {}).get(list_depth)))
            elif ns == ns_table and tag == 'table':
                cells = table_paragraphs(c)
                first = next((s.strip() for s in cells if s.strip()), '')
                if TOC_TITLE.match(first):
                    paras.append(Para('', '__toc__', toc=cells))
                else:
                    paras.append(Para('[表格：odt_to_md 未轉換，請人工處理]', '__table__',
                                      toc=table_rows(c)))
            elif tag == 'section':
                walk(c, list_depth, in_header_item, top_style, list_id)

    walk(body, 0, False, None, None)
    for box in frames:
        paras.append(Para(box, '__frame__'))
    return paras


def join_bold(segs):
    """[(文字, 是否粗體)] -> 以 ** 標示粗體的字串；空白不單獨加粗。"""
    merged = []
    for t, b in segs:
        if not t:
            continue
        if merged and merged[-1][1] == b:
            merged[-1][0] += t
        else:
            merged.append([t, b])
    out = []
    for t, b in merged:
        if b and t.strip():
            lead = t[:len(t) - len(t.lstrip())]
            trail = t[len(t.rstrip()):]
            out.append(f'{lead}**{t.strip()}**{trail}')
        else:
            out.append(t)
    return ''.join(out)


# ----------------------------------------------------------------------------
# DOCX 讀取
# ----------------------------------------------------------------------------

def read_docx(path):
    import docx
    from docx.oxml.ns import qn
    d = docx.Document(path)
    paras = []

    # Word 清單編號：numId -> (清單識別, {ilvl: 'bullet'|'none'|'number'})
    abstract_kinds = {}
    num_info = {}
    try:
        numbering = d.part.numbering_part.element
    except Exception:
        numbering = None
    if numbering is not None:
        for an in numbering.findall(qn('w:abstractNum')):
            kinds = {}
            for lvl in an.findall(qn('w:lvl')):
                fmt = lvl.find(qn('w:numFmt'))
                v = fmt.get(qn('w:val')) if fmt is not None else 'decimal'
                kinds[int(lvl.get(qn('w:ilvl'), '0'))] = ('bullet' if v == 'bullet'
                                                         else 'none' if v == 'none' else 'number')
            abstract_kinds[an.get(qn('w:abstractNumId'))] = kinds
        for num in numbering.findall(qn('w:num')):
            nid = num.get(qn('w:numId'))
            aid_el = num.find(qn('w:abstractNumId'))
            aid = aid_el.get(qn('w:val')) if aid_el is not None else None
            restarts = num.find('.//' + qn('w:startOverride')) is not None
            num_info[nid] = (('num', nid) if restarts else ('abs', aid), abstract_kinds.get(aid, {}))

    def style_numpr(st):
        while st is not None:
            pPr = st.element.find(qn('w:pPr'))
            if pPr is not None and pPr.find(qn('w:numPr')) is not None:
                return pPr.find(qn('w:numPr'))
            st = st.base_style
        return None
    for child in d.element.body.iterchildren():
        tag = child.tag.split('}')[-1]
        if tag == 'tbl':
            cells = [''.join(t.text or '' for t in p.iter(qn('w:t'))) for p in child.iter(qn('w:p'))]
            first = next((s.strip() for s in cells if s.strip()), '')
            if TOC_TITLE.match(first):
                paras.append(Para('', '__toc__', toc=cells))
            else:
                rows = []
                for tr in child.iter(qn('w:tr')):
                    cells_t = [' '.join(''.join(t.text or '' for t in p.iter(qn('w:t'))).strip()
                                        for p in tc.iter(qn('w:p'))).strip()
                               for tc in tr.iter(qn('w:tc'))]
                    row = ' '.join(c for c in cells_t if c)
                    if row:
                        rows.append(row)
                paras.append(Para('[表格：odt_to_md 未轉換，請人工處理]', '__table__', toc=rows))
            continue
        if tag != 'p':
            continue
        p = docx.text.paragraph.Paragraph(child, d)
        sname = p.style.name if p.style is not None else ''
        # 沿 base_style 找已知樣式
        st = p.style
        while st is not None and st.name not in LEVEL_STYLES and not st.name.startswith('書狀_'):
            st = st.base_style
        if st is not None:
            sname = st.name
        segs = []
        for r in child.iter(qn('w:r')):
            if r.getparent().tag == qn('w:del'):
                continue
            bold = False
            rPr = r.find(qn('w:rPr'))
            if rPr is not None:
                for tag in ('w:b', 'w:bCs'):
                    b = rPr.find(qn(tag))
                    if b is not None and b.get(qn('w:val')) not in ('0', 'false'):
                        bold = True
            for node in r:
                t = node.tag.split('}')[-1]
                if t == 't' and node.text:
                    segs.append((node.text, bold))
                elif t == 'tab':
                    segs.append(('\t', bold))
                elif t in ('br', 'cr'):
                    segs.append(('\n', bold))
        txt = join_bold(segs)
        level = LEVEL_STYLES.get(sname)
        no_num = False
        pPr = child.find(qn('w:pPr'))
        numPr = pPr.find(qn('w:numPr')) if pPr is not None else None
        if numPr is None:
            numPr = style_numpr(p.style)
        list_id, bullet, kind = None, False, None
        if numPr is not None:
            numId = numPr.find(qn('w:numId'))
            nid = numId.get(qn('w:val')) if numId is not None else None
            if nid == '0':
                no_num = True
            elif nid in num_info:
                ilvl_el = numPr.find(qn('w:ilvl'))
                ilvl = int(ilvl_el.get(qn('w:val'))) if ilvl_el is not None else 0
                list_id, kinds = num_info[nid]
                kind = kinds.get(ilvl, 'number')
                if level is None:
                    level = min(ilvl, 3)
                if kind == 'bullet' and sname not in LEVEL_STYLES:
                    bullet = True
        if bullet:
            paras.append(Para(txt, sname, numbered=False, list_id=list_id, bullet=True))
            continue
        paras.append(Para(txt, sname, level=level, list_id=list_id,
                          numbered=level is not None and not no_num and kind != 'none'))
    return paras


# ----------------------------------------------------------------------------
# 轉換
# ----------------------------------------------------------------------------

def norm_inline(s):
    """一般段落：去除換行與多餘空白（保留英文單字間單一空白與全形空白）。"""
    s = s.replace('\n', '')
    s = s.replace('\t', ' ')
    s = re.sub(r' {2,}', ' ', s)
    return s.strip(' ')


def norm_party(s):
    """狀首當事人：Tab 與換行合併為單一空白；頓號後的換行直接接續。"""
    s = re.sub(r'\n[\t ]*', '\n', s)
    s = re.sub(r'([、，,])\n', r'\1', s)
    s = s.replace('\n', ' ').replace('\t', ' ')
    s = re.sub(r' {2,}', ' ', s)
    return s.strip()


def party_role(s):
    m = re.match(r'^([^\s\t]+)', s)
    return m.group(1) if m else ''


def block_core(text):
    return text.replace('*', '').replace('　', '').replace(' ', '').strip().strip('【】')


def is_block_heading(text):
    core = block_core(text)
    return core in DECL_WORDS or core in REASON_WORDS


def plain(s):
    return s.replace('**', '')


def convert(paras):
    lines = []
    warnings = []
    for p in paras:
        if p.style == '__frame__':
            warnings.append(f'文字方塊未轉入 md（排版時須另行處理）：「{p.text}」')
    paras = [p for p in paras if p.style != '__frame__']

    # ---- 切分：狀首 / 正文 / 狀尾 ----
    idx_intro = None
    for i, p in enumerate(paras):
        if p.style.startswith('__'):
            continue
        if INTRO_LINE.match(norm_inline(plain(p.text))) and p.level is None:
            idx_intro = i
            break
    if idx_intro is None:
        warnings.append('找不到「為就……事：」一行，狀首與正文的分界改以第一個編號段落判斷。')
        idx_intro = next((i for i, p in enumerate(paras) if p.level is not None), 0) - 1

    idx_tail = len(paras)
    for i in range(max(idx_intro + 1, 0), len(paras)):
        t = re.sub(r'[ 　]', '', plain(paras[i].text))
        if paras[i].level is None and (t in ('證據或文件清單：', '證據或文件清單:') or t == '謹狀'
                                       or paras[i].style == '書狀_謹狀'):
            idx_tail = i
            break

    header = paras[:max(idx_intro, 0)]
    intro = paras[idx_intro] if idx_intro >= 0 else None
    body = paras[idx_intro + 1:idx_tail]
    tail = paras[idx_tail:]

    # ---- 狀首 ----
    prev_kind = None
    title_done = False
    for p in header:
        if p.style == '__table__' and p.toc:
            # 狀首以表格排版：逐列轉為文字，不可整段丟棄
            warnings.append('狀首為表格，已逐列轉為文字，請核對當事人行格式。')
            for row in p.toc:
                if not title_done:
                    lines.append(f'# {norm_inline(row)}')
                    title_done = True
                    prev_kind = 'title'
                    continue
                if prev_kind == 'title' and DATE_ONLY.match(norm_inline(row)):
                    lines.append(re.sub(r'^(中華民國|民國)\s*', '', norm_inline(row)))
                    prev_kind = 'date'
                    continue
                if prev_kind not in ('party', 'misc'):
                    lines.append('')
                lines.append(norm_party(row))
                prev_kind = 'party'
            continue
        if p.style.startswith('__'):
            continue
        raw = p.text
        t = norm_inline(plain(raw))
        if not t:
            continue
        if not title_done:
            lines.append(f'# {t}')
            title_done = True
            prev_kind = 'title'
            continue
        if prev_kind == 'title' and DATE_ONLY.match(t):
            lines.append(re.sub(r'^(中華民國|民國)\s*', '', t))
            prev_kind = 'date'
            continue
        is_party = p.style == '書狀_狀首當事人' or '\t' in raw
        if is_party and prev_kind == 'party' and raw[:1] in ('\t', ' ', '　'):
            # 續行（地址、電話、電子郵件信箱）：接回上一行當事人
            lines[-1] = lines[-1] + ' ' + norm_party(plain(raw))
            continue
        if is_party:
            text = norm_party(plain(raw))
            role = party_role(text)
            new_group = prev_kind != 'party' or not REPRESENTATIVE.search(role)
            if new_group:
                lines.append('')
            lines.append(text)
            prev_kind = 'party'
        else:
            if prev_kind != 'misc':
                lines.append('')
            lines.append(t)
            prev_kind = 'misc'

    if intro is not None:
        lines.append('')
        lines.append(norm_inline(plain(intro.text)))

    # ---- 正文 ----
    # 每份清單（list_id）各自計數；非清單的樣式編號段落共用 None
    counters = {}
    section = None
    toc_at = None
    items = []  # (kind, level, text, section, number)
    prev_kind = None

    def ctr(lid):
        return counters.setdefault(lid, [0] * MAX_LEVELS)

    for p in body:
        if p.style == '__start_value__':
            if p.level is not None and 0 <= p.level < MAX_LEVELS:
                c = ctr(p.list_id)
                c[p.level] = p.start_value - 1
                for k in range(p.level + 1, MAX_LEVELS):
                    c[k] = 0
            continue
        if p.style == '__toc__':
            toc_at = len(items)
            continue
        if p.style == '__table__':
            items.append(('body', None, p.text, section, None))
            first_row = (p.toc[0][:30] + '…') if p.toc else ''
            warnings.append(f'文件中有表格（{first_row}），未轉換，請人工補入。')
            continue
        t = norm_inline(p.text)
        if not plain(t).strip():
            continue
        if p.level is None and not p.bullet and is_block_heading(t):
            core = block_core(t)
            section = '聲明' if core in DECL_WORDS else '理由'
            counters.clear()
            literal = plain(t).strip()
            text = literal if literal.startswith('【') else f'**　　{core}**'
            items.append(('block', None, text, section, None))
            continue
        if p.level is None and MAJOR_HEADING.match(plain(t)):
            counters.clear()
            items.append(('body', None, t, section, None))
            continue
        if p.bullet:
            items.append(('bullet', None, f'- {t}', section, None))
            continue
        if p.level is not None and p.numbered:
            lv = p.level
            c = ctr(p.list_id)
            c[lv] += 1
            for k in range(lv + 1, MAX_LEVELS):
                c[k] = 0
            items.append(('level', lv, number_prefix(lv, c[lv], p.fmt) + t, section, c[lv]))
            continue
        if p.style == '書狀_清單':
            items.append(('body', None, f'> {t}', section, None))
            continue
        items.append(('body', None, t, section, None))

    for i, it in enumerate(items):
        kind, lv, text = it[0], it[1], it[2]
        if kind == 'level' and lv == 0 and it[3] != '聲明':
            nxt = items[i + 1] if i + 1 < len(items) else None
            has_child = nxt is not None and (
                (nxt[0] == 'level' and nxt[1] > 0) or nxt[0] in ('body', 'bullet'))
            if has_child:
                text = f'**{plain(text)}**'
        # 連續的項目符號行不空行，與前後段落之間空一行
        if not (kind == 'bullet' and prev_kind == 'bullet'):
            lines.append('')
        lines.append(text)
        prev_kind = kind

    warnings.extend(check_numbering(items))
    toc_next = items[toc_at][2] if toc_at is not None and toc_at < len(items) else None

    # ---- 狀尾 ----
    in_list = False
    after_gongjian = False
    for p in tail:
        if p.style.startswith('__'):
            continue
        t = norm_inline(plain(p.text))
        if not t:
            continue
        if t.startswith('證據或文件清單'):
            lines.append('')
            lines.append(t)
            in_list = True
            continue
        if in_list and (EVIDENCE_LINE.match(t) or t.startswith('附件')) and t != '謹狀':
            lines.append(t)
            continue
        in_list = False
        if re.sub(r'[ 　]', '', plain(t)) == '謹狀' or p.style == '書狀_謹狀':
            lines.append('')
            lines.append('謹狀')
            continue
        if '公鑒' in t or '轉呈' in t:
            lines.append(t)
            after_gongjian = True
            continue
        if ROC_DATE.match(t):
            lines.append(t)
            lines.append('')
            continue
        lines.append(t)

    # 收尾：壓縮連續空行
    out = []
    for ln in lines:
        if ln == '' and (not out or out[-1] == ''):
            continue
        out.append(ln)
    while out and out[-1] == '':
        out.pop()
    return '\n'.join(out) + '\n', warnings, toc_next


# ----------------------------------------------------------------------------
# 轉換後檢查
# ----------------------------------------------------------------------------

def check_numbering(items):
    """頂層編號須連續。"""
    warns = []
    prev = 0
    for kind, lv, text, section, num in items:
        if kind == 'block' or (kind == 'body' and MAJOR_HEADING.match(plain(text))):
            prev = 0
            continue
        if kind == 'level' and lv == 0 and section != '聲明':
            if num != prev + 1:
                warns.append(f'頂層編號不連續：「{plain(text)[:30]}」前一項為第 {prev} 項。'
                             '可能是清單在 Writer 中被切斷後重新起算，請以 Writer 開啟確認。')
            prev = num
    return warns


def find_soffice():
    for name in ('soffice', 'soffice.exe', 'libreoffice'):
        p = shutil.which(name)
        if p:
            return p
    for p in (r'C:\Program Files\LibreOffice\program\soffice.exe',
              r'C:\Program Files (x86)\LibreOffice\program\soffice.exe',
              '/Applications/LibreOffice.app/Contents/MacOS/soffice'):
        if os.path.isfile(p):
            return p
    return None


def verify_rendered(src, md_text, toc_cells, toc_next):
    """以 LibreOffice 排出的純文字（含自動編號）逐字核對 md。回傳 (是否執行, 差異清單)。"""
    soffice = find_soffice()
    if not soffice:
        return False, ['找不到 LibreOffice，未能以實際排版結果核對編號與文字。']
    with tempfile.TemporaryDirectory() as td:
        tmp_src = os.path.join(td, 'src' + os.path.splitext(src)[1].lower())
        shutil.copyfile(src, tmp_src)
        try:
            subprocess.run([soffice, '--headless', f'-env:UserInstallation=file:///{td.replace(os.sep, "/")}/profile',
                            '--convert-to', 'txt:Text (encoded):UTF8', '--outdir', td, tmp_src],
                           capture_output=True, timeout=120)
        except Exception as e:
            return False, [f'LibreOffice 轉出失敗（{e}），未能核對。']
        txt_path = os.path.join(td, 'src.txt')
        if not os.path.isfile(txt_path):
            return False, ['LibreOffice 未產出文字檔，未能核對。']
        with open(txt_path, encoding='utf-8-sig') as f:
            rendered = f.read().splitlines()

    def squash_rendered(lines):
        return re.sub(r'\s+', '', ''.join(l.replace('•', '').replace('◦', '').replace('▪', '') for l in lines))

    def squash_md(text):
        out = []
        for l in text.splitlines():
            l = plain(l)
            l = re.sub(r'^#\s*', '', l)
            l = re.sub(r'^-\s+', '', l)
            l = re.sub(r'^>\s*', '', l)
            out.append(l)
        return re.sub(r'\s+', '', ''.join(out))

    def unify(s):
        # 狀首日期在 md 中依格式規範不加「中華民國」；全形括號、句點視同半形
        s = s.replace('中華民國', '')
        return s.translate(str.maketrans('（）．', '().'))

    a, b = unify(squash_rendered(rendered)), unify(squash_md(md_text))

    if toc_cells and toc_next:
        # 略過目錄：自目錄標題起，至目錄後第一段正文為止。該段開頭若也出現在目錄內，
        # 依其在目錄中出現的次數跳過相應的重複。
        title = unify(re.sub(r'\s+', '', next((c for c in toc_cells if c.strip()), '')))
        key = unify(squash_md(toc_next))[:15]
        t0 = a.find(title) if title else -1
        if t0 >= 0 and key:
            skip = unify(re.sub(r'\s+', '', ''.join(toc_cells))).count(key)
            pos = t0
            for _ in range(skip + 1):
                pos = a.find(key, pos + 1)
                if pos < 0:
                    break
            if pos > t0:
                a = a[:t0] + a[pos:]
    diffs = []
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == 'equal':
            continue
        ctx = a[max(0, i1 - 12):i1]
        diffs.append(f'…{ctx}｜排版：「{a[i1:i2][:40]}」｜md：「{b[j1:j2][:40]}」')
    return True, diffs


# ----------------------------------------------------------------------------
# 差異比對
# ----------------------------------------------------------------------------

def diff_lines(old_text, new_text, old_name, new_name):
    a = [ln.rstrip() for ln in old_text.splitlines() if ln.strip()]
    b = [ln.rstrip() for ln in new_text.splitlines() if ln.strip()]
    return list(difflib.unified_diff(a, b, fromfile=old_name, tofile=new_name, lineterm='', n=0))


# ----------------------------------------------------------------------------
# main
# ----------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description='將書狀 ODT／DOCX 轉回 draft-pleading 格式的 md 草稿')
    ap.add_argument('input', help='書狀 .odt 或 .docx')
    ap.add_argument('--output', help='輸出 md 路徑（預設：同資料夾、同檔名 .md）')
    ap.add_argument('--diff', help='轉換後與此 md 比對差異（忽略空白行）')
    ap.add_argument('--force', action='store_true', help='允許覆蓋既有的輸出檔')
    ap.add_argument('--no-verify', action='store_true', help='不以 LibreOffice 排版結果逐字核對')
    args = ap.parse_args()

    src = os.path.abspath(args.input)
    if not os.path.isfile(src):
        print(f'[ERROR] 找不到檔案：{src}', file=sys.stderr)
        return 1
    ext = os.path.splitext(src)[1].lower()
    if ext == '.odt':
        paras = read_odt(src)
    elif ext == '.docx':
        paras = read_docx(src)
    else:
        print('[ERROR] 只支援 .odt 或 .docx', file=sys.stderr)
        return 1

    md, warnings, toc_next = convert(paras)

    out = os.path.abspath(args.output) if args.output else os.path.splitext(src)[0] + '.md'
    if os.path.abspath(out) == src:
        print('[ERROR] 輸出路徑不可與來源相同', file=sys.stderr)
        return 1
    if os.path.exists(out) and not args.force:
        print(f'[ERROR] 輸出檔已存在，未覆蓋：{out}\n        請改用 --output 指定其他路徑，或確認後加 --force。', file=sys.stderr)
        return 2
    with open(out, 'w', encoding='utf-8', newline='\n') as f:
        f.write(md)

    n_lines = sum(1 for ln in md.splitlines() if ln.strip())
    print(f'[OK] 已轉出：{out}（{n_lines} 行非空白）')
    for w in warnings:
        print(f'[WARN] {w}')

    if not args.no_verify:
        toc_cells = [c for p in paras if p.style == '__toc__' for c in p.toc]
        ran, diffs = verify_rendered(src, md, toc_cells, toc_next)
        if not ran:
            print(f'[VERIFY] {diffs[0]}')
        elif not diffs:
            print('[VERIFY] 與 LibreOffice 排版結果逐字一致（含自動編號；忽略空白與 md 標記）。')
        else:
            print(f'[VERIFY] 與 LibreOffice 排版結果有 {len(diffs)} 處不一致，請逐一確認：')
            for d in diffs[:30]:
                print(f'  {d}')
            if len(diffs) > 30:
                print(f'  ……另有 {len(diffs) - 30} 處')

    if args.diff:
        with open(args.diff, encoding='utf-8-sig') as f:
            old = f.read()
        d = diff_lines(old, md, os.path.basename(args.diff), os.path.basename(out))
        if not d:
            print('[DIFF] 與舊 md 一致（忽略空白行）。')
        else:
            changed = sum(1 for ln in d if ln[:1] in '+-' and not ln.startswith(('+++', '---')))
            print(f'[DIFF] 與舊 md 有差異（{changed} 行）：')
            for ln in d:
                print(ln)
    return 0


if __name__ == '__main__':
    sys.exit(main())
