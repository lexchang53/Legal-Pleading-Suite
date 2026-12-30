#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
output_format.py — 輸出格式（docx／odt／both）的決定與 ODT 轉檔

優先順序：當次指令參數 > 個人設定檔 > docx。
個人設定檔：同層技能 draft-pleading 資料夾內的 .pleading_preferences.json，
            鍵名 output_format，值為 docx、odt 或 both。

本檔只用標準函式庫，且不匯入其他技能的程式。draft-pleading、legal-opinion、
outline-docx 各放一份相同內容，任一技能單獨安裝時仍可執行（找不到設定檔即用 docx）。
修改時請同步各份。
"""

import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

FORMATS = ('docx', 'odt', 'both')
DEFAULT_FORMAT = 'docx'

_SKILLS_ROOT = Path(__file__).resolve().parents[2]
PREFS_PATH = _SKILLS_ROOT / 'draft-pleading' / '.pleading_preferences.json'

# 與 docx-to-odt 轉檔腳本尋找 LibreOffice 的位置一致
_SOFFICE_CANDIDATES = (
    Path(r'C:\Program Files\LibreOffice\program\soffice.exe'),
    Path(r'C:\Program Files (x86)\LibreOffice\program\soffice.exe'),
)


def read_preferred_format(prefs_path=None):
    """讀取個人設定的輸出格式；設定檔不存在、毀損或值無效時回傳 docx。"""
    path = Path(prefs_path) if prefs_path else PREFS_PATH
    try:
        prefs = json.loads(path.read_text(encoding='utf-8-sig'))
    except FileNotFoundError:
        return DEFAULT_FORMAT
    except (OSError, ValueError) as e:
        print(f"[WARN] 無法讀取設定檔 {path}（{e}），輸出格式改用 {DEFAULT_FORMAT}")
        return DEFAULT_FORMAT

    value = prefs.get('output_format') if isinstance(prefs, dict) else None
    if value is None:
        return DEFAULT_FORMAT
    if value not in FORMATS:
        print(f"[WARN] 設定檔的 output_format「{value}」無效（可用 docx、odt、both），改用 {DEFAULT_FORMAT}")
        return DEFAULT_FORMAT
    return value


def find_converter():
    """尋找 docx-to-odt 轉檔腳本；找不到回傳 None。"""
    for root in (_SKILLS_ROOT, Path.home() / '.gemini' / 'config' / 'skills'):
        path = root / 'docx-to-odt' / 'scripts' / 'convert_docx_to_odt.py'
        if path.is_file():
            return path
    return None


def find_soffice():
    for path in _SOFFICE_CANDIDATES:
        if path.is_file():
            return path
    return None


def _missing_tool():
    if find_converter() is None:
        return '找不到 docx-to-odt 轉檔腳本'
    if find_soffice() is None:
        return '找不到 LibreOffice（soffice.exe）'
    return None


def choose_format(cli_value=None):
    """
    決定本次輸出格式。需要 ODT 而沒有轉檔工具時：
      - 格式來自設定檔：[WARN] 並改輸出 docx
      - 格式為當次明確指定：[FAIL] 並以結束碼 1 結束
    """
    fmt = cli_value or read_preferred_format()
    if fmt != 'docx':
        missing = _missing_tool()
        if missing and cli_value:
            print(f"[FAIL] {missing}，無法輸出 ODT。")
            sys.exit(1)
        if missing:
            print(f"[WARN] {missing}，本次改輸出 Word 檔。")
            return 'docx'
    return fmt


def _python_exe():
    # LibreOffice 內附之 Python 會將 sys.executable 設為資料夾，此時改用 PATH 上的 python
    if os.path.isfile(sys.executable):
        return sys.executable
    return shutil.which('python') or shutil.which('python3') or sys.executable


def publish(src, dst, tries=10, wait=0.5):
    """將暫存檔放到最終位置。完整寫好後才取代，失敗時原有檔案不受影響。"""
    dst = Path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp = dst.with_name(f'~{dst.stem}.{os.getpid()}.tmp')
    try:
        shutil.copyfile(str(src), str(tmp))
        for i in range(tries):
            try:
                os.replace(str(tmp), str(dst))
                return True
            except PermissionError:
                # 檔案可能正被 Writer 開啟，或短暫被雲端同步、防毒程式鎖住
                if i < tries - 1:
                    time.sleep(wait)
        print(f"[FAIL] 無法寫入 {dst}，檔案可能正在 LibreOffice 或 Word 中開啟，請關閉後重試。")
        return False
    except OSError as e:
        print(f"[FAIL] 無法寫入 {dst}：{e}")
        return False
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


def convert_to_odt(docx_path, odt_path, extra_args=(), post_process=None):
    """
    呼叫 docx-to-odt 技能將 Word 檔轉為 ODT，成功回傳 True。
    先在暫存資料夾轉檔（及執行 post_process(暫存odt)，回傳 False 即視為失敗），
    成功後才放到最終位置；失敗時原有的 ODT 不受影響。
    """
    converter = find_converter()
    if converter is None:
        print("[FAIL] 找不到 docx-to-odt 轉檔腳本")
        return False

    print("[ODT] 轉換為 ODT...")
    tmp_dir = tempfile.mkdtemp(prefix='pleading-odt-')
    try:
        tmp_odt = Path(tmp_dir) / 'output.odt'
        result = subprocess.run(
            [_python_exe(), str(converter), str(docx_path), '--output', str(tmp_odt), *extra_args],
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, encoding='utf-8', errors='replace',
        )
        # 轉檔腳本印出的是暫存路徑，最終路徑由呼叫端回報
        lines = [ln for ln in result.stdout.splitlines() if 'output:' not in ln]
        print('\n'.join(lines).strip())
        if result.returncode != 0 or not tmp_odt.exists():
            print("[FAIL] ODT 轉換失敗，請參考上方 docx-to-odt 之輸出。")
            return False
        if '[WARNING] Failed to run XML post-processing' in result.stdout:
            print("[FAIL] ODT 大綱與編號後處理失敗，未輸出 ODT。")
            return False
        if post_process is not None and post_process(tmp_odt) is False:
            print("[FAIL] ODT 後處理失敗，未輸出 ODT。")
            return False
        return publish(tmp_odt, odt_path)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def odt_to_temp_docx(odt_path, work_dir, timeout=120):
    """
    將既有 ODT 轉成 work_dir 內的暫存 docx，只供程式讀取文字與樣式名稱。
    先複製再轉檔，原檔不會被開啟或變動。失敗時拋出 RuntimeError。
    """
    soffice = find_soffice()
    if soffice is None:
        raise RuntimeError('找不到 LibreOffice，無法讀取 .odt')
    # LibreOffice 會把毀損的檔案當純文字開啟而不報錯，故先檢查
    if not zipfile.is_zipfile(str(odt_path)):
        raise RuntimeError('檔案毀損或不是 .odt')
    work_dir = Path(work_dir)
    src = work_dir / 'header_source.odt'
    out = work_dir / 'header_source.docx'
    for old in (src, out):
        if old.exists():
            old.unlink()
    shutil.copyfile(str(odt_path), str(src))
    profile = Path(tempfile.gettempdir()) / 'pleading-odt-read-lo-profile'
    env = os.environ.copy()
    env.pop('PYTHONHOME', None)
    env.pop('PYTHONPATH', None)
    try:
        result = subprocess.run(
            [str(soffice), '--headless', '--nologo', '--nofirststartwizard',
             f'-env:UserInstallation={profile.resolve().as_uri()}',
             '--convert-to', 'docx', '--outdir', str(work_dir), str(src)],
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, encoding='utf-8', errors='replace', env=env, timeout=timeout,
        )
    except subprocess.TimeoutExpired:
        raise RuntimeError('LibreOffice 讀取 .odt 逾時')
    if not out.exists():
        raise RuntimeError(f'LibreOffice 無法讀取 .odt：{result.stdout.strip()}')
    return out
