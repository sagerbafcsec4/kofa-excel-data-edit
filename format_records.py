#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
サッカー記録ワークブック バッチ整形スクリプト (excel-data skill 準拠)

★このファイルがロジックの唯一の正本。Webアプリ(index.html)は実行時にこれを読み込むため、
  ロジックの修正はこのファイルだけ直せばよい(index.html 側に書き写す必要はない)。
"""
# redeploy: 2026-07-04 13:50
import sys, os, glob, re
from datetime import datetime
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import PatternFill
from copy import copy
from collections import Counter

# --- 全角カタカナ→半角カタカナ 変換(表記まとめのタブ名用) ---
_HALF = {}
_bf = "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン"
_bh = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ"
for _f, _h in zip(_bf, _bh):
    _HALF[_f] = _h
for _f, _h in zip("ァィゥェォッャュョ", "ｧｨｩｪｫｯｬｭｮ"):
    _HALF[_f] = _h
for _f, _b in zip("ガギグゲゴザジズゼゾダヂヅデドバビブベボ", "カキクケコサシスセソタチツテトハヒフヘホ"):
    _HALF[_f] = _HALF[_b] + "ﾞ"
for _f, _b in zip("パピプペポ", "ハヒフヘホ"):
    _HALF[_f] = _HALF[_b] + "ﾟ"
_HALF["ヴ"] = _HALF["ウ"] + "ﾞ"
_HALF["ー"] = "ｰ"; _HALF["・"] = "･"; _HALF["　"] = " "

def to_half_kana(s):
    return "".join(_HALF.get(ch, ch) for ch in str(s))

try:
    BASE = os.path.dirname(os.path.abspath(__file__))
except NameError:
    BASE = os.getcwd()
OUT  = os.path.join(BASE, "_processed")
LOGS = os.path.join(BASE, "_logs")
DELETE_KEIREKI = None
MATCH_DATE = None       # 試合日 "YYYY/MM/DD"。None(未指定)なら歳列は変更しない
DELETE_WEIGHT = None    # True なら表記シートの体重(kg)列を削除
AGE_NOTE = None         # 「歳」列下の注記文言。None ならデフォルト文言を使用
COLOR_NEW = False       # True なら新加入選手の行に背景色を付ける(表記・経歴シート)
NEW_SUMMER = None       # 夏の新加入とみなす下限 "YYYY-MM"(例 "2026-07")。None なら使わない
NEW_WINTER = None       # 冬の新加入とみなす下限 "YYYY-MM"(例 "2027-01")。None なら使わない
STRIP_JOSHI = False     # True なら全シート・シート名から「女子」の文字だけを機械的に削除する
FILL_SUMMER = "FFCCFFFF"  # 夏の新加入 = 水色
FILL_WINTER = "FFFFFF00"  # 冬の新加入 = 黄色
FILL_BDAY   = "FFFFCCCC"  # 試合当日が誕生日 = うすいピンク

def is_empty(v):
    return v is None or (isinstance(v, str) and v.strip() == "")

def jwidth(text):
    w = 0
    for ch in str(text):
        w += 2 if ord(ch) > 0x2E7F else 1
    return w

import unicodedata
def dispwidth(text):
    """実表示幅(半角=1/全角=2)。半角カタカナ等を正しく1と数える(jwidthは2に数える)。"""
    w = 0
    for ch in str(text):
        w += 2 if unicodedata.east_asian_width(ch) in ("F", "W") else 1
    return w

def age_on(bd_text, match_date):
    """生年月日文字列("yy/mm/dd"や"yyyy/mm/dd") と 試合日"YYYY-MM-DD" から満年齢(整数)を返す。
    2桁年は 00-29→2000年代 / 30-99→1900年代。計算できなければ None。"""
    try:
        parts = str(bd_text).strip().replace("-", "/").split("/")
        if len(parts) != 3:
            return None
        yy, mm, dd = int(parts[0]), int(parts[1]), int(parts[2])
        if yy < 100:
            yy = 2000 + yy if yy < 30 else 1900 + yy
        y2, m2, d2 = [int(x) for x in match_date.split("-")]
        age = y2 - yy - (1 if (m2, d2) < (mm, dd) else 0)
        return age if 0 <= age <= 120 else None
    except Exception:
        return None

def bday_md(bd_text):
    """生年月日文字列から (月, 日) を返す。取れなければ None。"""
    try:
        p = str(bd_text).strip().replace("-", "/").split("/")
        if len(p) != 3:
            return None
        return (int(p[1]), int(p[2]))
    except Exception:
        return None

def set_font_size(cell, size):
    f = copy(cell.font); f.size = size; cell.font = f

def set_shrink(cell):
    a = copy(cell.alignment); a.shrink_to_fit = True; cell.alignment = a

def read_grid(ws):
    return [list(row) for row in ws.iter_rows(values_only=True)]

def g(grid, r, c):
    if 1 <= r <= len(grid) and 1 <= c <= len(grid[r-1]):
        return grid[r-1][c-1]
    return None

def last_data_row(grid, c1, c2):
    last = 1
    for r in range(1, len(grid) + 1):
        row = grid[r-1]
        for c in range(c1, min(c2, len(row)) + 1):
            if not is_empty(row[c-1]):
                last = r; break
    return last

def col_empty(grid, c, r1, r2):
    for r in range(r1, r2 + 1):
        if not is_empty(g(grid, r, c)):
            return False
    return True

WIDTHS = {"節":10,"開催日":10,"H":3,"A":3,"ｽｺｱ":8,"スコア":8,"対戦相手":30,"退場":20,"NEWS":60}

def _is_note(v):
    """表外の注記セルか(縮小・書式変更してはいけない)。"""
    return isinstance(v, str) and ("用語説明" in v or v.lstrip().startswith("【"))

def fmt_season(ws, log):
    grid = read_grid(ws)
    last = last_data_row(grid, 1, 18)
    for cd in ws.column_dimensions.values():
        cd.hidden = False
    score_cols = [c for c in range(1, 19)
                  if isinstance(g(grid, 2, c), str) and g(grid, 2, c).strip().startswith("得点")]
    del_score = []
    if score_cols:
        start = score_cols[0]; block = list(range(start, start + 8))
        del_score = [block[i] for i in range(len(block) - 1, 2, -1) if col_empty(grid, block[i], 3, last)]
    del_empty = [c for c in range(1, 19) if is_empty(g(grid, 2, c)) and col_empty(grid, c, 2, last)]
    for c in sorted(set(del_score) | set(del_empty), reverse=True):
        lab = "得点空" if c in del_score else "空ヘッダー"
        log(f"  {get_column_letter(c)}({lab}) -> 削除")
        ws.delete_cols(c, 1)
    grid = read_grid(ws)
    fmax = max((c for c in range(1, 26) if not is_empty(g(grid, 2, c))), default=18)
    # フォント11pt + 縮小は「表の枠内」だけ。表外の注記(【用語説明】等)は触らない。
    tbl_last = max((r for r in range(3, last + 1) if not is_empty(g(grid, r, 1))), default=2)
    for row in ws.iter_rows(min_row=2, max_row=tbl_last, min_col=1, max_col=fmax):
        for cell in row:
            if _is_note(cell.value):
                continue
            set_font_size(cell, 11); set_shrink(cell)
    # 表外の注記(用語説明等)に残っている「縮小して全体を表示」を能動的に解除する
    for row in ws.iter_rows():
        for cell in row:
            if _is_note(cell.value) and cell.alignment.shrink_to_fit:
                a = copy(cell.alignment); a.shrink_to_fit = False; cell.alignment = a
                log(f"  注記 {cell.coordinate} の縮小を解除")
    for c in range(1, fmax + 1):
        h = g(grid, 2, c)
        h = h.strip() if isinstance(h, str) else h
        if h in WIDTHS:
            w = WIDTHS[h]
        elif isinstance(h, str) and (h.startswith("得点") or h.isdigit()):
            w = 20
        else:
            continue
        ws.column_dimensions[get_column_letter(c)].width = w
        log(f"  幅 {get_column_letter(c)}('{h}') -> {w}")

PLAY_POS = {"GK","DF","MF","FW"}

def fmt_appearance(ws, log):
    grid = read_grid(ws)
    H = 8
    maxc = max((len(r) for r in grid), default=0)
    last = last_data_row(grid, 1, maxc)
    # 左上のチーム名セル(結合 A1:C2 等)は列幅を広げず、必ず「縮小して全体を表示する」を有効化。
    # (長いチーム名がはみ出て切れるのを防ぐ。値は変えない=書式のみ)
    title = ws.cell(1, 1)
    if not is_empty(title.value):
        a = copy(title.alignment)
        a.shrink_to_fit = True
        a.wrap_text = False   # 縮小表示と折り返しは排他。折り返しは無効化する。
        title.alignment = a
        log(f"  チーム名 A1 に『縮小して全体を表示』を設定")
    # C列(名前): Excelのオートフィット(列境界ダブルクリック)相当の幅にする。
    # 狭めるの禁止=現在幅より必要幅が大きいときだけ広げる。
    # オートフィット幅 ≈ セルごとの「文字幅(全角=2/半角=1) × フォントpt ÷ 11」の最大値。
    #   (Excelの列幅単位はMDW≒7pxに基づき、この式で実測(例: 全角42×16pt→61)と一致する)
    need = 0.0
    for r in range(1, last + 1):
        cell = ws.cell(r, 3)
        v = cell.value
        if is_empty(v):
            continue
        sz = cell.font.size or 11
        need = max(need, jwidth(v) * sz / 11.0)
    if need:
        truew = {}
        for k, cd in list(ws.column_dimensions.items()):
            if cd.width is None: continue
            mn = cd.min or column_index_from_string(k); mx = cd.max or mn
            for x in range(mn, mx + 1): truew[x] = cd.width
        curC = truew.get(3, 8.43)
        target = min(round(need), 100)
        if target > curC + 1:
            ws.column_dimensions["C"].width = target
            log(f"  名前列C {round(curC,2)}->{target} (オートフィット相当に拡張)")
    def match_empty_2row(r1, r2):
        for r in (r1, r2):
            for c in range(H, maxc + 1):
                if not is_empty(g(grid, r, c)):
                    return False
        return True
    del_players = []
    r = 6
    while r <= last:
        pos = g(grid, r, 1)
        pos_s = pos.strip() if isinstance(pos, str) else pos
        if pos_s in PLAY_POS:
            if is_empty(g(grid, r, 2)) and match_empty_2row(r, r+1):
                del_players.append((r, g(grid, r, 3)))
            r += 2
        elif pos_s == "AC":
            # ACは記録が無ければ削除、あれば残す(監督は決して削除しない)
            if match_empty_2row(r, r+1):
                del_players.append((r, g(grid, r, 3)))
            r += 2
        else:
            r += 1
    for r, name in sorted(del_players, reverse=True):
        log(f"  記録ゼロ選手 行{r}-{r+1} '{name}' -> 2行削除")
        ws.delete_rows(r, 2)
    grid2 = read_grid(ws)
    maxc2 = max((len(r) for r in grid2), default=0)
    last2 = last_data_row(grid2, 1, maxc2)
    def match_unplayed(c):
        if not is_empty(g(grid2, 4, c)):
            return False
        for cc in (c, c+1):
            for r in range(6, last2 + 1):
                if not is_empty(g(grid2, r, cc)):
                    return False
        return True
    leftmost = None
    c = H
    while c <= maxc2:
        if match_unplayed(c):
            leftmost = c; break
        c += 2
    if leftmost is not None:
        cut = leftmost + 2
        if cut <= maxc2:
            n = maxc2 - cut + 1
            log(f"  未実施試合 {get_column_letter(cut)}:{get_column_letter(maxc2)} ({n}列) -> 削除")
            ws.delete_cols(cut, n)
    # 凡例(◎：フル出場…)の結合は指示外なので解除する(最終レイアウトで判定)
    g3 = read_grid(ws)
    legend_row = next((r for r in range(1, len(g3) + 1)
                       if isinstance(g(g3, r, 1), str) and "フル出場" in g(g3, r, 1)), None)
    if legend_row is not None:
        removed = 0
        for m in list(ws.merged_cells.ranges):
            if m.min_row == legend_row:
                ws.unmerge_cells(str(m)); removed += 1
        if removed:
            log(f"  凡例(行{legend_row})の結合を {removed}件 解除")
    # 監督・AC(全員)・退団(A列セルが黒ベタ塗り)の選手 の A・B結合を保持/付与。
    def _ab_merge(lr):
        bottom = lr + 1
        for m in list(ws.merged_cells.ranges):
            if m.min_col <= 2 and m.min_row <= lr <= m.max_row:
                bottom = max(bottom, m.max_row); ws.unmerge_cells(str(m))
        ws.merge_cells(start_row=lr, start_column=1, end_row=bottom, end_column=2)
        return bottom
    merge_rows = set()
    for r in range(1, len(g3) + 1):
        if str(g(g3, r, 1)).strip() in ("監督", "AC"):
            merge_rows.add(r)
    # 退団選手(A列セルが黒ベタ塗り)の位置行も対象
    for r in range(1, ws.max_row + 1):
        fl = ws.cell(r, 1).fill
        if fl is not None and fl.patternType == "solid":
            rgb = fl.fgColor.rgb if fl.fgColor is not None else None
            if isinstance(rgb, str) and rgb.upper().endswith("000000"):
                if str(g(g3, r, 1)).strip() in PLAY_POS:
                    merge_rows.add(r)
    for lr in sorted(merge_rows):
        b = _ab_merge(lr)
        log(f"  A・B結合 (A{lr}:B{b})")
    # 印刷範囲: 一番下を凡例行に。右端は内容のある最終列。
    if legend_row is not None:
        last_col = 1
        for r in range(1, legend_row + 1):
            for c in range(1, (len(g3[r-1]) if r <= len(g3) else 0) + 1):
                if not is_empty(g(g3, r, c)):
                    last_col = max(last_col, c)
        # 出場記録は「2列で1試合」。最新試合が右半分で切れないよう、試合ペアの右列まで含める。
        # (1) 試合ヘッダー(行3)の結合セルに最終列が含まれるなら、その結合の右端まで伸ばす
        for m in ws.merged_cells.ranges:
            if m.min_row <= 3 <= m.max_row and m.min_col <= last_col <= m.max_col:
                last_col = max(last_col, m.max_col)
        # (2) 試合列(H=8開始)の2列区切りで、最終列がペアの左列なら右列まで伸ばす
        if last_col >= H and (last_col - H) % 2 == 0:
            last_col += 1
        ws.print_area = f"A1:{get_column_letter(last_col)}{legend_row}"
        log(f"  印刷範囲 A1:{get_column_letter(last_col)}{legend_row}")

PANELS = [(2,25),(26,49),(50,73),(74,97)]
RIGHT_COL = {1:"Y", 2:"AW", 3:"BU", 4:"CS"}
FILLED_MIN = 40

def fmt_formation(ws, wb, log):
    grid = read_grid(ws)
    n = 0
    for r1, r2 in ((1,49),(50,97)):
        for c1, c2 in PANELS:
            cnt = 0
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    if not is_empty(g(grid, r, c)):
                        cnt += 1
                if cnt >= FILLED_MIN: break
            if cnt >= FILLED_MIN: n += 1
    log(f"  フォーメーション数 = {n}")
    if n == 0:
        log(f"  -> 空シート '{ws.title}' 削除"); wb.remove(ws); return
    if n <= 4:
        # 上段の下端を動的に決定。テンプレの「負傷」行が上段/下段に1つずつあるので、
        # その間隔=バンド高さ。上段の下端=1+バンド高さ → スタッツ(枠/CK)行まで含まれる。
        injuries = [r for r in range(1, len(grid) + 1)
                    if any(isinstance(g(grid, r, c), str) and g(grid, r, c).strip() == "負傷"
                           for c in (2, 26, 50, 74))]
        bottom = (1 + (injuries[1] - injuries[0])) if len(injuries) >= 2 else 49
        right = RIGHT_COL[n]
        ws.print_area = f"A1:{right}{bottom}"
        log(f"  -> 印刷範囲 A1:{right}{bottom}")
    else:
        log(f"  -> 5試合以上、印刷範囲は変更なし")

def fmt_hyoki(ws, log):
    grid = read_grid(ws)
    maxc = max((len(r) for r in grid), default=0)
    # 体重(kg)列の削除(オプション)。行2ヘッダーが「kg」の列を1つ削除する。
    if DELETE_WEIGHT:
        kg_col = None
        for c in range(1, maxc + 1):
            h = g(grid, 2, c)
            if isinstance(h, str) and h.strip() == "kg":
                kg_col = c; break
        if kg_col:
            log(f"  体重列 {get_column_letter(kg_col)}('kg') -> 削除")
            # 削除前に全列の実幅(範囲展開)を保存
            pre_w = {}
            for k, cd in list(ws.column_dimensions.items()):
                if cd.width is None:
                    continue
                mn = cd.min or column_index_from_string(k)
                mx = cd.max or mn
                for x in range(mn, mx + 1):
                    pre_w[x] = cd.width
            old_maxc = maxc
            ws.delete_cols(kg_col, 1)
            # 重要: openpyxl は列削除時に<col>(列幅)定義をずらさないため、
            #   削除後の各列にデータ追従した幅を手動で再割当する(そうしないと
            #   試/国籍などが右隣の幅を引き継いで広がる/狭まるバグになる)。
            for k in list(ws.column_dimensions.keys()):
                del ws.column_dimensions[k]
            for c in range(1, old_maxc):      # 削除後の有効列数 = old_maxc - 1
                src = c if c < kg_col else c + 1
                if src in pre_w:
                    ws.column_dimensions[get_column_letter(c)].width = pre_w[src]
            grid = read_grid(ws)
            maxc = max((len(r) for r in grid), default=0)
        else:
            log("  体重列(kg) が見つからないため削除なし")
    last = last_data_row(grid, 1, maxc)
    age_col = bd_col = None
    for c in range(1, maxc + 1):
        h = g(grid, 2, c)
        h = h.strip() if isinstance(h, str) else h
        if h == "歳": age_col = c
        elif h == "生年月日": bd_col = c
    if MATCH_DATE and age_col and bd_col:
        date_str = MATCH_DATE.replace("-", "/")
        _my, _mm, _md = [int(x) for x in MATCH_DATE.split("-")]
        bday_fill = PatternFill(patternType="solid", fgColor=FILL_BDAY)
        cnt_age = 0; cnt_bday = 0
        for r in range(3, last + 1):
            bd_v = g(grid, r, bd_col)
            if is_empty(bd_v):
                continue
            a = age_on(bd_v, MATCH_DATE)
            if a is not None:
                ws.cell(r, age_col).value = a   # 式ではなく計算済みの年齢(数値)を入れる
                cnt_age += 1
            # 試合日が誕生日(月日が一致)なら 歳・生年月日 をうすいピンクで塗る
            if bday_md(bd_v) == (_mm, _md):
                ws.cell(r, age_col).fill = bday_fill
                ws.cell(r, bd_col).fill = bday_fill
                cnt_bday += 1
        log(f"  歳列({get_column_letter(age_col)}) に {date_str} 時点の年齢(数値)を {cnt_age}件 設定 / 誕生日ハイライト {cnt_bday}件")
        note_text = str(AGE_NOTE if AGE_NOTE is not None else "※年齢は試合当日のもの").strip()
        if note_text:
            ws.cell(last + 1, age_col).value = note_text
            log(f"  注記 {get_column_letter(age_col)}{last + 1} に『{note_text}』を設定")
    elif age_col:
        log("  歳列: 試合日未指定のため変更なし")
    # 列幅(表記のみ): 狭めるの禁止。広げるのは文字が切れる(内容>現在幅)時だけ。タイトル(行1)は除外。
    # 重要: openpyxlは範囲指定された<col>(例 A-B共通幅)を持つ列の column_dimensions に
    #   アクセス/設定すると勝手に幅を書き換えてしまう。よって
    #   (1) 既存の範囲を展開して各列の"本当の現在幅"を求める
    #   (2) 実際に広げる列だけ column_dimensions を触る(それ以外は一切触らない=原本保持)
    DEFAULT_W = 8.43
    truew = {}
    for key, cd in list(ws.column_dimensions.items()):
        if cd.width is None:
            continue
        mn = cd.min or column_index_from_string(key)
        mx = cd.max or mn
        for ci in range(mn, mx + 1):
            truew[ci] = cd.width
    # Excelのオートフィット(列境界ダブルクリック)相当で「広げるか」を判断する。
    # 幅 ≈ セルごとの「文字幅(全角=2/半角=1) × フォントpt ÷ 11」の最大値。
    # 値は元データ(grid)から取得する=歳列に入れた数式や注記の文字数に引きずられない。
    for c in range(1, maxc + 1):
        need = 0.0
        for r in range(2, last + 1):
            v = g(grid, r, c)
            if is_empty(v):
                continue
            sz = ws.cell(r, c).font.size or 11
            need = max(need, jwidth(v) * sz / 11.0)
        if need == 0:
            continue
        cur = truew.get(c, DEFAULT_W)
        target = min(round(need), 100)
        if target > cur + 1:   # オートフィット必要幅が現在より大きい列だけ広げる。狭めない。
            ws.column_dimensions[get_column_letter(c)].width = target
            log(f"  幅 {get_column_letter(c)} {round(cur,2)}->{target} (オートフィット相当に拡張)")

def fmt_keireki(ws, log):
    """経歴シートの整形(削除しない場合)。値は変更せず、書式/幅/高さ/印刷のみ。
    - 印刷 A4->A3(用紙のみ)
    - A1: フォント15・太字
    - 枠内(2行目〜監督行 × A〜G列, 空セル含む): フォント12 + 縮小&折り返し 両方ON
    - 行の高さ 1行目〜監督行 = 30
    - 列幅 A5 B5 C50 D5 E6 F50 G200
    監督行が無ければ最終データ行(A〜G)を下端にする。
    """
    grid = read_grid(ws)
    # 監督行(A列=='監督')、無ければ最終データ行
    mr = next((r for r in range(1, len(grid) + 1)
               if str(g(grid, r, 1)).strip() == "監督"), None)
    if mr is None:
        mr = last_data_row(grid, 1, 7)
    if mr < 2:
        mr = 2
    # 印刷: A4(9)->A3(8) 用紙サイズのみ
    ws.page_setup.paperSize = 8
    log("  用紙 A4->A3")
    # A1: 15pt 太字
    a1 = ws.cell(1, 1)
    f = copy(a1.font); f.size = 15; f.bold = True; a1.font = f
    log("  A1 フォント15・太字")
    # 枠内(2..mr × A..G): フォント12 + 縮小&折り返し
    for r in range(2, mr + 1):
        for c in range(1, 8):
            cell = ws.cell(r, c)
            ff = copy(cell.font); ff.size = 12; cell.font = ff
            aa = copy(cell.alignment)
            aa.shrink_to_fit = True
            aa.wrap_text = True
            cell.alignment = aa
    log(f"  枠内(2〜{mr}行 × A〜G列) フォント12＋縮小＋折り返し")
    # 行の高さ 1..mr = 30
    for r in range(1, mr + 1):
        ws.row_dimensions[r].height = 30
    log(f"  行の高さ 1〜{mr} = 30")
    # 経歴(G列)が長く折り返して3行以上になる行は、行の高さを 30->50 にする。
    # 1行あたり容量(表示幅) = G幅(200) * 11 / フォント(12) ≒ 183。3行以上=表示幅>約367。
    import math
    kei_col = None
    for c in range(1, 8):
        h = g(grid, 2, c)
        if isinstance(h, str) and h.strip() == "経歴":
            kei_col = c
    if kei_col:
        cap = 200 * 11 / 12.0
        n50 = 0
        for r in range(3, mr + 1):
            v = g(grid, r, kei_col)
            if is_empty(v):
                continue
            lines = math.ceil(dispwidth(v) / cap)
            if lines >= 3:
                ws.row_dimensions[r].height = 50
                n50 += 1
        log(f"  経歴が3行以上の行を 行高50 に: {n50}件")
    # 列幅
    for col, w in {"A": 5, "B": 5, "C": 50, "D": 5, "E": 6, "F": 50, "G": 200}.items():
        ws.column_dimensions[col].width = w
    log("  列幅 A5 B5 C50 D5 E6 F50 G200")
    # 歳(D)列に「その日の年齢」式を入れる(試合日指定時のみ)。
    # 経歴には生年月日が無いため、表記シートの生年月日を「フルネーム」で参照して計算する。
    # ※値を変更してよいのはこの歳列だけ(安全チェックでも歳列のみ照合除外)。
    if MATCH_DATE:
        kf = kage = None
        for c in range(1, 8):
            h = g(grid, 2, c)
            h = h.strip() if isinstance(h, str) else h
            if h == "フルネーム": kf = c
            elif h == "歳": kage = c
        hy = next((w for w in ws.parent.worksheets if is_hyoki_sheet(w)), None)
        hf = hbd = None
        if hy is not None:
            for c in range(1, (hy.max_column or 0) + 1):
                v = hy.cell(2, c).value
                v = v.strip() if isinstance(v, str) else v
                if v == "フルネーム": hf = c
                elif v == "生年月日": hbd = c
        if kf and kage and hy is not None and hf and hbd:
            # 表記の 氏名->生年月日 マップを作り、経歴の歳に計算済み年齢(数値)を入れる
            name2bd = {}
            for r in range(3, (hy.max_row or 0) + 1):
                nm = hy.cell(r, hf).value
                bdv = hy.cell(r, hbd).value
                if nm not in (None, "") and bdv not in (None, ""):
                    name2bd[str(nm).strip()] = bdv
            _my, _mm, _md = [int(x) for x in MATCH_DATE.split("-")]
            bday_fill = PatternFill(patternType="solid", fgColor=FILL_BDAY)
            cnt = 0; cnt_bday = 0
            for r in range(3, mr + 1):
                if is_empty(g(grid, r, kage)) or is_empty(g(grid, r, kf)):
                    continue
                bd_v = name2bd.get(str(g(grid, r, kf)).strip())
                a = age_on(bd_v, MATCH_DATE)
                if a is not None:
                    ws.cell(r, kage).value = a
                    cnt += 1
                # 試合日が誕生日(月日が一致)なら、表記と同じうすいピンクで 歳 を塗る
                if bday_md(bd_v) == (_mm, _md):
                    ws.cell(r, kage).fill = bday_fill
                    cnt_bday += 1
            log(f"  歳列({get_column_letter(kage)}) に 年齢(数値)を {cnt}件 設定 / 誕生日ハイライト {cnt_bday}件")
        else:
            log("  歳列: 表記/フルネーム/生年月日 列が特定できず年齢は未設定")

def _row_set(ws, r, cmax=14):
    s = set()
    for c in range(1, cmax + 1):
        v = ws.cell(r, c).value
        if v not in (None, "") and str(v).strip() != "":
            s.add(str(v).strip())
    return s

def _cell(ws, r, c):
    v = ws.cell(r, c).value
    return str(v).strip() if v not in (None, "") else ""

def is_appearance_sheet(ws):
    if _cell(ws, 1, 4) == "出場記録":
        return True
    return _cell(ws, 4, 1) == "Pos" and _cell(ws, 4, 2) == "No" and _cell(ws, 4, 3) == "Name"

def is_season_sheet(ws):
    h = _row_set(ws, 2)
    return "節" in h and "開催日" in h and "対戦相手" in h

def is_hyoki_sheet(ws):
    return "統一表記" in _row_set(ws, 2)

def is_keireki_sheet(ws):
    h = _row_set(ws, 2)
    return "主な下部組織" in h and "経歴" in h

def is_formation_sheet(ws):
    return 90 <= ws.max_column <= 110

def _clean_tab(name, fallback="表記"):
    """Excelタブ名として使える形に整える(禁則文字除去・前後空白除去・31字まで)。"""
    name = str(name)
    for bad in ":\\/?*[]":
        name = name.replace(bad, "")
    name = name.strip()[:31]
    return name or fallback

def hyoki_tab_name(ws):
    """表記シートA1のチーム名(「(」の前)を取り出し、カタカナは半角化してタブ名にする。"""
    a1 = ws.cell(1, 1).value
    name = str(a1) if a1 not in (None, "") else ""
    idx = len(name)
    for br in ("（", "("):
        p = name.find(br)
        if p != -1:
            idx = min(idx, p)
    return _clean_tab(to_half_kana(name[:idx].strip()))

def copy_ws_into(src, dst_wb, title):
    """src ワークシートを dst_wb に title で複製(値+主要書式+列幅+結合を保持)。"""
    dst = dst_wb.create_sheet(title=title)
    # シート既定書式(既定列幅/既定行高)を引き継ぐ。
    # (既定列幅を引き継がないと、明示幅の無い列が標準8.43に変わってしまう)
    try:
        dst.sheet_format.defaultColWidth = src.sheet_format.defaultColWidth
        dst.sheet_format.baseColWidth = src.sheet_format.baseColWidth
        dst.sheet_format.defaultRowHeight = src.sheet_format.defaultRowHeight
    except Exception:
        pass
    sw = {}
    for k, cd in src.column_dimensions.items():
        if cd.width is None:
            continue
        mn = cd.min or column_index_from_string(k)
        mx = cd.max or mn
        for x in range(mn, mx + 1):
            sw[x] = cd.width
    for c, w in sw.items():
        dst.column_dimensions[get_column_letter(c)].width = w
    for idx, rd in src.row_dimensions.items():
        if rd.height is not None:
            dst.row_dimensions[idx].height = rd.height
    # 書式の写しは「写し元の書式番号の組 -> 写し先の書式番号の組」を覚えて使い回す(2026-11-18)。
    # 同じ書式を1マスごとに作り直すと合体の時間のほぼ全部を食うため。結果は1マスずつ写すのと同じ。
    style_memo = {}
    for row in src.iter_rows():
        for cell in row:
            if cell.value is None and not cell.has_style:
                continue
            nc = dst.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                key = tuple(cell._style)
                sa = style_memo.get(key)
                if sa is None:
                    nc.font = copy(cell.font)
                    nc.fill = copy(cell.fill)
                    nc.border = copy(cell.border)
                    nc.alignment = copy(cell.alignment)
                    nc.number_format = cell.number_format
                    nc.protection = copy(cell.protection)
                    style_memo[key] = copy(nc._style)
                else:
                    nc._style = copy(sa)
            if cell.hyperlink is not None:
                nc.hyperlink = copy(cell.hyperlink)
    for mc in list(src.merged_cells.ranges):
        dst.merge_cells(str(mc))
    # 見出しの固定・非表示の行列・条件付き書式も引き継ぐ(2026-11-10 合体機能で追加)
    try:
        dst.freeze_panes = src.freeze_panes
        for k, cd in src.column_dimensions.items():
            if cd.hidden:
                dst.column_dimensions[k].hidden = True
        for idx, rd in src.row_dimensions.items():
            if rd.hidden:
                dst.row_dimensions[idx].hidden = True
        for cf in src.conditional_formatting:
            for rule in cf.rules:
                dst.conditional_formatting.add(str(cf.sqref), rule)
        if src.sheet_properties.tabColor is not None:
            dst.sheet_properties.tabColor = copy(src.sheet_properties.tabColor)
    except Exception:
        pass
    if src.print_area:
        # src.print_area は「'元のシート名'!$A$1:$B$2」の形。新しいシート名で付け直すため範囲だけ渡す
        dst.print_area = [p.split("!")[-1] for p in str(src.print_area).split(",")]
    # ページ設定(用紙サイズ/向き/ページに合わせる/余白)を引き継ぎ、印刷レイアウトを元表記と同じにする
    try:
        dst.page_setup.orientation = src.page_setup.orientation
        dst.page_setup.paperSize = src.page_setup.paperSize
        dst.page_setup.fitToWidth = src.page_setup.fitToWidth
        dst.page_setup.fitToHeight = src.page_setup.fitToHeight
        dst.page_setup.scale = src.page_setup.scale
        if src.sheet_properties.pageSetUpPr is not None:
            dst.sheet_properties.pageSetUpPr = copy(src.sheet_properties.pageSetUpPr)
        dst.page_margins = copy(src.page_margins)
    except Exception:
        pass
    return dst

def add_hyoki_to_summary(wb, dst_wb, tab_name=None):
    """処理済み wb の表記シートを、まとめブック dst_wb に1タブ追加する。タブ名重複は連番。
    tab_name(ファイル名コード等)が渡ればそれを、無ければA1のチーム名を使う。"""
    ws = next((w for w in wb.worksheets if is_hyoki_sheet(w)), None)
    if ws is None:
        return None
    base = _clean_tab(tab_name) if (tab_name and str(tab_name).strip()) else hyoki_tab_name(ws)
    title = base
    i = 2
    while title in dst_wb.sheetnames:
        suffix = "_" + str(i)
        title = base[:31 - len(suffix)] + suffix
        i += 1
    dst = copy_ws_into(ws, dst_wb, title)
    _fit_summary_print(ws, dst)
    return title


def _fit_summary_print(src, dst):
    """表記まとめのタブの印刷を、元の表記シートと同じ「表だけを用紙1枚・真ん中」にそろえる(2026-11-30)。
    写したタブは空のマス(1000行目まで)にも元の文字の設定が付くため、Excel がそれを印刷範囲に数え、
    「1枚に収める」で表が豆粒になり白紙も付いていた。印刷範囲を表のある所だけに決めて防ぐ。"""
    if not dst.print_area:
        last_r = last_c = 0
        for row in dst.iter_rows():
            for c in row:
                filled = c.value not in (None, "")
                if not filled and c.has_style:
                    b = c.border
                    filled = any(getattr(b, s) is not None and getattr(b, s).style
                                 for s in ("left", "right", "top", "bottom"))
                    filled = filled or bool(c.fill is not None and c.fill.patternType)
                if filled:
                    last_r = max(last_r, c.row); last_c = max(last_c, c.column)
        if last_r and last_c:
            dst.print_area = f"A1:{get_column_letter(last_c)}{last_r}"
    try:
        dst.print_options.horizontalCentered = src.print_options.horizontalCentered
        dst.print_options.verticalCentered = src.print_options.verticalCentered
    except Exception:
        pass

# ============================================================
# 新加入選手の判定と着色
#   判定材料は経歴シートの「経歴」列。「〇〇代表(…)」は無視し、
#   残ったクラブのうち *最後の1件* の開始年月(=現所属クラブに入った時期)で判定する。
#
#   ★役職(A列 GK/DF/MF/FW/AC/監督)では絞り込まない。
#     監督・AC も新加入の色付け対象に含める(2026-08-25 ユーザー指定)。
#     選手だけに限定する条件を足さないこと。
# ============================================================
_CAREER_YM_RE = re.compile(r"(\d{1,2})\s*年\s*(\d{1,2})\s*月")


def split_career(text):
    """経歴セルを「括弧の外のカンマ」で1件ずつに分ける。
    括弧の中の読点(例:「25年8月-26年6月、バイエルンからのL」)では分けない。"""
    out, buf, depth = [], "", 0
    for ch in str(text):
        if ch in "(（":
            depth += 1
        elif ch in ")）":
            depth = max(0, depth - 1)
        if ch in ",、" and depth == 0:
            out.append(buf); buf = ""
        else:
            buf += ch
    out.append(buf)
    return [s.strip() for s in out if s.strip()]


def is_national_entry(entry):
    """「〇〇代表(…)」= 代表歴なら True。クラブ経歴として数えない。"""
    head = re.split(r"[(（]", str(entry), 1)[0]
    return "代表" in head


def entry_start_ym(entry):
    """経歴1件から開始年月 (年, 月) を返す。拾えなければ None。"""
    m = _CAREER_YM_RE.search(str(entry))
    if not m:
        return None
    y, mo = int(m.group(1)), int(m.group(2))
    if y < 100:
        y = 2000 + y if y < 70 else 1900 + y
    return (y, mo) if 1 <= mo <= 12 else None


def last_club_start(career_text):
    """代表歴を除いた「最後のクラブ経歴」の開始年月。"""
    clubs = [e for e in split_career(career_text) if not is_national_entry(e)]
    return entry_start_ym(clubs[-1]) if clubs else None


def _club_key(name):
    """クラブ名の比較用(全角/半角・空白の違いだけをそろえる)。"""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(name)))


def entry_club(entry):
    """経歴1件のクラブ名(括弧の前)。"""
    return re.split(r"[(（]", str(entry), 1)[0].strip()


def is_youth_promotion(career_text, youth_text):
    """下部組織からの昇格なら True(新加入として塗らない)。次のどちらかで昇格とみなす。
    (1) 代表歴を除いた経歴が全部同じ1クラブで、かつ「主な下部組織」の最後のクラブも同じ
        (2026-10-01 ユーザー指定)。例: 主な下部組織=ﾘｳﾞｧﾌﾟｰﾙ / 経歴=ﾘｳﾞｧﾌﾟｰﾙ(26年7月-)
    (2) 代表歴を除いた経歴が1件だけで、その開始が7月(=シーズン頭の7月1日からしかない)。
        主な下部組織が空欄・「不明」でも昇格とみなす(2026-10-27 ユーザー指定)。
        例: 主な下部組織=不明 / 経歴=ﾛﾝﾄﾞﾝ･ｼﾃｨ･ﾗｲｵﾈｾｽﾞ(26年7月-)"""
    entries = [e for e in split_career(career_text) if not is_national_entry(e)]
    if len(entries) == 1:
        ym = entry_start_ym(entries[0])
        if ym and ym[1] == 7:
            return True
    if is_empty(youth_text):
        return False
    youths = [s.strip() for s in re.split(r"[､、,，]", str(youth_text)) if s.strip()]
    clubs = [entry_club(e) for e in entries]
    if not youths or not clubs:
        return False
    keys = {_club_key(c) for c in clubs}
    return len(keys) == 1 and _club_key(youths[-1]) in keys


def parse_ym(s):
    """"YYYY-MM" / "YYYY/MM" -> (年, 月)。空・不正なら None。"""
    if s is None or str(s).strip() == "":
        return None
    try:
        p = str(s).strip().replace("/", "-").split("-")
        y, mo = int(p[0]), int(p[1])
        return (y, mo) if 1 <= mo <= 12 else None
    except Exception:
        return None


def _find_header_col(grid, maxc, label):
    for c in range(1, maxc + 1):
        h = g(grid, 2, c)
        if isinstance(h, str) and h.strip() == label:
            return c
    return None


def detect_new_players(wb, log=None):
    """経歴シートを読み {フルネーム: "summer" / "winter"} を返す。
    経歴シートを削除する設定でも判定できるよう、削除より *前* に呼ぶこと。"""
    if not COLOR_NEW:
        return {}
    cuts = []
    w_cut, s_cut = parse_ym(NEW_WINTER), parse_ym(NEW_SUMMER)
    if w_cut:
        cuts.append((w_cut, "winter"))
    if s_cut:
        cuts.append((s_cut, "summer"))
    if not cuts:
        if log:
            log("  [新加入] 区切りの年月が未指定のため色付けしません")
        return {}
    cuts.sort(key=lambda x: x[0], reverse=True)   # 遅い区切りから判定
    ws = next((w for w in wb.worksheets if is_keireki_sheet(w)), None)
    if ws is None:
        if log:
            log("  [新加入] 経歴シートが無いため判定できません")
        return {}
    grid = read_grid(ws)
    maxc = max((len(r) for r in grid), default=0)
    name_col = _find_header_col(grid, maxc, "フルネーム")
    kei_col = _find_header_col(grid, maxc, "経歴")
    if not (name_col and kei_col):
        if log:
            log("  [新加入] 経歴シートの『フルネーム』『経歴』列が見つからず判定できません")
        return {}
    youth_col = _find_header_col(grid, maxc, "主な下部組織")   # 無ければ(1)の判定だけ使わない
    last = last_data_row(grid, 1, maxc)
    marks, names = {}, {"summer": [], "winter": []}
    promoted = []
    for r in range(3, last + 1):
        nm, cv = g(grid, r, name_col), g(grid, r, kei_col)
        if is_empty(nm) or is_empty(cv):
            continue
        ym = last_club_start(cv)
        if ym is None:
            continue
        for cut, kind in cuts:
            if ym >= cut:
                if is_youth_promotion(cv, g(grid, r, youth_col) if youth_col else None):
                    promoted.append(str(nm).strip())   # 区切り以降でも、昇格は塗らない
                    break
                marks[str(nm).strip()] = kind
                names[kind].append(str(nm).strip())
                break
    if log:
        log("  [新加入] 夏(水色) %d人 / 冬(黄色) %d人"
            % (len(names["summer"]), len(names["winter"])))
        for kind, lab in (("summer", "夏"), ("winter", "冬")):
            if names[kind]:
                log("    " + lab + ": " + "、".join(names[kind]))
        if promoted:
            log("    下部組織からの昇格のため塗らない: " + "、".join(promoted))
    return marks


def _hyoki_fill_last_col(ws):
    """表記シートで塗る右端の列(見出し・データがある一番右の列)。"""
    grid = read_grid(ws)
    maxc = max((len(r) for r in grid), default=0)
    last = last_data_row(grid, 1, maxc)
    lastc = 0
    for c in range(1, maxc + 1):
        for r in range(2, last + 1):
            if not is_empty(g(grid, r, c)):
                lastc = c
                break
    return lastc


def apply_new_colors(wb, marks, log):
    """表記・経歴シートの該当行を塗る(セルの値は一切変えない)。"""
    if not marks:
        return
    fills = {"summer": PatternFill(patternType="solid", fgColor=FILL_SUMMER),
             "winter": PatternFill(patternType="solid", fgColor=FILL_WINTER)}
    for ws in wb.worksheets:
        if is_hyoki_sheet(ws):
            cmax = _hyoki_fill_last_col(ws)
        elif is_keireki_sheet(ws):
            cmax = 7          # 経歴シートは A〜G 列
        else:
            continue
        grid = read_grid(ws)
        gmax = max((len(r) for r in grid), default=0)
        name_col = _find_header_col(grid, gmax, "フルネーム")
        if not name_col or cmax < 1:
            log("  [新加入] %s: 『フルネーム』列が見つからず着色を見送り" % ws.title)
            continue
        last = last_data_row(grid, 1, gmax)
        hit, seen = 0, set()
        for r in range(3, last + 1):
            nm = g(grid, r, name_col)
            if is_empty(nm):
                continue
            kind = marks.get(str(nm).strip())
            if not kind:
                continue
            for c in range(1, cmax + 1):
                cell = ws.cell(r, c)
                cur = cell.fill
                # 誕生日ハイライト(うすいピンク)は上書きせず残す
                if cur is not None and cur.patternType == "solid" \
                        and str(getattr(cur.fgColor, "rgb", "")).upper() == FILL_BDAY:
                    continue
                cell.fill = fills[kind]
            hit += 1
            seen.add(str(nm).strip())
        log("  [新加入] %s: %d行を着色(A〜%s列)"
            % (ws.title, hit, get_column_letter(cmax)))
        miss = [n for n in marks if n not in seen]
        if miss:
            log("    ※名前が見つからなかった人: " + "、".join(miss))


# ============================================================
# 「女子」カット(オプション)
#   データベース登録上「女子」を付けて区別しているだけで、納品時は不要という
#   ユーザー要望(2026-08-27)。全シート・シート名の「女子」という文字だけを
#   機械的に削除する(前後の文脈は問わない)。
#   ★値を変える処理のため、安全チェック(process_checked の値不変照合)よりも
#     前に実行する。歳列の例外と違い列単位では表現できない(全シート・全セル
#     が対象になりうる)ため、スナップショットを撮る前に済ませる方式にした。
# ============================================================
def strip_joshi_text(s):
    """文字列から「女子」を除去し、できた余分な空白を詰める。
    変更が無ければ (元の文字列, False)、あれば (新しい文字列, True) を返す。"""
    if not isinstance(s, str) or "女子" not in s:
        return s, False
    new = s.replace("女子", "")
    new = re.sub(r"[ 　]+", " ", new).strip()
    return new, True


def strip_joshi(wb, log):
    """全ワークシートのシート名・全セルの文字列から「女子」を削除する。"""
    n_tabs = n_cells = 0
    titles = {ws.title for ws in wb.worksheets}
    for ws in wb.worksheets:
        new_title, changed = strip_joshi_text(ws.title)
        if changed:
            if new_title and new_title not in titles:
                titles.discard(ws.title); titles.add(new_title)
                log(f"  [女子カット] シート名『{ws.title}』-> 『{new_title}』")
                ws.title = new_title
                n_tabs += 1
            else:
                log(f"  [女子カット] シート名『{ws.title}』は変更後の名前が使えないため据え置き")
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and "女子" in cell.value:
                    new_val, _ = strip_joshi_text(cell.value)
                    cell.value = new_val
                    n_cells += 1
    log(f"  [女子カット] シート名 {n_tabs}件 / セル {n_cells}件 を変更")


def process_wb(wb, log):
    # 経歴シートを削除する設定でも判定できるよう、最初に新加入を見定める
    new_marks = detect_new_players(wb, log)
    for ws in list(wb.worksheets):
        t = ws.title
        if is_appearance_sheet(ws):
            log(f"[§A 出場記録] {t}"); fmt_appearance(ws, log)
        elif is_season_sheet(ws):
            log(f"[§B シーズン] {t}"); fmt_season(ws, log)
        elif is_hyoki_sheet(ws):
            log(f"[§D 表記] {t}"); fmt_hyoki(ws, log)
        elif is_keireki_sheet(ws):
            if DELETE_KEIREKI:
                log(f"[§E 経歴] {t} -> 削除"); wb.remove(ws)
            else:
                log(f"[§E 経歴] {t} -> 整形保持"); fmt_keireki(ws, log)
        elif is_formation_sheet(ws):
            log(f"[§C フォーメーション] {t}"); fmt_formation(ws, wb, log)
        else:
            log(f"[--] {t} -> 対象外シート、スキップ")
    apply_new_colors(wb, new_marks, log)
    return wb

def _exempt_cols(ws):
    # 試合日指定時、値変更を許可する列=表記/経歴シートの「歳」列のみ。
    if MATCH_DATE and (is_hyoki_sheet(ws) or is_keireki_sheet(ws)):
        for c in range(1, (ws.max_column or 0) + 1):
            v = ws.cell(2, c).value
            if isinstance(v, str) and v.strip() == "歳":
                return {c}
    return set()

def _sheet_values(ws):
    exempt = _exempt_cols(ws)
    c = Counter()
    for row in ws.iter_rows(values_only=True):
        for idx, v in enumerate(row, start=1):
            if idx in exempt:
                continue
            if v is not None and not (isinstance(v, str) and v.strip() == ""):
                c[str(v)] += 1
    return c

def snapshot_values(wb):
    return {ws.title: _sheet_values(ws) for ws in wb.worksheets}

def verify_no_value_change(before, wb):
    problems = []
    for ws in wb.worksheets:
        base = before.get(ws.title)
        if base is None:
            problems.append(f"シート『{ws.title}』が元ファイルに無い(追加されている)")
            continue
        extra = _sheet_values(ws) - base
        if extra:
            problems.append(f"シート『{ws.title}』で値の変更/追加を検知: {list(extra.items())[:5]}")
    return problems

def process_checked(wb, log):
    if STRIP_JOSHI:
        strip_joshi(wb, log)
    before = snapshot_values(wb)
    process_wb(wb, log)
    problems = verify_no_value_change(before, wb)
    if problems:
        raise ValueError("安全チェック失敗（セル値の変更を検知したため中止）: " + " / ".join(problems))
    log("  ✔ 安全チェック合格：セルの値は不変（削除・書式のみ）")
    return wb

# ============================================================
# 公式戦＋リーグ戦の合体(2026-11-10 追加)
#   手作業でやっていた「公式戦ファイルを土台に、表記をリーグ戦のものに差し替え、
#   リーグ戦のシーズン記録・出場記録を『ﾌﾟﾚﾐｱ…』の名前で差し込み、
#   最後に経歴(プレミアは選手表のタブ)を置く」を自動化する。
#   ★値は1つも書き換えない。シートを写して並べ替えるだけ。
#     出力前に全シートを写し元と1セルずつ照合し、違いがあれば中止する。
# ============================================================
# リーグ戦ファイルの大会名 -> シート名の頭に付ける呼び名(上から順に「含むか」で判定)
LEAGUE_PREFIX = [
    ("プレミアリーグ", "ﾌﾟﾚﾐｱ"),
    ("ラ・リーガ", "ﾘｰｶﾞ"),
    ("ラリーガ", "ﾘｰｶﾞ"),        # 「リーガ」単独だとブンデスリーガも当たるため使わない
]
# 上の2つ以外の大会はすべて「ﾘｰｸﾞ」で統一する(2026-11-18 持ち主指定。
# 大会名をそのまま付けるとエールディヴィジ等でタブ名が31文字に収まらず切れていたため)
LEAGUE_PREFIX_OTHER = "ﾘｰｸﾞ"
# 過去の配置図の並び: リーグ戦 -> 欧州大会 -> 国内カップ(その他)
EURO_CODES = {"UCL", "CL", "UEL", "EL", "UECL", "ECL", "UWCL", "WCL"}


def _first_sheet(wb, pred):
    return next((w for w in wb.worksheets if pred(w)), None)


def is_roster_book(wb):
    """選手表(プレミアの経歴ファイル)か。記録シートが無く、2行目に『統一表記』『選手紹介』を持つタブがある本。"""
    if any(is_season_sheet(w) or is_appearance_sheet(w) for w in wb.worksheets):
        return False
    return any({"統一表記", "選手紹介"} <= _row_set(w, 2, 20) for w in wb.worksheets)


def competition_name(wb):
    """表記(無ければシーズン記録)のA1『ﾁｰﾑ ( 26/27 大会名 )』から大会名を返す。公式戦なら ""。"""
    ws = _first_sheet(wb, is_hyoki_sheet) or _first_sheet(wb, is_season_sheet)
    if ws is None:
        return None
    a1 = str(ws.cell(1, 1).value or "")
    m = re.search(r"[（(](.*)[)）]", a1)
    if not m:
        return ""
    inner = re.sub(r"\d{2,4}\s*/\s*\d{2,4}", "", m.group(1))
    return inner.strip(" 　")


def team_name(wb):
    """表記A1の「(」より前=チーム名(全角のまま)。"""
    ws = _first_sheet(wb, is_hyoki_sheet) or _first_sheet(wb, is_season_sheet)
    a1 = str(ws.cell(1, 1).value or "") if ws is not None else ""
    return re.split(r"[（(]", a1, 1)[0].strip(" 　")


def classify_book(wb):
    """'roster'(選手表) / 'league'(リーグ戦) / 'official'(公式戦) / 'other' を返す。"""
    if is_roster_book(wb):
        return "roster"
    comp = competition_name(wb)
    if comp is None:
        return "other"
    return "league" if comp else "official"


def league_prefix(comp, log=None):
    for key, pre in LEAGUE_PREFIX:
        if key in str(comp):
            return pre
    return LEAGUE_PREFIX_OTHER


def _formation_key(title, idx, league_titles, comp_order):
    if title in league_titles:
        grp = 0
    else:
        m = re.match(r"[A-Za-z]+", title)
        grp = 1 if (m and m.group(0).upper() in EURO_CODES) else 2
    comp = re.split(r"[\s(（]", title, 1)[0]
    num = re.search(r"[(（]\s*(\d+)\s*[)）]", title)
    return (grp, comp_order.setdefault(comp, idx), int(num.group(1)) if num else 0, idx)


def _cell_map(ws):
    return {(c.row, c.column): c.value for row in ws.iter_rows() for c in row
            if not is_empty(c.value)}


def merged_file_name(label, code, wb):
    """合体ファイルの名前。label は頭に付ける文字(リーグ戦なら画面側で "MD10" を作って渡す。
    カップ戦などは「FA杯3回戦」のような自由入力がそのまま来る)。空なら「略号_合体」。"""
    lab = str(label).strip() if label not in (None, "") else ""
    for bad in '\\/:*?"<>|':
        lab = lab.replace(bad, "")
    if lab:
        return f"{lab}_{team_name(wb) or code}データ.xlsx"
    return f"{code}_合体.xlsx"


PAPER_NAMES = {8: "A3", 9: "A4", 11: "A5", 1: "レター", 5: "リーガル"}


def ensure_a3(ws, log):
    """選手表のタブは必ずA3で印刷する(2026-11-17)。A3以外(A4・未設定など)ならA3に直す。値は変えない。"""
    cur = ws.page_setup.paperSize
    try:
        cur = int(cur) if cur not in (None, "") else None
    except (TypeError, ValueError):
        cur = None
    if cur == 8:
        log(f"  印刷設定『{ws.title}』: A3 を確認")
        return False
    ws.page_setup.paperSize = 8
    before = PAPER_NAMES.get(cur, "未設定" if cur is None else f"番号{cur}")
    log(f"  印刷設定『{ws.title}』: {before} -> A3 に修正")
    return True


def apply_roster_match_day(ws, log):
    """選手表のタブを試合当日に合わせる(2026-11-25)。
    (1) Age の式(開いた日の年齢)を、表記・経歴と同じく試合当日の年齢(数値)に置き換える
    (2) 試合当日が誕生日の人の Age・生年月日 を、表記と同じうすいピンクで塗る
    対象は見出しの下〜A列に「監督」と出る最初の行まで(その下は退団者などの控えなので触らない)。
    A列が「永」(永久欠番)の行も触らない。書き換えたマス {(行, 列): 年齢} を返す(照合で使う)。"""
    changed = {}
    if not MATCH_DATE:
        return changed
    _my, _mm, _md = [int(x) for x in MATCH_DATE.split("-")]
    maxr, maxc = ws.max_row or 0, ws.max_column or 0
    age_col = bd_col = None
    for c in range(1, maxc + 1):
        h = _cell(ws, 2, c)
        if h in ("Age", "歳") and age_col is None: age_col = c
        elif h == "生年月日" and bd_col is None: bd_col = c
    if not (age_col and bd_col):
        log(f"  ⚠ 選手表『{ws.title}』: Age/生年月日 の列が見つからず、年齢の置き換えと誕生日ハイライトを見送り")
        return changed
    end = next((r for r in range(3, maxr + 1) if "監督" in _cell(ws, r, 1)), None)
    if end is None:
        log(f"  ⚠ 選手表『{ws.title}』: 監督の行が見つからず、年齢の置き換えと誕生日ハイライトを見送り")
        return changed
    fill = PatternFill(patternType="solid", fgColor=FILL_BDAY)
    n = 0
    unread = []
    for r in range(3, end + 1):
        if _cell(ws, r, 1) == "永":
            continue
        v = ws.cell(r, bd_col).value
        if is_empty(v):
            continue
        # 選手表の生年月日は「日付」と「文字(82/03/26)」が混ざっている
        bd = f"{v.year}/{v.month}/{v.day}" if hasattr(v, "month") else v
        a = age_on(bd, MATCH_DATE)
        if a is None:
            unread.append(f"{get_column_letter(bd_col)}{r}")
        elif not is_empty(ws.cell(r, age_col).value):
            ws.cell(r, age_col).value = a
            changed[(r, age_col)] = a
        if bday_md(bd) == (_mm, _md):
            ws.cell(r, age_col).fill = copy(fill)
            ws.cell(r, bd_col).fill = copy(fill)
            n += 1
    log(f"  選手表『{ws.title}』 Age({get_column_letter(age_col)}列) を {MATCH_DATE.replace('-', '/')} 時点の年齢(数値)に {len(changed)}件 置き換え / 誕生日ハイライト {n}件")
    if unread:
        log(f"  ⚠ 選手表『{ws.title}』: 生年月日を読めず年齢を置き換えていません -> " + "、".join(unread))
    return changed


def _is_formation_only(w):
    """配置図だけを拾う。種類の判定は process_wb と同じ優先順位(出場記録 > シーズン > 表記 > 経歴 > 配置図)。
    出場記録は列が多く「配置図」の条件にも当たるため、先に除いてから拾う。"""
    return not (is_appearance_sheet(w) or is_season_sheet(w) or is_hyoki_sheet(w)
                or is_keireki_sheet(w)) and is_formation_sheet(w)


def _league_formation_titles(wb):
    """リーグ戦ファイルが無いとき用: 配置図の見出し『25/26 大会名 第N節』から、国内リーグの配置図のシート名を拾う。
    欧州大会(CL過去 など)と、見出しにカップ・杯・フェーズ・グループを含むものは除く。"""
    out = set()
    for w in wb.worksheets:
        if not _is_formation_only(w):
            continue
        m = re.match(r"[A-Za-z]+", w.title)
        if m and m.group(0).upper() in EURO_CODES:
            continue
        heads = [c.value for c in w[2] if isinstance(c.value, str)]
        if any(re.search(r"[\s　]第\s*\d+\s*節", h) and not re.search(r"カップ|杯|フェーズ|グループ", h)
               for h in heads):
            out.add(w.title)
    return out


def finish_team(off, roster_wbs, code, log):
    """ファイルが1つだけのチームの仕上げ(2026-11-25)。合体と同じ並び・選手表の差し込みにする。
    リーグ戦のシーズン記録・出場記録を差し込まず、表記も差し替えないところだけが合体と違う。"""
    return merge_team(off, None, roster_wbs, code, log)


def merge_team(off, lea, roster_wbs, code, log):
    """加工済みの 公式戦wb(off) と リーグ戦wb(lea) を1冊にする。off を土台に書き換えて返す。
    lea が None なら合体せず、off だけを同じ形に仕上げる(finish_team)。
    roster_wbs: 選手表wbのリスト(空なら経歴シートを使う)。"""
    single = lea is None
    if single:
        log("[仕上げ] ファイルが1つだけのため、リーグ戦の記録は差し込まず、合体と同じ形に整える")
    else:
        comp = competition_name(lea)
        pre = league_prefix(comp, log)
        log(f"[合体] 大会『{comp}』 -> 頭に『{pre}』")
    o_season = _first_sheet(off, is_season_sheet)
    o_app = _first_sheet(off, is_appearance_sheet)
    o_hyoki = _first_sheet(off, is_hyoki_sheet)
    if not single:
        l_season = _first_sheet(lea, is_season_sheet)
        l_app = _first_sheet(lea, is_appearance_sheet)
        l_hyoki = _first_sheet(lea, is_hyoki_sheet)
        miss = [n for n, w in (("公式戦のシーズン記録", o_season), ("公式戦の出場記録", o_app),
                               ("リーグ戦のシーズン記録", l_season), ("リーグ戦の出場記録", l_app),
                               ("リーグ戦の表記", l_hyoki)) if w is None]
        if miss:
            raise ValueError("合体できません(見つからないシート): " + "、".join(miss))
    # 照合用に「出力シート名 -> 写し元の値」を控える
    expect = []   # (出力シート名, 写し元の値)
    # 経歴: 選手表に該当タブがあればそれを使い経歴シートは消す。無ければ公式戦の経歴を残す
    r_ws = None
    for rwb in roster_wbs or []:
        r_ws = next((w for w in rwb.worksheets if w.title.strip().upper() == str(code).strip().upper()), None)
        if r_ws is not None:
            break
    if roster_wbs and r_ws is None:
        log(f"  ⚠ 選手表に『{code}』のタブが見つからないため、{'元' if single else '公式戦'}の経歴シートを使います")
    o_keireki = [w for w in off.worksheets if is_keireki_sheet(w)]
    # ---- 土台(公式戦)のシートを仕分ける ----
    keep_formations = [w for w in off.worksheets if _is_formation_only(w)]
    others = [w for w in off.worksheets
              if w not in keep_formations and w not in (o_season, o_app, o_hyoki) and w not in o_keireki]
    # ---- リーグ戦のシートを写す ----
    if single:
        new_season = new_app = None
        new_hyoki = o_hyoki
        expect += [(w.title, _cell_map(w)) for w in (o_hyoki,) if w is not None]
    else:
        s_title = _clean_tab(pre + to_half_kana(l_season.title))
        a_title = _clean_tab(pre + to_half_kana(l_app.title))
        hy_title = o_hyoki.title if o_hyoki is not None else l_hyoki.title
        if o_hyoki is not None:
            off.remove(o_hyoki)
        new_season = copy_ws_into(l_season, off, s_title)
        new_app = copy_ws_into(l_app, off, a_title)
        new_hyoki = copy_ws_into(l_hyoki, off, hy_title)
        log(f"  リーグ戦『{l_season.title}』->『{new_season.title}』 / 『{l_app.title}』->『{new_app.title}』を差し込み")
        log(f"  表記をリーグ戦のものに差し替え『{new_hyoki.title}』")
        expect += [(new_season.title, _cell_map(l_season)), (new_app.title, _cell_map(l_app)),
                   (new_hyoki.title, _cell_map(l_hyoki))]
    expect += [(w.title, _cell_map(w)) for w in [o_season, o_app] + keep_formations + others if w is not None]
    # 経歴
    tail = []
    if r_ws is not None:
        for w in o_keireki:
            off.remove(w)
            log(f"  経歴シート『{w.title}』-> 削除(選手表を使うため)")
        t = copy_ws_into(r_ws, off, _clean_tab(r_ws.title))
        tail.append(t)
        src = _cell_map(r_ws)
        log(f"  選手表のタブ『{r_ws.title}』を最後尾に差し込み")
        ensure_a3(t, log)
        ages = apply_roster_match_day(t, log)
        # 照合の例外は「見出しが Age(歳) の列で、写し元にも値があったマス」だけ。ほかは1マスも違ってはいけない
        for (r, c), a in ages.items():
            if r < 3 or str(src.get((2, c), "")).strip() not in ("Age", "歳") or (r, c) not in src:
                raise ValueError(f"安全チェック失敗（選手表『{t.title}』の Age 以外 {get_column_letter(c)}{r} を書き換えようとしたため中止）")
            src[(r, c)] = a
        expect.append((t.title, src))
    else:
        tail += o_keireki
        expect += [(w.title, _cell_map(w)) for w in o_keireki]
        if o_keireki:
            log(f"  経歴シート『{o_keireki[0].title}』を最後尾に残す")
        else:
            log("  ⚠ 経歴シートも選手表のタブも無いため、経歴なしで出力します")
    # ---- 過去の配置図の並べ替え(リーグ -> 欧州 -> 国内カップ) ----
    if single:
        league_titles = _league_formation_titles(off)
    else:
        league_titles = {w.title for w in lea.worksheets if _is_formation_only(w)}
    order = {}
    if single and keep_formations and not league_titles:
        log("  ⚠ 国内リーグの配置図を見分けられなかったため、配置図の並びは元のまま")
    else:
        keep_formations = sorted(keep_formations,
                                 key=lambda w: _formation_key(w.title, keep_formations.index(w), league_titles, order))
    if keep_formations:
        log("  配置図の並び: " + " / ".join(w.title for w in keep_formations))
    final = [w for w in [o_season, new_season, o_app, new_app] + keep_formations + [new_hyoki] + others + tail
             if w is not None]
    off._sheets = final
    for i, w in enumerate(off.worksheets):
        w.sheet_view.tabSelected = (i == 0)
    off.active = 0
    # ---- 照合 ----
    verify_merge(off, expect, [w.title for w in final])
    note = f"（選手表の Age {len(ages)}件だけは試合当日の年齢）" if r_ws is not None and ages else ""
    log(f"  ✔ {'仕上げ' if single else '合体'}の照合に合格: {len(final)}シート・全セルの値が写し元と一致{note}")
    return off


def verify_merge(wb, expect, titles):
    probs = []
    if len(set(titles)) != len(titles) or len(set(wb.sheetnames)) != len(wb.sheetnames):
        probs.append(f"同じシートが二重に並んでいる: {titles}")
    if wb.sheetnames != titles:
        probs.append(f"シートの並びが想定と違う: {wb.sheetnames}")
    names = [t for t, _ in expect]
    if sorted(names) != sorted(wb.sheetnames):
        probs.append(f"シートの数が合わない: 出力{len(wb.sheetnames)} / 写し元{len(names)}")
    for t, src in expect:
        if t not in wb.sheetnames:
            probs.append(f"『{t}』が出力に無い"); continue
        got = _cell_map(wb[t])
        if got != src:
            diff = [k for k in set(got) | set(src) if got.get(k) != src.get(k)]
            probs.append(f"『{t}』の値が写し元と{len(diff)}か所違う(例 {sorted(diff)[:3]})")
    if probs:
        raise ValueError("安全チェック失敗（合体・仕上げで値の違いを検知したため中止）: " + " / ".join(probs))


def process(path, log):
    return process_checked(openpyxl.load_workbook(path), log)

def resolve_keireki():
    if "--delete-keireki" in sys.argv: return True
    if "--keep-keireki" in sys.argv:   return False
    try:
        ans = input("「経歴」シートを削除しますか? [y=削除 / N=保持] : ").strip().lower()
    except EOFError:
        ans = ""
    return ans in ("y", "yes")

def processed_name(name):
    base, ext = os.path.splitext(name)
    return base + "_processed" + (ext or ".xlsx")

def run(inputs, delete_keireki, progress=None):
    global DELETE_KEIREKI
    DELETE_KEIREKI = delete_keireki
    def emit(s):
        (progress or (lambda x: print(x, flush=True)))(s)
    files = []; base = None
    for p in inputs:
        if os.path.isdir(p):
            base = p
            files += sorted(glob.glob(os.path.join(p, "*.xlsx")))
        elif p.lower().endswith(".xlsx"):
            files.append(p)
    files = [f for f in files if not os.path.basename(f).startswith("~$")]
    if not files:
        emit("対象の .xlsx が見つかりませんでした。")
        return None, []
    if base is None:
        base = os.path.dirname(os.path.abspath(files[0]))
    out_dir = os.path.join(base, "_processed")
    logs_dir = os.path.join(base, "_logs")
    os.makedirs(out_dir, exist_ok=True); os.makedirs(logs_dir, exist_ok=True)
    emit("経歴シート: " + ("削除" if delete_keireki else "保持"))
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    results = []
    for f in files:
        name = os.path.basename(f)
        if os.path.dirname(os.path.abspath(f)) == os.path.abspath(out_dir):
            continue
        lines = []
        def log(s, lines=lines): lines.append(s); emit(s)
        emit(f"\n===== {name} =====")
        try:
            wb = process(f, log)
            out_name = processed_name(name)
            wb.save(os.path.join(out_dir, out_name))
            log(f"保存 -> _processed/{out_name}")
            results.append((name, "OK"))
        except Exception as e:
            log(f"!! エラー: {e}")
            results.append((name, f"ERROR: {e}"))
        with open(os.path.join(logs_dir, f"{name}.{stamp}.log"), "w", encoding="utf-8") as fp:
            fp.write("\n".join(lines))
    ok = sum(1 for _, s in results if s == "OK")
    emit(f"\n完了: {ok}/{len(results)} ファイル処理。出力先: {out_dir}")
    return out_dir, results

def main():
    inputs = [a for a in sys.argv[1:] if not a.startswith("-")]
    if not inputs:
        inputs = [BASE]
    run(inputs, resolve_keireki())

if __name__ == "__main__":
    main()
