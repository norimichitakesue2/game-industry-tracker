# -*- coding: utf-8 -*-
"""
サイト全体の「鮮度」管理。

- 各シートの内容ハッシュを隠しシート「_鮮度管理」に記録し、内容が変わった日を「最終変更日」として残す。
  （どのタスクが更新しても xlsx_to_mdhtml.py から呼ばれるので、変更日が自動で記録される）
- シートごとの期限（日数）と、行ごとの期限（作品ウォッチ・企業・トレンドの「最終更新日/更新日」列）で期限切れを判定。
- 日次ニュースによく出るのに作品ウォッチに無いIP（網羅性の穴）も洗い出す。
- docs/98-freshness.html（鮮度チェック）を出力。
- `python3 scripts/freshness.py --plan 12` で、鮮度スイープタスク用の作業リスト(JSON)を出す。
"""
import hashlib, html, json, re, subprocess, sys
from collections import Counter
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font

REPO_ROOT = Path(__file__).resolve().parent.parent
XLSX_PATH = REPO_ROOT / "master" / "ゲーム業界・時事情報収集.xlsx"
DOCS_DIR = REPO_ROOT / "docs"
STATE_SHEET = "_鮮度管理"
JST = timezone(timedelta(hours=9))

def today():
    return datetime.now(JST).date()

# シート名: (種別, シート期限日数, 行期限日数 or None, 行の日付列, 担当タスク)
#  種別 log=追記型 / watch=作品・IPウォッチ / company=企業 / trend=トレンド / other
POLICY = {
    "日次ニュース":            ("log", 2, None, None, "Game daily news"),
    "横断的問い":              ("log", 7, None, None, "Game daily news"),
    "メディアミックス追跡":    ("log", 7, None, None, "Game daily news"),
    "イベントカレンダー":      ("log", 7, None, None, "Game daily news"),
    "今後起きそうなこと":      ("log", 14, None, None, "Game daily news / monthly"),
    "ゲームデザイン・トレンド": ("log", 14, None, None, "Game daily news"),
    "新作リリースログ":        ("log", 10, None, None, "Game weekly releases"),
    "インディー注目":          ("log", 14, None, None, "Game weekly releases"),
    "週間ランキング":          ("log", 10, None, None, "Game weekly releases"),
    "【映画】公開・興行":      ("log", 10, None, None, "Game weekly releases"),
    "【アニメ】放送・配信ログ": ("log", 10, None, None, "Game weekly releases"),
    "【漫画】新刊・話題作":    ("log", 10, None, None, "Game weekly releases"),
    "【小説】新刊・受賞":      ("log", 14, None, None, "Game weekly releases"),
    "【音楽】リリース・チャート": ("log", 10, None, None, "Game weekly releases"),
    "【映画】注目作品": ("log", 14, None, None, "Game daily news"),
    "【アニメ】注目作品": ("log", 14, None, None, "Game daily news"),
    "【漫画】注目作品": ("log", 14, None, None, "Game daily news"),
    "【小説】注目作品": ("log", 14, None, None, "Game daily news"),
    "【音楽】注目アーティスト": ("log", 14, None, None, "Game daily news"),
    "掘り下げ・分析":          ("log", 10, None, None, "Game weekly trends"),
    "業界トレンド・技術":      ("trend", 14, 60, "更新日", "Game weekly trends"),
    "【映画】トレンド":        ("trend", 14, 60, "更新日", "Game weekly trends"),
    "【アニメ】トレンド":      ("trend", 14, 60, "更新日", "Game weekly trends"),
    "【漫画】トレンド":        ("trend", 14, 60, "更新日", "Game weekly trends"),
    "【小説】トレンド":        ("trend", 14, 60, "更新日", "Game weekly trends"),
    "【音楽】トレンド":        ("trend", 14, 60, "更新日", "Game weekly trends"),
    "企業分析（国内）":        ("company", 10, 45, "最終更新日", "Game weekly stocks"),
    "企業分析（海外大手）":    ("company", 10, 45, "最終更新日", "Game weekly stocks"),
    "【映画】企業・スタジオ":  ("company", 10, 45, "最終更新日", "Game weekly stocks"),
    "【アニメ】企業・制作":    ("company", 10, 45, "最終更新日", "Game weekly stocks"),
    "【漫画】出版社・PF":      ("company", 10, 45, "最終更新日", "Game weekly stocks"),
    "【小説】出版社・レーベル": ("company", 10, 45, "最終更新日", "Game weekly stocks"),
    "【音楽】企業・レーベル":  ("company", 10, 45, "最終更新日", "Game weekly stocks"),
    "IP・タイトルウォッチ":    ("watch", 10, 30, "最終更新日", "Game weekly stocks"),
    "【映画】作品ウォッチ":    ("watch", 10, 30, "最終更新日", "Game weekly stocks"),
    "【アニメ】作品ウォッチ":  ("watch", 10, 30, "最終更新日", "Game weekly stocks"),
    "【漫画】作品ウォッチ":    ("watch", 10, 30, "最終更新日", "Game weekly stocks"),
    "【小説】作品ウォッチ":    ("watch", 10, 30, "最終更新日", "Game weekly stocks"),
    "【音楽】アーティストウォッチ": ("watch", 10, 30, "最終更新日", "Game weekly stocks"),
    "四半期決算サマリ":        ("log", 100, None, None, "Game quarterly earnings"),
    "業界マトリクス":          ("log", 35, None, None, "Game monthly matrix"),
    "論点テーマ":              ("other", 30, None, None, "（担当なし→鮮度スイープ）"),
    "デザイン派生系統":        ("other", 60, None, None, "（担当なし→鮮度スイープ）"),
}
# 作品ウォッチ ← 日次ニュースのジャンル
WATCH_BY_GENRE = {"ゲーム": "IP・タイトルウォッチ", "映画": "【映画】作品ウォッチ", "アニメ": "【アニメ】作品ウォッチ",
                  "漫画": "【漫画】作品ウォッチ", "小説": "【小説】作品ウォッチ", "音楽": "【音楽】アーティストウォッチ"}
SLUG = "98-freshness"
KEY_COLS = ("テーマ", "IP/シリーズ名", "作品名/シリーズ", "作品名", "アーティスト名", "企業名")
_DPAT = re.compile(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})")

def _d(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    m = _DPAT.search(str(v)) if v is not None else None
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None

def _sig(ws):
    h = hashlib.sha1(); n = 0
    for row in ws.iter_rows(values_only=True):
        if any(v not in (None, "") for v in row):
            n += 1
            h.update(repr(row).encode("utf-8"))
    return h.hexdigest()[:16], max(n - 1, 0)

# ---------------------------------------------------------------- state
def _read_state(wb):
    st = {}
    if STATE_SHEET in wb.sheetnames:
        for r in wb[STATE_SHEET].iter_rows(min_row=2, values_only=True):
            if r and r[0]:
                st[r[0]] = {"rows": r[1], "hash": r[2], "changed": _d(r[3])}
    return st

def _write_state(wb, st):
    if STATE_SHEET in wb.sheetnames:
        del wb[STATE_SHEET]
    ws = wb.create_sheet(STATE_SHEET)
    ws.sheet_state = "hidden"
    ws.append(["シート", "行数", "内容ハッシュ", "最終変更日", "担当タスク", "シート期限(日)"])
    for sn, v in st.items():
        pol = POLICY.get(sn, ("other", 30, None, None, ""))
        ws.append([sn, v["rows"], v["hash"], v["changed"].isoformat() if v["changed"] else None, pol[4], pol[1]])
    f = Font(name="Yu Gothic", size=11); a = Alignment(wrap_text=True, vertical="top")
    for row in ws.iter_rows():
        for c in row:
            c.font = f; c.alignment = a

def update_state(path=XLSX_PATH, bootstrap=None):
    """内容が変わったシートの最終変更日を今日にして保存。bootstrap={sheet: date} は初期値。"""
    wb = load_workbook(path)
    st = _read_state(wb)
    changed = False; t = today()
    for sn in wb.sheetnames:
        if sn in (STATE_SHEET, "README"):
            continue
        hsh, n = _sig(wb[sn])
        cur = st.get(sn)
        if cur is None:
            st[sn] = {"rows": n, "hash": hsh, "changed": (bootstrap or {}).get(sn, t)}; changed = True
        elif cur["hash"] != hsh:
            st[sn] = {"rows": n, "hash": hsh, "changed": t}; changed = True
    if changed:
        _write_state(wb, st)
        wb.save(path)
    return st

# ---------------------------------------------------------------- analysis
def analyze(path=XLSX_PATH):
    wb = load_workbook(path, read_only=True, data_only=True)
    st = _read_state(wb)
    t = today()
    sheets, rows_out = [], []
    for sn, (kind, sheet_sla, row_sla, dcol, owner) in POLICY.items():
        if sn not in wb.sheetnames:
            continue
        ws = wb[sn]
        hdr = [c for c in next(ws.iter_rows(max_row=1, values_only=True))]
        data = [r for r in ws.iter_rows(min_row=2, values_only=True) if any(v not in (None, "") for v in r)]
        changed = st.get(sn, {}).get("changed")
        age = (t - changed).days if changed else None
        stale_rows = []
        if row_sla and dcol in hdr:
            i = hdr.index(dcol)
            ki = next((hdr.index(k) for k in KEY_COLS if k in hdr), 0)
            for idx, r in enumerate(data):
                d = _d(r[i]) if i < len(r) else None
                rage = (t - d).days if d else 9999
                if rage > row_sla:
                    stale_rows.append({"sheet": sn, "key": str(r[ki])[:60], "last": d.isoformat() if d else "未記入",
                                       "age": rage, "owner": owner, "kind": kind})
        over = age is not None and age > sheet_sla
        sheets.append({"sheet": sn, "kind": kind, "rows": len(data), "changed": changed.isoformat() if changed else "-",
                       "age": age, "sla": sheet_sla, "row_sla": row_sla, "stale_rows": len(stale_rows),
                       "overdue": over or bool(stale_rows), "sheet_overdue": over,
                       "severity": (age / sheet_sla if age is not None else 0) + len(stale_rows) / max(len(data), 1),
                       "owner": owner})
        rows_out += stale_rows
    gaps = coverage_gaps(wb)
    return sheets, rows_out, gaps

def coverage_gaps(wb, days=30, min_hits=3):
    """直近days日の日次ニュースで min_hits 回以上出たIPのうち、該当ジャンルの作品ウォッチに無いもの。"""
    if "日次ニュース" not in wb.sheetnames:
        return []
    ws = wb["日次ニュース"]
    hdr = list(next(ws.iter_rows(max_row=1, values_only=True)))
    i_d, i_g, i_ip = hdr.index("日付"), hdr.index("ジャンル"), hdr.index("関連IP/タイトル")
    since = today() - timedelta(days=days)
    cnt = {g: Counter() for g in WATCH_BY_GENRE}
    for r in ws.iter_rows(min_row=2, values_only=True):
        d = _d(r[i_d])
        if not d or d < since or r[i_g] not in cnt or not r[i_ip]:
            continue
        for ip in re.split(r"[,、，/]", str(r[i_ip])):
            ip = ip.strip()
            if 2 <= len(ip) <= 40:
                cnt[r[i_g]][ip] += 1
    out = []
    for g, c in cnt.items():
        wn = WATCH_BY_GENRE[g]
        if wn not in wb.sheetnames:
            continue
        names = " ".join(str(r[0]) for r in wb[wn].iter_rows(min_row=2, values_only=True) if r and r[0])
        norm = lambda s: re.sub(r"[\s『』「」・:：!！]", "", s).lower()
        nn = norm(names)
        for ip, k in c.most_common():
            if k < min_hits:
                break
            if norm(ip) and norm(ip) not in nn:
                out.append({"genre": g, "watch_sheet": wn, "ip": ip, "hits": k})
    return out

def plan(n=12):
    """鮮度スイープ用の作業リスト。期限切れシート→古い行→網羅性の穴 の順。"""
    sheets, rows, gaps = analyze()
    todo = []
    for s in sorted([s for s in sheets if s["sheet_overdue"]], key=lambda s: -s["severity"]):
        todo.append({"type": "sheet", **{k: s[k] for k in ("sheet", "kind", "changed", "age", "sla", "owner")}})
    # 行はシートごとに偏らないよう、各シートから古い順に順番に取る
    by = {}
    for r in sorted(rows, key=lambda r: -r["age"]):
        by.setdefault(r["sheet"], []).append(r)
    rr = []
    while any(by.values()):
        for k in list(by):
            if by[k]:
                rr.append(by[k].pop(0))
    todo += [{"type": "row", **r} for r in rr]
    todo += [{"type": "gap", **g} for g in gaps[:6]]
    return {"date": today().isoformat(), "items": todo[:n] if n else todo,
            "summary": {"overdue_sheets": sum(1 for s in sheets if s["sheet_overdue"]),
                        "stale_rows": len(rows), "coverage_gaps": len(gaps),
                        "escalate": [s["sheet"] for s in sheets if s["age"] is not None and s["age"] > 2 * s["sla"] + 7]}}

# ---------------------------------------------------------------- html
def render_html(css, nav_html):
    sheets, rows, gaps = analyze()
    t = today()
    ok = sum(1 for s in sheets if not s["overdue"])
    def badge(s):
        if s["sheet_overdue"]:
            return '<span style="color:#e8583a;font-weight:700">期限切れ</span>'
        if s["stale_rows"]:
            return '<span style="color:#d29922;font-weight:700">古い行あり</span>'
        return '<span style="color:#3fb950">OK</span>'
    trs = []
    for s in sorted(sheets, key=lambda s: -s["severity"]):
        trs.append(f'<tr><td>{badge(s)}</td><td>{html.escape(s["sheet"])}</td><td>{s["rows"]}</td>'
                   f'<td>{s["changed"]}</td><td>{s["age"] if s["age"] is not None else "-"}日 / {s["sla"]}日</td>'
                   f'<td>{s["stale_rows"]}' + (f' <small>(行期限{s["row_sla"]}日)</small>' if s["row_sla"] else '') +
                   f'</td><td>{html.escape(s["owner"])}</td></tr>')
    rtr = "".join(f'<tr><td>{html.escape(r["sheet"])}</td><td>{html.escape(r["key"])}</td><td>{r["last"]}</td></tr>'
                  for r in sorted(rows, key=lambda r: -r["age"])[:60])
    gtr = "".join(f'<tr><td>{g["genre"]}</td><td>{html.escape(g["ip"])}</td><td>{g["hits"]}</td><td>{html.escape(g["watch_sheet"])}</td></tr>'
                  for g in gaps[:40])
    return f"""<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>鮮度チェック</title>{css}</head><body>{nav_html(SLUG)}
<h1>鮮度チェック</h1>
<p>{t.isoformat()} 時点。{len(sheets)}シート中 {ok}シートがOK。期限切れのシート・古い行・作品ウォッチの抜けは、毎日の「鮮度スイープ」タスクが古い順に更新します。</p>
<h2>シート別</h2><div style="overflow-x:auto"><table><thead><tr><th>状態</th><th>シート</th><th>行数</th><th>最終変更日</th><th>経過 / 期限</th><th>古い行</th><th>担当</th></tr></thead><tbody>{''.join(trs)}</tbody></table></div>
<h2>更新が止まっている行（古い順・上位60）</h2><div style="overflow-x:auto"><table><thead><tr><th>シート</th><th>行</th><th>最終更新</th></tr></thead><tbody>{rtr or '<tr><td colspan=3>なし</td></tr>'}</tbody></table></div>
<h2>作品ウォッチの抜け（直近30日の日次ニュースに3回以上登場）</h2><div style="overflow-x:auto"><table><thead><tr><th>ジャンル</th><th>IP・作品</th><th>登場回数</th><th>追加先</th></tr></thead><tbody>{gtr or '<tr><td colspan=4>なし</td></tr>'}</tbody></table></div>
</body></html>"""

# ---------------------------------------------------------------- bootstrap from git
def bootstrap_from_git(max_commits=400):
    """git履歴をさかのぼり、各シートの内容が最後に変わったコミット日を初期値にする。"""
    rel = XLSX_PATH.relative_to(REPO_ROOT).as_posix()
    log = subprocess.run(["git", "-C", str(REPO_ROOT), "log", f"-{max_commits}", "--format=%H %cd",
                          "--date=short", "--", rel], capture_output=True, text=True).stdout.split("\n")
    commits = [l.split() for l in log if l.strip()]
    import io, tempfile
    last = {}; prev_sig = {}; result = {}
    # 古い順に見て、シグネチャが変わった日を記録
    for h, d in reversed(commits):
        blob = subprocess.run(["git", "-C", str(REPO_ROOT), "show", f"{h}:{rel}"], capture_output=True).stdout
        try:
            wb = load_workbook(io.BytesIO(blob), read_only=True, data_only=True)
        except Exception:
            continue
        for sn in wb.sheetnames:
            hh = hashlib.sha1()
            for row in wb[sn].iter_rows(values_only=True):
                if any(v not in (None, "") for v in row):
                    hh.update(repr(row).encode())
            s = hh.hexdigest()
            if prev_sig.get(sn) != s:
                result[sn] = date.fromisoformat(d)
                prev_sig[sn] = s
        wb.close()
    return result

if __name__ == "__main__":
    if "--bootstrap" in sys.argv:
        bs = bootstrap_from_git()
        print(json.dumps({k: v.isoformat() for k, v in bs.items()}, ensure_ascii=False, indent=1))
        wb = load_workbook(XLSX_PATH)
        if STATE_SHEET in wb.sheetnames:
            del wb[STATE_SHEET]; wb.save(XLSX_PATH)
        update_state(bootstrap=bs)
    elif "--plan" in sys.argv:
        i = sys.argv.index("--plan")
        n = int(sys.argv[i + 1]) if len(sys.argv) > i + 1 else 12
        print(json.dumps(plan(n), ensure_ascii=False, indent=1))
    else:
        update_state()
        s, r, g = analyze()
        for x in sorted(s, key=lambda x: -x["severity"]):
            print(f'{"!!" if x["sheet_overdue"] else ("! " if x["stale_rows"] else "  ")} {x["sheet"]}: 変更{x["changed"]} ({x["age"]}日/{x["sla"]}日) 古い行{x["stale_rows"]}/{x["rows"]}')
        print("gaps:", len(g))
