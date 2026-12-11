#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import openpyxl
from openpyxl.utils import get_column_letter

PATH = "master/ゲーム業界・時事情報収集.xlsx"
wb = openpyxl.load_workbook(PATH)

added = {}
def log(sheet, n):
    added[sheet] = added.get(sheet, 0) + n

def existing_keys(ws, col_idxs):
    keys = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row is None: continue
        keys.add(tuple(str(row[i]) if i < len(row) and row[i] is not None else "" for i in col_idxs))
    return keys

def append_rows(sheet_name, rows, key_idxs):
    ws = wb[sheet_name]
    keys = existing_keys(ws, key_idxs)
    n = 0
    for r in rows:
        k = tuple(str(r[i]) if r[i] is not None else "" for i in key_idxs)
        if k in keys:
            print(f"  SKIP dup [{sheet_name}]: {k}")
            continue
        ws.append(r)
        keys.add(k)
        n += 1
    log(sheet_name, n)
    print(f"[{sheet_name}] appended {n} / {len(rows)} candidates")

# ============ 1) 新作リリースログ : update + append ============
ws = wb["新作リリースログ"]
for row in ws.iter_rows(min_row=2):
    title = row[1].value
    if title and "ドラゴンクエストモンスターズ4" in str(title):
        row[9].value = 290188  # 初週推定本数
        row[10].value = 5       # 話題度
        row[11].value = ("『DQモンスターズ』シリーズ完全新作。発売週(ファミ通11/30〜12/6集計)で"
                         "Switch2版1位・Switch版2位・PS5版4位を独占し、3機種合計 約290,188本(ファミ通推定)で首位スタート。")
        print("  UPDATED: DQモンスターズ4")
    if title and "レイトン教授と蒸気の新世界" in str(title):
        row[10].value = 4
        row[11].value = ("レベルファイブの人気謎解きADV完全新作。12/10発売(Switch2/Switch/PS5/PC)。"
                         "約10年ぶりのシリーズ完全新作として話題。")
        print("  UPDATED: レイトン教授と蒸気の新世界")

game_rows = [
    ["2026-12-10", "進撃の巨人3（Attack on Titan 3）", "コーエーテクモゲームス（ω-Force）", "コーエーテクモゲームス",
     "PS5/Xbox Series X|S/Switch 2/PC(Steam)", "タクティカルハンティングアクション", None, None, None, None, 3,
     "原作『進撃の巨人』を最初から最終章まで通して体験できる集大成的アクション。12/10発売。",
     "https://gamebiz.jp/news/430488"],
    ["2027-01-15", "Stranger than Heaven（異邦人）", "龍が如くスタジオ（RGG Studio）", "セガ",
     "PS5/Xbox Series X|S/PC(Steam)", "アクション/ドラマ", None, None, None, None, 4,
     "【来月】龍が如くスタジオの完全新規IP。1970年代の日本を舞台にしたアクションドラマ。2027/1/15発売予定（発売カレンダー掲載）。",
     "https://www.gamer.ne.jp/release/202701/"],
]
append_rows("新作リリースログ", game_rows, [0,1])

# ============ 2) 週間ランキング ============
FAMI_SRC = "https://www.famitsu.com/article/202612/96837"
FAMI_MEMO = "『ドラゴンクエストモンスターズ4』が初登場で1・2・4位を独占（3機種合計 約29万本）。Switch2版『モンスターハンターワイルズ』も3位。数値はファミ通推定値。"
fami_week = "2026-11-30〜12-06"
fami = [
    (1, "ドラゴンクエストモンスターズ4 枯れ木の国のビアンカ・フローラ", "Switch 2", 156932, 156932),
    (2, "ドラゴンクエストモンスターズ4 枯れ木の国のビアンカ・フローラ", "Switch", 92907, 92907),
    (3, "モンスターハンターワイルズ デラックスエディション", "Switch 2", 78997, 78997),
    (4, "ドラゴンクエストモンスターズ4 枯れ木の国のビアンカ・フローラ", "PS5", 40349, 40349),
    (5, "ゼルダの伝説 時のオカリナ", "Switch 2", 22807, 710887),
    (6, "Nintendo Switch Sports Resort", "Switch 2", 16385, 155440),
    (7, "リズム天国 ミラクルスターズ", "Switch", 15204, 1161858),
    (8, "グランド・セフト・オートVI", "PS5", 12084, 260967),
    (9, "トモダチコレクション わくわく生活", "Switch", 10370, 1670707),
    (10, "スプラトゥーン レイダース", "Switch 2", 6864, 711305),
]
STEAM_SRC = "https://www.gamegrin.com/news/weekly-top-selling-games-on-steam-18th-of-december-2026/"
STEAM_MEMO = "順位はGameGrin掲載順（Valve公式トップセラー準拠・絶対順位非掲載）。『Warhammer 40,000: Dawn of War IV』が首位に新規ランクイン。"
steam_week = "2026-12-01〜12-08"
steam = [
    (1, "Warhammer 40,000: Dawn of War IV"), (2, "PUBG: BATTLEGROUNDS"), (3, "ROB RUN"),
    (4, "Counter-Strike 2"), (5, "Dota 2"), (6, "Apex Legends"), (7, "AION 2"),
    (8, "Cyberpunk 2077"), (9, "Tom Clancy's Rainbow Six Siege"), (10, "Red Dead Redemption 2"),
]
PSDL_SRC = "https://blog.ja.playstation.com/2026/12/11/20261211-monthly-ps-store-ranking-s"
PSDL_MEMO = "週間が無いため月間で代替。国内PS5のDLトップ10。『GTA6』が1位。PS4→PS5アップグレードは除外。"
psdl_week = "2026-11 (月間)"
psdl = [
    (1, "グランド・セフト・オートVI"), (2, "FINAL FANTASY VII REBIRTH"), (3, "FINAL FANTASY VII REMAKE"),
    (4, "FINAL FANTASY RESONANCE"), (5, "餓狼伝説 City of the Wolves"), (6, "PEAK"),
    (7, "EA SPORTS FC 27"), (8, "Call of Duty: Modern Warfare 4"), (9, "SILENT HILL f"),
    (10, "モンスターハンターワイルズ"),
]
rank_rows = []
for rk, t, pf, w, c in fami:
    rank_rows.append([fami_week, "国内ファミ通", rk, t, pf, w, c, None, FAMI_SRC, FAMI_MEMO])
for rk, t in steam:
    rank_rows.append([steam_week, "Steamトップセラー", rk, t, "PC(Steam)", None, None, None, STEAM_SRC, STEAM_MEMO])
for rk, t in psdl:
    rank_rows.append([psdl_week, "PS DL", rk, t, "PS5", None, None, None, PSDL_SRC, PSDL_MEMO])
append_rows("週間ランキング", rank_rows, [0,1,2])

# ============ 3) 映画 ============
movie_rows = [
    ["2026-12-05", "VIVANT（ヴィヴァン）", "福澤克雄", "東宝", "日本", "サスペンス（TVドラマ劇場版）",
     "初登場1位（初動3日 動員358.8万人・興収58.11億円／歴代1位の初動。初日 動員118万人・興収19億円）", None, None, None, 5,
     "TBS人気ドラマ『VIVANT』の劇場版。歴代最高の初動興収を記録し圧倒的1位スタート。", "https://eiga.com/news/20261207/20/"],
    ["2026-12-05", "ビリーと魔法のはじまり（Hexed）", "ファウン・ビーラスンソーン／ジェイソン・ハンド", "ディズニー", "米国", "アニメ映画",
     "初登場2位（初動3日 動員17.4万人・興収2.4億円）", "全米週末4位 $7.2M(12/4-6)", None, None, 3,
     "ディズニーの新作アニメ映画。国内初登場2位、北米でも週末4位。", "https://eiga.com/news/20261207/20/"],
    ["2026-12-05", "お姉ちゃんの翠くん", None, "松竹", "日本", "青春（漫画実写化）",
     "初登場5位", None, None, None, 2,
     "目黒あむの漫画が原作、橋本将生主演の青春映画。週末5位初登場。", "https://eiga.com/news/20261207/20/"],
    ["2026-12-04", "The Hunger Games: Sunrise on the Reaping（ハンガー・ゲーム サンライズ・オブ・リーピング）", None, "ライオンズゲート", "米国", "SF/アクション",
     None, "全米週末1位 $21.75M(12/4-6、暫定)", None, None, 3,
     "『ハンガー・ゲーム』前日譚。北米週末興行1位（ポストホリデーの閑散期で小粒ながら首位）。", "https://eiga.com/ranking/us/"],
]
append_rows("【映画】公開・興行", movie_rows, [0,1])

# ============ 4) アニメ（次クール＝2027冬の注目作） ============
anime_rows = [
    ["2027-01-10", "シャングリラ・フロンティア 3rd season", "硬梨菜（講談社）", "C2C", "2027年冬", "MBS/TBS系ほか",
     "ファンタジー/ゲーム", None, None, 4,
     "【次クール】人気ゲーム系ファンタジーの第3期。2027/1/10放送開始予定。", "https://www.crank-in.net/animation/winter2027"],
    ["2027-01-13", "狼と香辛料 MERCHANT MEETS THE WISE WOLF（第2期）", "支倉凍砂（電撃文庫）", "パッショーネ", "2027年冬", "テレ東系",
     "ファンタジー/経済", None, None, 3,
     "【次クール】リメイク版の第2期。2027/1/13放送開始予定。", "https://www.crank-in.net/animation/winter2027"],
]
append_rows("【アニメ】放送・配信ログ", anime_rows, [1])

# ============ 5) 漫画 ============
manga_rows = [
    ["2026-11", "小隊 REVENGE 2", "砂川文次（原作）／柏葉比呂樹（作画）", None, None, "2", None,
     "文春週間ベストセラー コミック5位(集計11/30〜12/6)", 2,
     "芥川賞作家・砂川文次の戦争小説『小隊』派生作のコミカライズ最新巻がトップ5入り。", "https://books.bunshun.jp/articles/-/11567"],
    ["2026-11", "十二支のあそび帖", "yoimoa", None, None, None, None,
     "文春週間ベストセラー コミック2位(集計11/30〜12/6)", 2,
     "イラストレーターyoimoaの作品が文春週間コミック2位。", "https://books.bunshun.jp/articles/-/11567"],
]
append_rows("【漫画】新刊・話題作", manga_rows, [1])

# ============ 6) 小説 ============
novel_rows = [
    ["2026-12", "青天", "若林正恭", None, None, "ランキング", None,
     "文春週間ベストセラー 単行本2位(集計11/30〜12/6)", 2,
     "オードリー若林正恭の新刊が単行本2位。東野圭吾『永遠の記憶』が同週も単行本1位を継続。", "https://books.bunshun.jp/articles/-/11567"],
    ["2026-12", "遠き星をめざして", "嶋津輝", None, None, "ランキング", None,
     "文春週間ベストセラー 単行本3位(集計11/30〜12/6)", 2,
     "嶋津輝の小説が単行本3位。", "https://books.bunshun.jp/articles/-/11567"],
    ["2026-12", "諸葛亮 上", "宮城谷昌光", None, "文庫", "新刊", None,
     "文春週間ベストセラー 文庫1位(集計11/30〜12/6)", 3,
     "宮城谷昌光の中国歴史小説の文庫版が文庫ベストセラー首位。", "https://books.bunshun.jp/articles/-/11567"],
    ["2026-12", "意地 具足武者の怪", "佐伯泰英", None, "文庫", "新刊", None,
     "文春週間ベストセラー 文庫2位(集計11/30〜12/6)", 2,
     "佐伯泰英の時代小説文庫が文庫2位。", "https://books.bunshun.jp/articles/-/11567"],
]
append_rows("【小説】新刊・受賞", novel_rows, [1])

# ============ 7) 音楽 ============
BJ_SRC = "https://www.billboard-japan.com/charts/detail?a=hot100"
music_rows = [
    ["2026-12-09(付)", "チャート", "君ロス", "乃木坂46", None, "シングル",
     "Billboard JAPAN Hot 100 1位(2026-12-9付)", None, 4,
     "前週46位から急上昇して総合首位。乃木坂46として通算34作目の1位。", BJ_SRC],
    ["2026-12-09(付)", "新譜/チャート", "Rock & Roll Pretty", "ME:I", None, "シングル",
     "Billboard JAPAN Hot 100 3位", None, 3,
     "ME:Iの新曲が初登場上位。今週の新規曲で高位。", BJ_SRC],
    ["2026-12-09(付)", "新譜/チャート", "Dance on Christmas", "BE:FIRST", None, "シングル",
     "Billboard JAPAN Hot 100 5位／Hot Shot Songs 1位", None, 3,
     "BE:FIRSTのクリスマスソングがHot Shot Songs首位・総合5位。季節需要で急伸。", BJ_SRC],
]
append_rows("【音楽】リリース・チャート", music_rows, [0,2])

wb.save(PATH)
print("\n=== SAVED ===")
print("ADDED SUMMARY:", added)
