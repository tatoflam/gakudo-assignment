"""
みなみ学童父母会 実行委員会アンケート 集計・割り当てスクリプト
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import glob
import os
import re
import shutil
from datetime import datetime
from collections import Counter, defaultdict

DATA_DIR = "data"
OUT_DIR = "output"
BACKUP_DIR = os.path.join(OUT_DIR, "backup")
os.makedirs(OUT_DIR, exist_ok=True)


def find_src():
    """入力xlsxを `data/` 直下から自動検出する。
    アンケート回答ファイルは年度ごとに名前が変わりうるため、ファイル名は
    固定せず拡張子で探す。`data/backup/` は glob 非再帰のため対象外。
    複数ある場合は最新(mtime)を採用し、未使用ファイルをログに出す。"""
    candidates = [
        p for p in glob.glob(os.path.join(DATA_DIR, "*.xlsx"))
        if not os.path.basename(p).startswith("~$")  # Excelのロック用一時ファイルを除外
    ]
    if not candidates:
        raise FileNotFoundError(
            f"{DATA_DIR}/ に入力xlsxが見つかりません。"
            f"アンケート回答のxlsxを {DATA_DIR}/ 直下に置いてください。"
        )
    candidates.sort(key=os.path.getmtime, reverse=True)
    if len(candidates) > 1:
        print(f"  注意: {DATA_DIR}/ に複数のxlsxがあります。最新を入力に使用します。")
        print(f"        使用 : {os.path.basename(candidates[0])}")
        for p in candidates[1:]:
            print(f"        未使用: {os.path.basename(p)}")
    return candidates[0]


SRC = find_src()
OUT = os.path.join(OUT_DIR, "【2026】実行委員会_割り当て結果.xlsx")
print(f"入力: {SRC}")


def backup_existing(path):
    """出力ファイルが既存なら、その生成時刻(分まで)のタイムスタンプを付けて
    output/backup/ へ移動・リネームする。"""
    if not os.path.exists(path):
        return
    os.makedirs(BACKUP_DIR, exist_ok=True)
    ts = datetime.fromtimestamp(os.path.getmtime(path)).strftime("%Y%m%d_%H%M")
    stem, ext = os.path.splitext(os.path.basename(path))
    dest = os.path.join(BACKUP_DIR, f"{stem}_BACKUP_{ts}{ext}")
    shutil.move(path, dest)
    print(f"  既存の出力を退避: {dest}")

TOTAL_HOUSEHOLDS = 139
BOTH_PARENT_HOUSEHOLDS = 26
TOTAL_MEMBERS = TOTAL_HOUSEHOLDS + BOTH_PARENT_HOUSEHOLDS  # 165

# 改定後の定員 (2026-05-16時点)
CAPACITY = {
    "交流会": 13,
    "キャンプ": 50,
    "運動会": 30,
    "みなみであそぼう": 35,
}
EVENTS = list(CAPACITY.keys())
SNAPSHOT_DATE = "2026.05.16"

# ---------- 1. 読み込み ----------
wb_src = openpyxl.load_workbook(SRC, data_only=True)
ws = wb_src.active

raw_rows = []
for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
    if row[1] is None:
        continue
    raw_rows.append({
        "row_no": idx,
        "timestamp": row[0],
        "child": str(row[1]).strip(),
        "who": (row[2] or "").strip(),
        "names_raw": (row[3] or "").strip(),
        "email1": row[4],
        "email2": row[5],
        "f1": row[6], "f2": row[7], "f3": row[8],
        "m1": row[9], "m2": row[10], "m3": row[11],
        "comment": row[12],
    })

# ---------- 2. 重複(再回答)を後勝ちでマージ ----------
# キー: 児童名から学年・スペース除去して正規化 + 保護者の苗字
def norm_child_key(s: str) -> str:
    # remove grade markers (1年, 1-3, 一年生 etc.) and spaces/punctuation
    s = re.sub(r"[\s　・,，、]+", "", s)
    s = re.sub(r"^[1-3１-３一二三]年生?", "", s)
    s = re.sub(r"^[1-3]-[1-3]", "", s)
    return s

# Group by normalized child name (一意の児童=同一世帯)
groups = defaultdict(list)
for r in raw_rows:
    key = norm_child_key(r["child"])
    groups[key].append(r)

# Resolve duplicates: keep latest timestamp; combine info if needed
dedup_rows = []
duplicate_log = []
for key, items in groups.items():
    if len(items) == 1:
        dedup_rows.append(items[0])
    else:
        items_sorted = sorted(items, key=lambda x: x["timestamp"] or 0)
        kept = items_sorted[-1]
        dropped = items_sorted[:-1]
        duplicate_log.append({
            "kept_row": kept["row_no"],
            "kept_child": kept["child"],
            "kept_who": kept["who"],
            "kept_names": kept["names_raw"],
            "dropped_rows": ", ".join(str(d["row_no"]) for d in dropped),
        })
        dedup_rows.append(kept)

# ---------- 3. 各保護者ごとのレコードを生成 ----------
def split_two_names(names_raw: str):
    """父母両方参加時の名前を父・母に分割。難しい場合は (全文, '') を返す。"""
    if not names_raw:
        return ("", "")
    # 1. 区切り文字（、，/／・）でまず分割
    parts = re.split(r"[、,／/・]", names_raw)
    parts = [p.strip() for p in parts if p.strip()]
    if len(parts) == 2:
        return (parts[0], parts[1])
    # 2. 「父」「母」の明示ラベル
    m = re.match(r".*父[・\s　]*([^\s　母]+).*母[・\s　]*([^\s　]+)", names_raw)
    if m:
        return (m.group(1), m.group(2))
    # 3. 全角/半角スペース区切り
    parts = re.split(r"[\s　]+", names_raw)
    parts = [p for p in parts if p]
    if len(parts) == 2:
        return (parts[0], parts[1])
    if len(parts) == 4:
        # 苗字+名前 が2人
        return (parts[0] + parts[1], parts[2] + parts[3])
    if len(parts) == 3:
        # 苗字+父名+母名 のような場合
        return (parts[0] + parts[1], parts[0] + parts[2])
    return (names_raw, "")

members = []  # 165 records target
household_id = 0

for r in dedup_rows:
    household_id += 1
    if "父母両方" in r["who"]:
        f_name, m_name = split_two_names(r["names_raw"])
        # 父
        members.append({
            "household_id": household_id,
            "row_no": r["row_no"],
            "child": r["child"],
            "who": r["who"],
            "parent_kind": "父",
            "parent_name": f_name or "(父・氏名抽出不能)",
            "names_raw": r["names_raw"],
            "c1": r["f1"], "c2": r["f2"], "c3": r["f3"],
            "comment": r["comment"],
            "is_placeholder": False,
        })
        # 母
        members.append({
            "household_id": household_id,
            "row_no": r["row_no"],
            "child": r["child"],
            "who": r["who"],
            "parent_kind": "母",
            "parent_name": m_name or "(母・氏名抽出不能)",
            "names_raw": r["names_raw"],
            "c1": r["m1"], "c2": r["m2"], "c3": r["m3"],
            "comment": r["comment"],
            "is_placeholder": False,
        })
    elif "父が参加" in r["who"]:
        members.append({
            "household_id": household_id,
            "row_no": r["row_no"],
            "child": r["child"],
            "who": r["who"],
            "parent_kind": "父",
            "parent_name": r["names_raw"],
            "names_raw": r["names_raw"],
            "c1": r["f1"], "c2": r["f2"], "c3": r["f3"],
            "comment": r["comment"],
            "is_placeholder": False,
        })
    elif "母が参加" in r["who"]:
        members.append({
            "household_id": household_id,
            "row_no": r["row_no"],
            "child": r["child"],
            "who": r["who"],
            "parent_kind": "母",
            "parent_name": r["names_raw"],
            "names_raw": r["names_raw"],
            "c1": r["m1"], "c2": r["m2"], "c3": r["m3"],
            "comment": r["comment"],
            "is_placeholder": False,
        })
    else:
        # 区分未判定: 父母どちらか不明として記録
        members.append({
            "household_id": household_id,
            "row_no": r["row_no"],
            "child": r["child"],
            "who": r["who"],
            "parent_kind": "?",
            "parent_name": r["names_raw"] or "(氏名不明)",
            "names_raw": r["names_raw"],
            "c1": r["f1"] or r["m1"], "c2": r["f2"] or r["m2"], "c3": r["f3"] or r["m3"],
            "comment": r["comment"],
            "is_placeholder": False,
        })

# ---------- 4. 未回答世帯のplaceholderを追加 ----------
respondent_households = household_id
non_resp = TOTAL_HOUSEHOLDS - respondent_households
respondent_members = len(members)
placeholder_count = TOTAL_MEMBERS - respondent_members

# 未回答世帯数とplaceholder数の整合性チェック
# 各未回答世帯=1 placeholderと想定
for i in range(placeholder_count):
    household_id += 1
    members.append({
        "household_id": household_id,
        "row_no": None,
        "child": "(未回答世帯)",
        "who": "(未回答)",
        "parent_kind": "?",
        "parent_name": f"名無し_{i+1:02d}",
        "names_raw": "",
        "c1": None, "c2": None, "c3": None,
        "comment": "アンケート未回答",
        "is_placeholder": True,
    })

assert len(members) == TOTAL_MEMBERS, f"member count {len(members)} != {TOTAL_MEMBERS}"

# ---------- 5. マッチング ----------
# 第1希望から順に、順次定員に詰める。
# 同じ希望が複数列にある場合 (例: ['みなみ','みなみ','みなみ']) は1回として扱う。

remaining = dict(CAPACITY)
assigned = {}      # member_index -> (event, stage_label)
stages = []        # log

def normalize_choice(v):
    if v is None:
        return None
    s = str(v).strip()
    return s if s in CAPACITY else None

# 各メンバーの希望リストを (重複排除のうえ) 構築
for m in members:
    seen = []
    for c in [m["c1"], m["c2"], m["c3"]]:
        cc = normalize_choice(c)
        if cc and cc not in seen:
            seen.append(cc)
    m["choices"] = seen

# 同一世帯・両親競合の優先度調整
# 父母両方参加世帯で、両親が同じイベントを希望している場合、その
# イベントを「希望順位が低い方の親」に対して降格させる。降格された
# 親は各希望段階で非降格者の割当後にのみ空席を取れるため、枠溢れ時は
# 押し出され、1世帯で両親とも同じ委員会に偏る負担を避ける。
demoted = defaultdict(set)  # member_index -> 降格対象イベントの集合

household_members = defaultdict(list)
for i, m in enumerate(members):
    if not m["is_placeholder"]:
        household_members[m["household_id"]].append(i)

for idxs in household_members.values():
    if len(idxs) != 2:
        continue
    a, b = idxs
    ca, cb = members[a]["choices"], members[b]["choices"]
    for ev in set(ca) & set(cb):
        ra, rb = ca.index(ev), cb.index(ev)
        if ra < rb:
            demoted[b].add(ev)          # b の希望順位が低い → b を降格
        elif rb < ra:
            demoted[a].add(ev)
        else:
            demoted[max(a, b)].add(ev)  # 同順位は後ろのレコード(通常は母)を降格

# Stage 1, 2, 3 : 各希望順位ごとに、その希望イベントに空きがあれば割当
# 各段階を2パスで処理: demote_pass=False で非降格者、True で降格者。
# 降格者は同順位の非降格者を割り当てた後にのみ空席を取るため、
# 枠溢れ時には押し出される。
for stage_idx in range(3):
    label = f"第{stage_idx+1}希望"
    for demote_pass in (False, True):
        for i, m in enumerate(members):
            if i in assigned:
                continue
            if stage_idx >= len(m["choices"]):
                continue
            ev = m["choices"][stage_idx]
            if (ev in demoted.get(i, ())) != demote_pass:
                continue
            if remaining[ev] > 0:
                assigned[i] = (ev, label)
                remaining[ev] -= 1

# Stage 4: 残席の空き調整
# 希望1〜3が叶わなかった人を、残席のあるイベントへ割当 (placeholderより回答済を優先)
# これにより全イベントの定員を確実に充足し、placeholderが優先的に余剰リストへ。
unassigned_indices = [i for i in range(len(members)) if i not in assigned]
# 回答済を先、placeholderを後
unassigned_indices.sort(key=lambda i: (1 if members[i]["is_placeholder"] else 0, i))

for i in unassigned_indices:
    # 残席のあるイベントを残容量が大きい順に試行
    candidate_events = [e for e in EVENTS if remaining[e] > 0]
    if not candidate_events:
        break
    ev = max(candidate_events, key=lambda e: remaining[e])
    assigned[i] = (ev, "空き調整")
    remaining[ev] -= 1

# Stage 5: 残りは余剰リストへ
for i in range(len(members)):
    if i not in assigned:
        assigned[i] = ("(余剰)", "余剰")

# ---------- 6. Excel出力 ----------
out = openpyxl.Workbook()

# Sheet 1: 全保護者リスト
s1 = out.active
s1.title = "1_全保護者リスト"
header1 = [
    "世帯ID", "保護者通番", "原データ行", "アンケート回答状況",
    "児童名（原データB列）", "参加可能区分（C列）",
    "保護者区分", "保護者名", "原データD列（参考）",
    "第1希望", "第2希望", "第3希望",
    "申し送り事項（M列）"
]
s1.append(header1)
for i, m in enumerate(members, start=1):
    s1.append([
        m["household_id"], i, m["row_no"],
        "未回答" if m["is_placeholder"] else "回答済",
        m["child"], m["who"],
        m["parent_kind"], m["parent_name"], m["names_raw"],
        m["c1"], m["c2"], m["c3"],
        m["comment"],
    ])

# Sheet 2: 割り当て結果
s2 = out.create_sheet("2_割り当て結果")
header2 = [
    "世帯ID", "保護者通番", "原データ行", "アンケート回答状況",
    "児童名", "参加可能区分", "保護者区分", "保護者名",
    "第1希望", "第2希望", "第3希望",
    "割り当てイベント", "割り当て段階",
    "世帯優先調整(降格イベント)",
    "申し送り事項",
]
s2.append(header2)
for i, m in enumerate(members, start=1):
    ev, stage = assigned[i-1]
    s2.append([
        m["household_id"], i, m["row_no"],
        "未回答" if m["is_placeholder"] else "回答済",
        m["child"], m["who"], m["parent_kind"], m["parent_name"],
        m["c1"], m["c2"], m["c3"],
        ev, stage, "／".join(sorted(demoted.get(i - 1, []))),
        m["comment"],
    ])

# Sheet 3: イベント別 名簿
s3 = out.create_sheet("3_イベント別名簿")
# 横に4イベントを並べる
event_assignees = defaultdict(list)
surplus_list = []
for i, m in enumerate(members):
    ev, stage = assigned[i]
    if stage == "余剰":
        surplus_list.append((m, stage))
    else:
        event_assignees[ev].append((m, stage))

# 各イベントの最大行数を計算
max_len = max(len(v) for v in event_assignees.values()) if event_assignees else 0

row1 = []
row2 = []
for ev in EVENTS:
    row1 += [f"{ev} (目標{CAPACITY[ev]}名 / 割当{len(event_assignees[ev])}名)", "", "", "", ""]
    row2 += ["世帯ID", "保護者", "氏名", "段階", "申し送り"]
s3.append(row1)
s3.append(row2)
for r in range(max_len):
    line = []
    for ev in EVENTS:
        lst = event_assignees[ev]
        if r < len(lst):
            m, stage = lst[r]
            line += [m["household_id"], m["parent_kind"], m["parent_name"], stage, m["comment"] or ""]
        else:
            line += ["", "", "", "", ""]
    s3.append(line)

# Sheet 3-2: 余剰リスト
s_surplus = out.create_sheet("3b_余剰リスト")
s_surplus.append([f"余剰リスト ({SNAPSHOT_DATE}時点)"])
s_surplus.append([f"定員合計 {sum(CAPACITY.values())}名に対し、保護者総数 {TOTAL_MEMBERS}名のうち {len(surplus_list)}名が余剰。"])
s_surplus.append([])
s_surplus.append([
    "世帯ID", "保護者通番", "原データ行", "アンケート回答状況",
    "児童名", "参加可能区分", "保護者区分", "保護者名",
    "第1希望", "第2希望", "第3希望", "申し送り事項"
])
for m, stage in surplus_list:
    s_surplus.append([
        m["household_id"],
        members.index(m) + 1,
        m["row_no"],
        "未回答" if m["is_placeholder"] else "回答済",
        m["child"], m["who"], m["parent_kind"], m["parent_name"],
        m["c1"], m["c2"], m["c3"], m["comment"],
    ])

# Sheet 4: 集計
s4 = out.create_sheet("4_集計サマリ")
s4.append([f"集計サマリ ({SNAPSHOT_DATE}時点)"])
s4.append([])
s4.append(["集計項目", "数"])
s4.append(["回答済み世帯（重複統合後）", respondent_households])
s4.append(["未回答世帯（placeholder）", TOTAL_HOUSEHOLDS - respondent_households])
s4.append(["世帯合計", TOTAL_HOUSEHOLDS])
s4.append(["回答からの保護者数", respondent_members])
s4.append(["placeholder保護者数", placeholder_count])
s4.append(["保護者合計", TOTAL_MEMBERS])
s4.append(["委員会定員合計", sum(CAPACITY.values())])
s4.append(["余剰人員数", len(surplus_list)])
s4.append(["世帯優先調整で降格した保護者数", len(demoted)])
s4.append([])
s4.append(["イベント", "定員", "割当人数", "充足"])
for ev in EVENTS:
    s4.append([ev, CAPACITY[ev], len(event_assignees[ev]),
               "○" if len(event_assignees[ev]) == CAPACITY[ev] else "×"])
s4.append([])
s4.append(["割当段階", "人数"])
stage_ctr = Counter(a[1] for a in assigned.values())
for k in ["第1希望", "第2希望", "第3希望", "空き調整", "余剰"]:
    s4.append([k, stage_ctr.get(k, 0)])

# Sheet 5: 重複統合ログ
s5 = out.create_sheet("5_重複統合ログ")
s5.append(["残した行", "削除した行", "児童名", "参加可能区分", "保護者名(原文)"])
for d in duplicate_log:
    s5.append([d["kept_row"], d["dropped_rows"], d["kept_child"], d["kept_who"], d["kept_names"]])

# スタイル: ヘッダ太字
for ws_ in [s1, s2, s3, s_surplus, s4, s5]:
    for cell in ws_[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DDEEFF")
    # 列幅自動 (簡易)
    for col in ws_.columns:
        max_len_c = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value is not None:
                ln = len(str(cell.value))
                if ln > max_len_c:
                    max_len_c = ln
        ws_.column_dimensions[col_letter].width = min(max_len_c + 2, 40)

backup_existing(OUT)
out.save(OUT)

print("=" * 60)
print(f"出力: {OUT}")
print("=" * 60)
print(f"回答済み世帯(重複統合後): {respondent_households}")
print(f"未回答世帯: {TOTAL_HOUSEHOLDS - respondent_households}")
print(f"placeholder人数: {placeholder_count}")
print(f"保護者総数: {len(members)} (目標 {TOTAL_MEMBERS})")
print()
print("[割当結果]")
for ev in EVENTS:
    print(f"  {ev}: {len(event_assignees[ev])} / {CAPACITY[ev]}")
print()
print("[割当段階別]")
for k in ["第1希望", "第2希望", "第3希望", "空き調整", "余剰"]:
    print(f"  {k}: {stage_ctr.get(k, 0)}")
print(f"\n[余剰リスト: {len(surplus_list)} 名]")
print(f"[世帯優先調整: 降格した保護者 {len(demoted)} 名]")
print()
print("[重複統合された行]")
for d in duplicate_log:
    print(f"  残:{d['kept_row']} 削:{d['dropped_rows']} - {d['kept_child']} / {d['kept_names']}")
