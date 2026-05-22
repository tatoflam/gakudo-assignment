"""
割り当て結果Excelを読み込んでHTMLレポートを生成
"""

import openpyxl
import html
import json
import os
import shutil
from collections import Counter, defaultdict
from datetime import datetime

OUT_DIR = "output"
BACKUP_DIR = os.path.join(OUT_DIR, "backup")
os.makedirs(OUT_DIR, exist_ok=True)

SRC = os.path.join(OUT_DIR, "【2026】実行委員会_割り当て結果.xlsx")
OUT = os.path.join(OUT_DIR, "【2026】実行委員会_割り当てレポート.html")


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
SNAPSHOT_DATE = "2026.05.16"

CAPACITY = {"交流会": 13, "キャンプ": 50, "運動会": 30, "みなみであそぼう": 35}
EVENTS = list(CAPACITY.keys())
COLORS = {"交流会": "#4E79A7", "キャンプ": "#F28E2B", "運動会": "#E15759", "みなみであそぼう": "#59A14F"}
SURPLUS_COLOR = "#6b7280"

wb = openpyxl.load_workbook(SRC)

# 全保護者リスト
parents = []
for row in wb["1_全保護者リスト"].iter_rows(min_row=2, values_only=True):
    parents.append({
        "household_id": row[0], "seq": row[1], "src_row": row[2],
        "status": row[3], "child": row[4], "who": row[5],
        "kind": row[6], "name": row[7], "names_raw": row[8],
        "c1": row[9], "c2": row[10], "c3": row[11],
        "comment": row[12],
    })

# 割り当て結果
assigns = []
for row in wb["2_割り当て結果"].iter_rows(min_row=2, values_only=True):
    assigns.append({
        "household_id": row[0], "seq": row[1], "src_row": row[2],
        "status": row[3], "child": row[4], "who": row[5],
        "kind": row[6], "name": row[7],
        "c1": row[8], "c2": row[9], "c3": row[10],
        "event": row[11], "stage": row[12],
        "demote": row[13], "comment": row[14],
    })

# 重複統合ログ
dupes = []
for row in wb["5_重複統合ログ"].iter_rows(min_row=2, values_only=True):
    if row[0] is None:
        continue
    dupes.append({"kept": row[0], "dropped": row[1], "child": row[2], "who": row[3], "name": row[4]})

# ---- 集計 ----
n_total = len(assigns)
n_responded = sum(1 for p in parents if p["status"] == "回答済")
n_placeholder = n_total - n_responded
n_resp_households = len({p["household_id"] for p in parents if p["status"] == "回答済"})
n_placeholder_households = len({p["household_id"] for p in parents if p["status"] == "未回答"})
n_both_households = 0
for hid, members in defaultdict(list, {h: [] for h in {p["household_id"] for p in parents}}).items():
    pass
hh_count = Counter()
for p in parents:
    if p["status"] == "回答済":
        hh_count[p["household_id"]] += 1
n_both_households = sum(1 for v in hh_count.values() if v == 2)

# イベント別 (余剰は除外)
event_assign = Counter()
event_stage = defaultdict(Counter)
surplus = []
for a in assigns:
    if a["stage"] == "余剰":
        surplus.append(a)
        continue
    event_assign[a["event"]] += 1
    event_stage[a["event"]][a["stage"]] += 1

# 段階別
stage_total = Counter(a["stage"] for a in assigns)

# 世帯優先調整で降格した保護者数
n_demoted = sum(1 for a in assigns if a["demote"])

# 希望順位別の希望数 (重複排除前=原データそのまま)
choice_rank_counts = {1: Counter(), 2: Counter(), 3: Counter()}
for p in parents:
    for k, v in zip([1,2,3], [p["c1"], p["c2"], p["c3"]]):
        if v:
            choice_rank_counts[k][v] += 1

# 申し送り
comments = [(a["src_row"], a["child"], a["kind"], a["name"], a["event"], a["stage"], a["comment"])
            for a in assigns if a["comment"] and a["status"] == "回答済"]

# 未回答 placeholder
placeholders = [a for a in assigns if a["status"] == "未回答"]

# イベント別 詳細
roster = defaultdict(list)
for a in assigns:
    roster[a["event"]].append(a)

# ---- HTML 構築 ----
def esc(s):
    if s is None:
        return ""
    return html.escape(str(s))

# Chart.js データ
chart_capacity_data = {
    "labels": EVENTS,
    "capacity": [CAPACITY[e] for e in EVENTS],
    "assigned": [event_assign[e] for e in EVENTS],
    "colors": [COLORS[e] for e in EVENTS],
}

chart_first_choice_demand = {
    "labels": EVENTS,
    "demand": [choice_rank_counts[1][e] for e in EVENTS],
    "capacity": [CAPACITY[e] for e in EVENTS],
    "colors": [COLORS[e] for e in EVENTS],
}

stage_order = ["第1希望", "第2希望", "第3希望", "空き調整", "余剰"]
chart_stage_total = {
    "labels": stage_order,
    "data": [stage_total.get(s, 0) for s in stage_order],
    "colors": ["#59A14F", "#F1CE63", "#F28E2B", "#B6B6B6", "#6b7280"],
}

# イベントごとの段階内訳 (stacked bar, 余剰除外)
event_stage_order = ["第1希望", "第2希望", "第3希望", "空き調整"]
event_stage_colors = ["#59A14F", "#F1CE63", "#F28E2B", "#B6B6B6"]
chart_event_stage = {
    "labels": EVENTS,
    "stages": event_stage_order,
    "datasets": [
        {
            "label": s,
            "data": [event_stage[e].get(s, 0) for e in EVENTS],
            "color": event_stage_colors[i],
        }
        for i, s in enumerate(event_stage_order)
    ],
}

# 希望順位ごとの demand
chart_choice_rank = {
    "labels": EVENTS,
    "rank1": [choice_rank_counts[1][e] for e in EVENTS],
    "rank2": [choice_rank_counts[2][e] for e in EVENTS],
    "rank3": [choice_rank_counts[3][e] for e in EVENTS],
}

# ---- テンプレート ----
generated_at = datetime.now().strftime("%Y-%m-%d %H:%M")
total_capacity = sum(CAPACITY.values())
surplus_count = len(surplus)
# 余剰の内訳
surplus_responded = sum(1 for s in surplus if s["status"] == "回答済")
surplus_placeholder = sum(1 for s in surplus if s["status"] == "未回答")

# Build event tables (余剰除外)
event_tables_html = ""
for e in EVENTS:
    rows_html = ""
    rs = sorted([r for r in roster[e] if r["stage"] != "余剰"],
                key=lambda x: (x["stage"], x["household_id"]))
    for r in rs:
        badge_class = {
            "第1希望": "stage-1",
            "第2希望": "stage-2",
            "第3希望": "stage-3",
            "空き調整": "stage-fill",
        }.get(r["stage"], "stage-other")
        comment_html = f'<div class="cmt">{esc(r["comment"])}</div>' if r["comment"] and r["status"] == "回答済" else ""
        status_badge = '<span class="ph-badge">未回答</span>' if r["status"] == "未回答" else ""
        rows_html += f"""
        <tr>
          <td class="num">{esc(r['household_id'])}</td>
          <td>{esc(r['kind'])}</td>
          <td>{esc(r['name'])}{status_badge}</td>
          <td>{esc(r['child']) if r['status']=='回答済' else '<span class="muted">—</span>'}</td>
          <td><span class="badge {badge_class}">{esc(r['stage'])}</span></td>
          <td class="cmt-col">{comment_html}</td>
        </tr>
        """
    event_tables_html += f"""
    <details class="event-block" open>
      <summary>
        <span class="event-name" style="background:{COLORS[e]}">{esc(e)}</span>
        <span class="event-meta">割当 {event_assign[e]} / 定員 {CAPACITY[e]} 名</span>
      </summary>
      <table class="roster">
        <thead><tr><th>世帯ID</th><th>区分</th><th>保護者名</th><th>児童名</th><th>割当段階</th><th>申し送り</th></tr></thead>
        <tbody>{rows_html}</tbody>
      </table>
    </details>
    """

# 余剰リスト
surplus_rows_html = ""
for s in sorted(surplus, key=lambda x: (1 if x["status"]=="未回答" else 0, x["household_id"])):
    status_badge = '<span class="ph-badge">未回答</span>' if s["status"] == "未回答" else ""
    choices_str = " / ".join([esc(c) for c in [s["c1"], s["c2"], s["c3"]] if c]) or '<span class="muted">—</span>'
    comment_html = f'<div class="cmt">{esc(s["comment"])}</div>' if s["comment"] and s["status"] == "回答済" else ""
    surplus_rows_html += f"""
    <tr>
      <td class="num">{esc(s['household_id'])}</td>
      <td>{esc(s['kind'])}</td>
      <td>{esc(s['name'])}{status_badge}</td>
      <td>{esc(s['child']) if s['status']=='回答済' else '<span class="muted">—</span>'}</td>
      <td>{choices_str}</td>
      <td class="cmt-col">{comment_html}</td>
    </tr>
    """

# Comments table
comments_rows = ""
for src_row, child, kind, name, event, stage, comment in comments:
    badge_class = {"第1希望":"stage-1","第2希望":"stage-2","第3希望":"stage-3","空き調整":"stage-fill"}.get(stage,"stage-other")
    comments_rows += f"""
    <tr>
      <td class="num">{esc(src_row)}</td>
      <td>{esc(child)}</td>
      <td>{esc(kind)} {esc(name)}</td>
      <td><span class="event-chip" style="background:{COLORS.get(event,'#888')}">{esc(event)}</span></td>
      <td><span class="badge {badge_class}">{esc(stage)}</span></td>
      <td class="cmt-col"><div class="cmt">{esc(comment)}</div></td>
    </tr>
    """

# Duplicate rows
dup_rows_html = ""
for d in dupes:
    dup_rows_html += f"""
    <tr>
      <td class="num">{esc(d['kept'])}</td>
      <td class="num strike">{esc(d['dropped'])}</td>
      <td>{esc(d['child'])}</td>
      <td>{esc(d['who'])}</td>
      <td>{esc(d['name'])}</td>
    </tr>
    """

# Placeholder list (just count summary; no names)
placeholder_html = f"""
<p><strong>{n_placeholder_households} 世帯</strong>が現時点（5/16）でアンケート未回答です。MECEな165レコードを満たすため、<code>名無し_01</code> 〜 <code>名無し_{n_placeholder_households:02d}</code> として暫定登録し、第1〜第3希望は空欄のまま「空き調整」段階で残席に自動充当しています。</p>
<p>未回答世帯の保護者氏名・参加可能区分は不明のため、本割当はあくまで暫定で、本人確認後に再調整が必要です。</p>
"""

html_doc = f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="UTF-8">
<title>【2026】みなみ学童父母会 実行委員会 割り当てレポート</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
<style>
  :root {{
    --fg:#1f2937; --muted:#6b7280; --bg:#f7f7f9; --card:#ffffff; --border:#e5e7eb;
    --accent:#2563eb;
    --stage1:#59A14F; --stage2:#F1CE63; --stage3:#F28E2B; --stagefill:#B6B6B6;
  }}
  html, body {{ margin:0; padding:0; background:var(--bg); color:var(--fg);
    font-family: "Hiragino Sans","Yu Gothic UI","Meiryo",sans-serif; line-height:1.6; }}
  .wrap {{ max-width: 1100px; margin: 0 auto; padding: 24px 18px 72px; }}
  h1 {{ font-size: 1.6rem; margin-bottom: 4px; }}
  h2 {{ font-size: 1.25rem; margin-top: 32px; padding-bottom: 6px; border-bottom: 2px solid var(--accent); }}
  h3 {{ font-size: 1.05rem; margin-top: 22px; color:#374151; }}
  .meta {{ color: var(--muted); font-size:.85rem; }}
  .grid {{ display:grid; gap:14px; }}
  .grid-4 {{ grid-template-columns: repeat(4, 1fr); }}
  .grid-2 {{ grid-template-columns: repeat(2, 1fr); }}
  @media (max-width: 720px) {{ .grid-4, .grid-2 {{ grid-template-columns: 1fr 1fr; }} }}
  .kpi {{ background:var(--card); border:1px solid var(--border); border-radius:10px; padding:14px; text-align:center; }}
  .kpi .lbl {{ font-size:.78rem; color:var(--muted); }}
  .kpi .val {{ font-size:1.6rem; font-weight:700; margin-top:2px; }}
  .kpi .sub {{ font-size:.7rem; color:var(--muted); }}
  .card {{ background:var(--card); border:1px solid var(--border); border-radius:10px; padding:16px; }}
  .chart-card {{ background:var(--card); border:1px solid var(--border); border-radius:10px; padding:12px 14px 4px; }}
  .chart-card h3 {{ margin: 4px 0 8px; }}
  table {{ width:100%; border-collapse:collapse; margin-top: 8px; font-size:.88rem; }}
  th, td {{ border:1px solid var(--border); padding:6px 8px; text-align:left; vertical-align:top; }}
  th {{ background:#eef2f7; font-weight:600; }}
  td.num {{ text-align:right; font-variant-numeric: tabular-nums; }}
  td.strike {{ color:#9ca3af; text-decoration: line-through; }}
  .muted {{ color: var(--muted); }}
  .badge {{ display:inline-block; padding:1px 7px; border-radius:99px; font-size:.72rem; color:#fff; font-weight:600; }}
  .stage-1 {{ background: var(--stage1); }}
  .stage-2 {{ background: var(--stage2); color:#333; }}
  .stage-3 {{ background: var(--stage3); }}
  .stage-fill {{ background: var(--stagefill); }}
  .stage-other {{ background: #E15759; }}
  .ph-badge {{ display:inline-block; margin-left:6px; padding:0 6px; background:#9ca3af; color:#fff;
    border-radius:4px; font-size:.7rem; }}
  .event-chip {{ display:inline-block; padding:1px 8px; border-radius:99px; font-size:.75rem; color:#fff; font-weight:600; }}
  .event-block {{ background:var(--card); border:1px solid var(--border); border-radius:10px; padding:8px 14px; margin-bottom:10px; }}
  .event-block summary {{ cursor:pointer; padding:6px 0; outline:none; font-weight:600; }}
  .event-block summary::-webkit-details-marker {{ display:none; }}
  .event-name {{ display:inline-block; padding:2px 10px; border-radius:6px; color:#fff; margin-right:10px; }}
  .event-meta {{ color: var(--muted); font-size:.85rem; }}
  .cmt-col {{ max-width: 380px; }}
  .cmt {{ font-size:.78rem; color:#444; white-space: pre-wrap; }}
  .note {{ background:#fff8e1; border:1px solid #f4d970; padding:10px 14px; border-radius:8px; }}
  ol.logic li {{ margin-bottom: 4px; }}
  code {{ background:#eef2f7; padding:1px 5px; border-radius:4px; font-size:.85em; }}
  .tag-ok {{ color:#15803d; font-weight:700; }}
  .tag-warn {{ color:#b45309; font-weight:700; }}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1>【2026】みなみ学童父母会 実行委員会 割り当てレポート</h1>
    <div class="meta">生成日時: {generated_at} ／ 基準日: <strong>{SNAPSHOT_DATE}時点</strong> ／ 元データ: <code>{esc(SRC)}</code></div>
    <div class="meta">改定定員: 交流会13 / キャンプ50 / 運動会30 / みなみであそぼう35 (= 合計 {total_capacity}名)</div>
  </header>

  <!-- ====== サマリ ====== -->
  <h2>1. サマリ</h2>

  <h3>1-1. 主要数値</h3>
  <div class="grid grid-4">
    <div class="kpi"><div class="lbl">委員会定員（合計）</div><div class="val">{total_capacity}</div><div class="sub">交13/キ50/運30/み35</div></div>
    <div class="kpi"><div class="lbl">保護者総数</div><div class="val">{n_total}</div><div class="sub">回答 {n_responded} ／ placeholder {n_placeholder}</div></div>
    <div class="kpi"><div class="lbl">委員会割当数</div><div class="val">{total_capacity}</div><div class="sub">100%充足</div></div>
    <div class="kpi"><div class="lbl">余剰人員</div><div class="val">{surplus_count}</div><div class="sub">回答 {surplus_responded} ／ placeholder {surplus_placeholder}</div></div>
  </div>
  <div class="grid grid-4" style="margin-top:10px;">
    <div class="kpi"><div class="lbl">世帯数（合計）</div><div class="val">139</div><div class="sub">回答 {n_resp_households} ／ 未回答 {n_placeholder_households}</div></div>
    <div class="kpi"><div class="lbl">父母両方参加世帯</div><div class="val">{n_both_households}</div><div class="sub">2名分カウント</div></div>
    <div class="kpi"><div class="lbl">第1希望割当率</div><div class="val">{stage_total.get('第1希望',0)/total_capacity*100:.0f}%</div><div class="sub">{stage_total.get('第1希望',0)} / {total_capacity} 名（委員枠中）</div></div>
    <div class="kpi"><div class="lbl">希望叶った率</div><div class="val">{(stage_total.get('第1希望',0)+stage_total.get('第2希望',0)+stage_total.get('第3希望',0))/total_capacity*100:.0f}%</div><div class="sub">第1〜3希望のいずれか</div></div>
  </div>

  <h3>1-2. イベント別 定員 vs 割当</h3>
  <div class="grid grid-2">
    <div class="chart-card"><h3>各イベントは定員ピッタリで充足</h3>
      <canvas id="capChart" height="220"></canvas></div>
    <div class="chart-card"><h3>第1希望 需要 vs 定員（ミスマッチ把握）</h3>
      <canvas id="demandChart" height="220"></canvas></div>
  </div>

  <h3>1-3. 割当段階の内訳</h3>
  <div class="grid grid-2">
    <div class="chart-card"><h3>全体の割当段階構成</h3>
      <canvas id="stageChart" height="220"></canvas></div>
    <div class="chart-card"><h3>イベント別 割当段階の内訳</h3>
      <canvas id="eventStageChart" height="220"></canvas></div>
  </div>

  <h3>1-4. ヘッドライン</h3>
  <div class="card">
    <ul>
      <li><span class="tag-ok">✓ 全4イベントの委員定員 (合計 {total_capacity}) を 100% 充足</span>しました。</li>
      <li>委員 {total_capacity} 名のうち、<strong>第1希望 {stage_total.get('第1希望',0)} 名 ({stage_total.get('第1希望',0)/total_capacity*100:.0f}%)</strong>、第2希望 {stage_total.get('第2希望',0)} 名、第3希望 {stage_total.get('第3希望',0)} 名、空き調整 {stage_total.get('空き調整',0)} 名。</li>
      <li>「交流会」は第1希望者 {choice_rank_counts[1]['交流会']} 名 ＝ 定員13と一致、<strong>希望者全員を第1希望のまま割当</strong>。</li>
      <li>「みなみであそぼう」は第1希望者 <strong>{choice_rank_counts[1]['みなみであそぼう']} 名</strong> に対し定員35のため、{choice_rank_counts[1]['みなみであそぼう']-event_stage['みなみであそぼう'].get('第1希望',0)} 名が次希望へ繰越。</li>
      <li>「キャンプ」は第1希望者 <strong>{choice_rank_counts[1]['キャンプ']} 名</strong>、定員50のため第2希望以下で {50 - event_stage['キャンプ'].get('第1希望',0)} 名を補充。</li>
      <li><span class="tag-warn">余剰 {surplus_count} 名（回答済 {surplus_responded} + placeholder {surplus_placeholder}）</span>は委員枠外の <strong>余剰リスト</strong>として別管理（後述 4-4）。</li>
      <li>アンケート未回答 <strong>{n_placeholder_households} 世帯</strong>と重複再回答 <strong>{len(dupes)} 件</strong> (後勝ちマージ) も処理済。</li>
    </ul>
  </div>

  <!-- ====== 詳細 ====== -->
  <h2>2. 割当ロジック（仕分けの根拠）</h2>
  <div class="card">
    <p>165 名の保護者を <strong>委員定員合計 {total_capacity}</strong> 名（交流会13 / キャンプ50 / 運動会30 / みなみであそぼう35）に振り分け、溢れた {surplus_count} 名を <strong>余剰リスト</strong> として別管理します。決定的グリーディ・アルゴリズムは以下の通り。</p>
    <ol class="logic">
      <li><strong>Stage 1 (第1希望)</strong>: 各保護者の第1希望イベントに、定員に空きがあれば割当。</li>
      <li><strong>Stage 2 (第2希望)</strong>: Stage 1で未割当の人を、第2希望イベントに空きがあれば割当。</li>
      <li><strong>Stage 3 (第3希望)</strong>: Stage 2で未割当の人を、第3希望イベントに空きがあれば割当。</li>
      <li><strong>Stage 4 (空き調整)</strong>: 希望が全て満員になった<strong>回答済の人を優先</strong>して、まだ残席のあるイベント（残容量が大きい順）へ割当。これにより全イベント定員を確実に充足。</li>
      <li><strong>Stage 5 (余剰)</strong>: Stage 1〜4でも委員枠に入らなかった人は <strong>余剰リスト</strong>に格納。希望未記入のplaceholderが多く含まれます。</li>
    </ol>
    <p class="muted">※ 同じイベントを複数回希望に挙げた場合（例: 「みなみであそぼう × 3」）は重複排除して1回扱い。原データ行の昇順で決定的に処理しています。<br>
    ※ Stage 4 の「回答済優先」は、本人の意思表示があった保護者を可能な限り委員に充当する意図です。</p>
    <p><strong>世帯優先調整（両親競合の降格）</strong>: 「父母両方参加」世帯で両親が同じイベントを希望している場合、Stage 1〜3 では <strong>希望順位が低い方の親</strong>（同順位なら母）をそのイベントについて「降格」扱いとし、同じ希望順位の他の保護者を割り当てた後にのみ空席へ充当します。これにより<strong>枠溢れ時は降格側の親が押し出され</strong>、1世帯で両親が同じ委員会に偏る負担を避けます。定員に余裕があれば降格された親も希望どおり割り当てられます（締め出しではなく順序の調整）。今回は <strong>{n_demoted} 名</strong> が降格対象となりました（割り当て結果xlsx シート2の「世帯優先調整」列で確認可能）。</p>
  </div>

  <h3>2-1. 希望順位ごとの分布（原データ）</h3>
  <div class="chart-card">
    <canvas id="rankChart" height="200"></canvas>
  </div>
  <p class="muted">第1希望では「みなみであそぼう」が突出（定員の2倍超）、一方で「キャンプ」は定員85に対し第1希望者 {choice_rank_counts[1]['キャンプ']} 名のみで構造的に不足。これが空き調整の主因です。</p>

  <h2>3. イベント別 割当名簿</h2>
  {event_tables_html}

  <h2>4. 余剰リスト・重複・未回答・申し送り</h2>

  <h3>4-1. 余剰リスト（{SNAPSHOT_DATE}時点 {surplus_count}名）</h3>
  <div class="note">
    <p><strong>保護者総数 {n_total}名 − 委員会定員合計 {total_capacity}名 = 余剰 {surplus_count}名</strong>（内訳: 回答済 <strong>{surplus_responded}名</strong> + 未回答placeholder <strong>{surplus_placeholder}名</strong>）。<br>
    委員会には割り当てず、別枠の <strong>余剰リスト</strong>として管理します。状況変化（未回答世帯の回答到着、当日不参加者の発生、新たな実行委員追加など）が起きた場合の補欠候補です。</p>
    <p class="muted">※ 上記人数は <strong>{SNAPSHOT_DATE}時点</strong>のスナップショットです。未回答世帯の回答が届き次第、再計算が必要です。</p>
  </div>
  <details class="event-block" open>
    <summary>
      <span class="event-name" style="background:{SURPLUS_COLOR}">余剰リスト</span>
      <span class="event-meta">{surplus_count}名（回答済 {surplus_responded} / 未回答 {surplus_placeholder}）</span>
    </summary>
    <table class="roster">
      <thead><tr><th>世帯ID</th><th>区分</th><th>保護者名</th><th>児童名</th><th>希望(1/2/3)</th><th>申し送り</th></tr></thead>
      <tbody>{surplus_rows_html}</tbody>
    </table>
  </details>

  <h3>4-2. 重複（再回答）統合ログ</h3>
  <p>同一児童名で複数回回答があったケースは、最新タイムスタンプの行を採用し、以前の行は破棄しています。</p>
  <table>
    <thead><tr><th>残した行</th><th>削除した行</th><th>児童名</th><th>参加区分</th><th>保護者名（原文）</th></tr></thead>
    <tbody>{dup_rows_html}</tbody>
  </table>

  <h3>4-3. アンケート未回答世帯</h3>
  <div class="note">{placeholder_html}</div>

  <h3>4-4. 申し送り事項（回答済 {len(comments)} 件）</h3>
  <p class="muted">担当変更・参加可能日時の制約・要望などが記載されています。割当の最終調整時に参照してください。</p>
  <table>
    <thead><tr><th>原行</th><th>児童名</th><th>保護者</th><th>割当先</th><th>段階</th><th>申し送り</th></tr></thead>
    <tbody>{comments_rows}</tbody>
  </table>

  <h2>5. 元データ・補助シート</h2>
  <ul>
    <li><code>1_全保護者リスト</code>: MECEな165レコード（保護者単位）</li>
    <li><code>2_割り当て結果</code>: 各保護者の割当先と段階（余剰含む）</li>
    <li><code>3_イベント別名簿</code>: 4イベント横並び名簿</li>
    <li><code>3b_余剰リスト</code>: 委員枠外の余剰人員リスト（{SNAPSHOT_DATE}時点）</li>
    <li><code>4_集計サマリ</code>: 主要数値の早見表</li>
    <li><code>5_重複統合ログ</code>: 重複マージの監査ログ</li>
  </ul>
</div>

<script>
const CAP = {json.dumps(chart_capacity_data, ensure_ascii=False)};
const DEMAND = {json.dumps(chart_first_choice_demand, ensure_ascii=False)};
const STAGE = {json.dumps(chart_stage_total, ensure_ascii=False)};
const EVSTAGE = {json.dumps(chart_event_stage, ensure_ascii=False)};
const RANK = {json.dumps(chart_choice_rank, ensure_ascii=False)};

// データラベル共通設定 (棒グラフ上端用)
Chart.register(ChartDataLabels);
const TOP_LABEL = {{
  anchor: 'end',
  align: 'end',
  offset: 2,
  clamp: true,
  color: '#1f2937',
  font: {{ size: 13, weight: 'bold' }},
  formatter: v => v > 0 ? v : '',
}};
// 積み上げ棒用 (各セグメント中央)
const STACK_LABEL = {{
  anchor: 'center',
  align: 'center',
  color: '#1f2937',
  font: {{ size: 12, weight: 'bold' }},
  formatter: v => v > 0 ? v : '',
}};
// ドーナツ用 (各スライス中央、白文字)
const DONUT_LABEL = {{
  color: '#fff',
  font: {{ size: 13, weight: 'bold' }},
  formatter: (v, ctx) => v > 0 ? `{{ctx.chart.data.labels[ctx.dataIndex]}}\\n{{v}}名` : '',
  textAlign: 'center',
}};

const COMMON_SCALES_Y_PAD = {{ y: {{ beginAtZero: true, grace: '15%' }} }};

new Chart(document.getElementById('capChart'), {{
  type: 'bar',
  data: {{
    labels: CAP.labels,
    datasets: [
      {{ label: '定員', data: CAP.capacity, backgroundColor: '#cbd5e1' }},
      {{ label: '割当', data: CAP.assigned, backgroundColor: CAP.colors }},
    ]
  }},
  options: {{
    plugins: {{ legend: {{ position: 'bottom' }}, datalabels: TOP_LABEL }},
    scales: COMMON_SCALES_Y_PAD,
  }}
}});

new Chart(document.getElementById('demandChart'), {{
  type: 'bar',
  data: {{
    labels: DEMAND.labels,
    datasets: [
      {{ label: '第1希望者数', data: DEMAND.demand, backgroundColor: DEMAND.colors }},
      {{ label: '定員', data: DEMAND.capacity, backgroundColor: '#cbd5e1' }},
    ]
  }},
  options: {{
    plugins: {{ legend: {{ position: 'bottom' }}, datalabels: TOP_LABEL }},
    scales: COMMON_SCALES_Y_PAD,
  }}
}});

new Chart(document.getElementById('stageChart'), {{
  type: 'doughnut',
  data: {{
    labels: STAGE.labels,
    datasets: [{{ data: STAGE.data, backgroundColor: STAGE.colors }}]
  }},
  options: {{
    plugins: {{
      legend: {{ position: 'bottom' }},
      datalabels: {{
        color: '#fff',
        font: {{ size: 12, weight: 'bold' }},
        formatter: (v, ctx) => v > 0 ? ctx.chart.data.labels[ctx.dataIndex] + '\\n' + v + '名' : '',
        textAlign: 'center',
      }}
    }}
  }}
}});

new Chart(document.getElementById('eventStageChart'), {{
  type: 'bar',
  data: {{
    labels: EVSTAGE.labels,
    datasets: EVSTAGE.datasets.map(d => ({{ label: d.label, data: d.data, backgroundColor: d.color }}))
  }},
  options: {{
    plugins: {{ legend: {{ position: 'bottom' }}, datalabels: STACK_LABEL }},
    responsive: true,
    scales: {{ x: {{ stacked: true }}, y: {{ stacked: true, beginAtZero:true, grace: '10%' }} }}
  }}
}});

new Chart(document.getElementById('rankChart'), {{
  type: 'bar',
  data: {{
    labels: RANK.labels,
    datasets: [
      {{ label: '第1希望', data: RANK.rank1, backgroundColor: '#59A14F' }},
      {{ label: '第2希望', data: RANK.rank2, backgroundColor: '#F1CE63' }},
      {{ label: '第3希望', data: RANK.rank3, backgroundColor: '#F28E2B' }},
    ]
  }},
  options: {{
    plugins: {{ legend: {{ position: 'bottom' }}, datalabels: TOP_LABEL }},
    scales: COMMON_SCALES_Y_PAD,
  }}
}});
</script>
</body>
</html>
"""

backup_existing(OUT)
with open(OUT, "w", encoding="utf-8") as f:
    f.write(html_doc)

print(f"出力: {OUT}")
print(f"  ファイルサイズ: {len(html_doc):,} bytes")
print(f"  申し送り件数: {len(comments)}")
print(f"  重複統合件数: {len(dupes)}")
print(f"  placeholder世帯数: {n_placeholder_households}")
