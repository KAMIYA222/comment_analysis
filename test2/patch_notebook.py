"""
3点修正:
① STOPWORDS_JA 拡張（そう/やつ/すぎる等を除外）
② 重複クラスタ名: -1/-2 → トップキーワード括弧付与（好意・共感（美味しい）等）
③ Excel に「総評・示唆まとめ」シートを先頭タブとして追加
"""
import json, sys
sys.stdout.reconfigure(encoding="utf-8")

NB = r"C:/Users/richo/test2/comment_analysis/コメント分析_local.ipynb"
with open(NB, encoding="utf-8") as f:
    nb = json.load(f)

def src(cell): return "".join(cell["source"])
def set_src(cell, s): cell["source"] = s.splitlines(keepends=True)

# ──────────────────────────────────────────────
# ① Cell 1: STOPWORDS_JA 拡張
# ──────────────────────────────────────────────
OLD_STOPS = '''# 日本語ストップワード（必要最低限）
STOPWORDS_JA = {
    "これ", "それ", "あれ", "ここ", "そこ", "ため", "よう", "もの", "こと",
    "感じ", "めっちゃ", "ほんと", "本当", "なんか", "ちょっと", "かな",
    "です", "ます", "いる", "ある", "する", "した", "して", "なる",
    "さん", "ちゃん", "くん", "笑", "草", "www"
}'''

NEW_STOPS = '''# 日本語ストップワード（TF-IDF・ワードクラウドから除外する語）
STOPWORDS_JA = {
    # 指示語・代名詞
    "これ", "それ", "あれ", "ここ", "そこ", "あそこ", "こんな", "そんな", "あんな",
    "こう", "そう", "どう", "こちら", "そちら", "あちら", "どちら",
    # 形式名詞・代名詞的名詞
    "もの", "こと", "ため", "よう", "ところ", "はず", "わけ", "つもり",
    "やつ", "奴", "方", "たち", "ども",
    # 程度・接続副詞
    "とても", "すごく", "かなり", "ちょっと", "もっと", "もう", "また", "まだ",
    "なんか", "なんで", "いつも", "ほとんど", "ほんと", "本当", "めっちゃ", "ちゃんと",
    "すぎ", "すぎる", "過ぎ", "過ぎる",
    # 動詞・形容詞（意味薄）
    "感じ", "思う", "思い", "なる", "いる", "ある", "する", "した", "して",
    "てる", "れる", "られる", "できる", "くる", "いく", "もらう", "あげる", "くれる",
    "みる", "見る", "ない",
    # 丁寧語・終助詞
    "です", "ます", "かな", "かも", "よね",
    # 敬称
    "さん", "ちゃん", "くん",
    # SNS系
    "笑", "草", "www", "ww",
}'''

c1_src = src(nb["cells"][1])
assert OLD_STOPS in c1_src, "STOPWORDS_JA が見つかりません"
set_src(nb["cells"][1], c1_src.replace(OLD_STOPS, NEW_STOPS))
print("Cell 1: STOPWORDS_JA 拡張 ✓")

# ──────────────────────────────────────────────
# ② Cell 8: 重複クラスタ名の差別化
# ──────────────────────────────────────────────
OLD_DEDUP = '''# ④ クラスタ名重複排除（同名に -1, -2 サフィックス付与）
seen_labels = {}
for row in cluster_rows:
    lbl = row["cluster_label"]
    if lbl in seen_labels:
        seen_labels[lbl] += 1
        new_lbl = f"{lbl}-{seen_labels[lbl]}"
        row["cluster_label"] = new_lbl
        row["theme_description"] = row["theme_description"].replace(lbl, new_lbl, 1)
    else:
        seen_labels[lbl] = 0'''

NEW_DEDUP = '''# ④ 重複クラスタ名の差別化: 同名クラスタはトップキーワードを括弧で付与
# 例: 好意・共感 が4つ → 好意・共感（美味しい）/ 好意・共感（リピート）...
from collections import Counter as _Counter
_lbl_counts = _Counter(r["cluster_label"] for r in cluster_rows)
for row in cluster_rows:
    lbl = row["cluster_label"]
    if _lbl_counts[lbl] > 1:
        kws = [k.strip() for k in row["keywords"].split(",") if k.strip()]
        top_kw = kws[0] if kws else ""
        if top_kw:
            new_lbl = f"{lbl}（{top_kw}）"
            row["cluster_label"] = new_lbl
            row["theme_description"] = row["theme_description"].replace(lbl, new_lbl, 1)'''

c8_src = src(nb["cells"][8])
assert OLD_DEDUP in c8_src, "dedup block が見つかりません"
set_src(nb["cells"][8], c8_src.replace(OLD_DEDUP, NEW_DEDUP))
print("Cell 8: クラスタ重複差別化 ✓")

# ──────────────────────────────────────────────
# ③ Cell 12: 総評シート追加 + 細かい修正
# ──────────────────────────────────────────────
NEW_CELL12 = r'''from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from datetime import datetime as _dt
import os as _os

comment_level_result = df[[
    "投稿主", "投稿内容", "コメント", "コメント_clean",
    "感情", "感情スコア",
    "Positive_score", "Neutral_score", "Negative_score",
    "低信頼度フラグ",
    "cluster_id", "cluster_label",
    "cluster_theme_description", "cluster_keyword_label",
]].copy()

with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
    comment_level_result.to_excel(writer, sheet_name="コメント詳細", index=False)
    cluster_summary.to_excel(writer, sheet_name="クラスタ分析", index=False)
    post_summary.to_excel(writer, sheet_name="投稿別サマリー", index=False)
    influencer_summary.to_excel(writer, sheet_name="投稿主別サマリー", index=False)
    overall_sentiment.to_excel(writer, sheet_name="全体感情分布", index=False)

wb = load_workbook(OUTPUT_EXCEL)

HEADER_FILL = PatternFill("solid", fgColor="4472C4")
HEADER_FONT = Font(color="FFFFFF", bold=True)

# 0.00%表示対象列。number_formatのみ変更し元データ値の精度は保持
PCT_COLS = {
    "感情スコア", "Positive_score", "Neutral_score", "Negative_score",
    "Positive比率", "Neutral比率", "Negative比率", "構成比", "比率",
}

def _format_sheet(ws):
    header_row = [cell.value for cell in ws[1]]
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    pct_cols = {idx for idx, name in enumerate(header_row, 1) if name in PCT_COLS}
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if cell.column in pct_cols:
                cell.number_format = "0.00%"
    for col_idx, col_cells in enumerate(ws.columns, 1):
        max_len = 0
        for cell in col_cells:
            try:
                val = str(cell.value) if cell.value is not None else ""
                max_len = max(max_len, len(val))
            except Exception:
                pass
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 40)

for sname in wb.sheetnames:
    _format_sheet(wb[sname])

# ─── 総評・示唆まとめシート（先頭タブ）─────────────────────────
def _build_summary_rows():
    rows = []  # (key_text, val_text, is_section, is_highlight)
    def section(t): rows.append(("■ " + t, "", True, False))
    def kv(k, v, hi=False): rows.append((k, str(v), False, hi))
    def blank(): rows.append(("", "", False, False))

    section("分析概要")
    kv("分析日", _dt.now().strftime("%Y年%m月%d日"))
    kv("分析対象コメント数", f"{len(df):,} 件")
    kv("投稿主数", f"{df['投稿主'].nunique()} 名")
    kv("投稿数", f"{df['投稿キー'].nunique()} 件")
    blank()

    section("全体感情分布")
    ov = overall_sentiment.set_index("感情")["比率"].to_dict()
    pos_r = float(ov.get("Positive", 0))
    neu_r = float(ov.get("Neutral", 0))
    neg_r = float(ov.get("Negative", 0))
    kv("Positive", f"{pos_r:.1%}")
    kv("Neutral",  f"{neu_r:.1%}")
    kv("Negative", f"{neg_r:.1%}")
    if pos_r >= 0.65:
        j = "ポジティブ反応が65%超。ブランド好意度は良好で、施策方向性は維持してよい。"
    elif pos_r >= 0.50:
        j = "ポジティブが過半数だが改善余地あり。ネガティブ要因の特定と解消を進めたい。"
    elif neg_r >= 0.30:
        j = "ネガティブ反応が30%超。コンテンツや訴求方法の早急な見直しを推奨。"
    else:
        j = "中立反応が中心。エンゲージメントを高める施策（CTA・世界観訴求等）を検討。"
    kv("→ 全体判定", j, hi=True)
    blank()

    section("注目ポイント")
    top_c = cluster_summary.iloc[0]
    kv("最大クラスタ",
       f"「{top_c['cluster_label']}」— {int(top_c['件数'])}件 ({top_c['構成比']:.1%})  "
       f"キーワード: {top_c['keywords']}  "
       f"代表: {str(top_c.get('代表コメント1',''))[:60]}",
       hi=True)

    pc = cluster_summary[cluster_summary["cluster_label"].str.contains("購買|質問|情報", na=False)]
    if len(pc) > 0:
        p = pc.iloc[0]
        kv("購買・情報ニーズクラスタ",
           f"「{p['cluster_label']}」{int(p['件数'])}件 ({p['構成比']:.1%}) "
           f"— 商品詳細・購入導線の強化を検討", hi=True)

    if len(influencer_summary) >= 1:
        tp = influencer_summary.sort_values("Positive比率", ascending=False).iloc[0]
        kv("最高ポジティブ投稿主",
           f"「{tp['投稿主']}」Positive {float(tp['Positive比率']):.1%} — 参考にすべきコンテンツパターン")

    if len(influencer_summary) >= 1:
        tn = influencer_summary.sort_values("Negative比率", ascending=False).iloc[0]
        if float(tn["Negative比率"]) >= 0.20:
            kv("高ネガティブ投稿主（要注意）",
               f"「{tn['投稿主']}」Negative {float(tn['Negative比率']):.1%} — 表現・訴求の見直しを推奨", hi=True)

    lc = (df["低信頼度フラグ"] == "要確認").sum()
    lc_r = lc / len(df)
    if lc_r >= 0.10:
        kv("判定不確実コメント（要確認）",
           f"{lc}件 ({lc_r:.1%}) — 感情判定スコアが低く手動確認を推奨", hi=True)

    nc = cluster_summary[cluster_summary["Negative比率"] >= 0.40]
    if len(nc) > 0:
        n = nc.iloc[0]
        kv("高ネガティブクラスタ",
           f"「{n['cluster_label']}」Negative {float(n['Negative比率']):.1%} — 内容精査を推奨", hi=True)
    blank()

    section("総合示唆")
    suggestions = []
    if pos_r >= 0.60:
        suggestions.append("全体として好意的な反応が多く、現在の施策方向性は維持してよい。継続モニタリングでトレンド変化を捉えること。")
    if neg_r >= 0.20:
        suggestions.append("ネガティブ反応を引き起こしているコンテンツ・投稿主を特定し、表現の自然化・広告感の軽減を図ること。")
    if len(pc) > 0:
        suggestions.append("購買・情報ニーズのクラスタが存在するため、商品詳細ページやリンクへの導線を強化すると成果につながりやすい。")
    if not suggestions:
        suggestions.append("各投稿主のコンテンツ特性を分析し、ポジティブ反応を生みやすいパターンを特定・横展開することを推奨。")
    for i, s in enumerate(suggestions, 1):
        kv(f"示唆{i}", s)
    return rows

SECT_FILL  = PatternFill("solid", fgColor="2E4057")
SECT_FONT  = Font(color="FFFFFF", bold=True, size=11)
HIGHL_FILL = PatternFill("solid", fgColor="FFF2CC")
KEY_FONT   = Font(bold=True)

summary_ws = wb.create_sheet("総評・示唆まとめ", 0)
summary_ws.column_dimensions["A"].width = 28
summary_ws.column_dimensions["B"].width = 80

for row_idx, (key, val, is_sect, is_hi) in enumerate(_build_summary_rows(), 1):
    kc = summary_ws.cell(row=row_idx, column=1, value=key)
    vc = summary_ws.cell(row=row_idx, column=2, value=val)
    if is_sect:
        for c in [kc, vc]:
            c.fill = SECT_FILL
            c.font = SECT_FONT
    elif is_hi:
        for c in [kc, vc]:
            c.fill = HIGHL_FILL
        kc.font = KEY_FONT
    elif key:
        kc.font = KEY_FONT
    vc.alignment = Alignment(wrap_text=True, vertical="top")

# ─── グラフ一覧シート ──────────────────────────────────────────
chart_ws = wb.create_sheet("グラフ一覧")
chart_ws["A1"] = "分析グラフ一覧"
chart_ws["A2"] = "Pythonで自動生成した可視化グラフ"

image_layout = [
    ("overall_sentiment_bar.png",        "A4"),
    ("positive_ratio_by_influencer.png", "J4"),
    ("cluster_volume_bar.png",           "A28"),
    ("wordcloud_overall.png",            "J28"),
]
extra_row = 52
for _cid in cluster_summary.head(min(3, len(cluster_summary)))["cluster_id"].tolist():
    fname = f"wordcloud_cluster_{_cid}.png"
    if fname in GENERATED_IMAGE_PATHS:
        image_layout.append((fname, f"A{extra_row}"))
        extra_row += 24

for fname, cell_pos in image_layout:
    fpath = GENERATED_IMAGE_PATHS.get(fname)
    if fpath and _os.path.exists(fpath):
        try:
            img = XLImage(fpath)
            img.width = int(img.width * 0.62)
            img.height = int(img.height * 0.62)
            chart_ws.add_image(img, cell_pos)
        except Exception as e:
            print(f"画像貼付スキップ ({fname}): {e}")

wb.save(OUTPUT_EXCEL)
print(f"出力完了: {OUTPUT_EXCEL}")
'''

set_src(nb["cells"][12], NEW_CELL12)
print("Cell 12: 総評シート追加・書式修正 ✓")

with open(NB, "w", encoding="utf-8") as f:
    json.dump(nb, f, ensure_ascii=False, indent=1)
print("保存完了:", NB)
