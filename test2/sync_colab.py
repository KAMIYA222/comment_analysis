"""
コメント分析_local.ipynb の変更を コメント分析_Colab.ipynb に同期する。
Colab固有の部分（インストール/ファイルupload/download/フォントパス）は保持。
"""
import json, sys
sys.stdout.reconfigure(encoding="utf-8")

LOCAL = r"C:/Users/richo/test2/comment_analysis/コメント分析_local.ipynb"
COLAB = r"C:/Users/richo/test2/comment_analysis/コメント分析_Colab.ipynb"

with open(LOCAL, encoding="utf-8") as f:
    local_nb = json.load(f)
with open(COLAB, encoding="utf-8") as f:
    colab_nb = json.load(f)

def src(cell): return "".join(cell["source"])
def set_src(cell, s): cell["source"] = s.splitlines(keepends=True)

# Colab コードセルのインデックス
# [9]=インストール [11]=設定 [13]=データ読込 [15]=前処理 [17]=モデル
# [19]=データ実行 [21]=感情分析 [23]=クラスタリング [25]=クラスタ名
# [27]=サマリー [29]=コメント結果 [31]=可視化 [33]=Excel出力

# ── ① 設定セル (Colab[11]) : STOPWORDS_JAを同期。パスはColab用を維持 ──
colab_cfg = colab_nb["cells"][11]
local_cfg_src = src(local_nb["cells"][1])

# localのSTOPWORDS_JAブロック全体を抽出
import re
sw_match = re.search(
    r'(# 日本語ストップワード.*?^STOPWORDS_JA = \{.*?^\})',
    local_cfg_src, re.MULTILINE | re.DOTALL
)
assert sw_match, "STOPWORDS_JA が local で見つかりません"
new_stopwords_block = sw_match.group(1)

colab_cfg_src = src(colab_cfg)
colab_sw_match = re.search(
    r'# 日本語ストップワード.*?^STOPWORDS_JA = \{.*?^\}',
    colab_cfg_src, re.MULTILINE | re.DOTALL
)
assert colab_sw_match, "STOPWORDS_JA が Colab で見つかりません"
colab_cfg_src = colab_cfg_src[:colab_sw_match.start()] + new_stopwords_block + colab_cfg_src[colab_sw_match.end():]

# Colab用パス設定に更新（output/ サブディレクトリなし）
colab_cfg_src = re.sub(
    r'OUTPUT_EXCEL\s*=\s*"output/[^"]*"',
    'OUTPUT_EXCEL = "sns_comment_analysis_japanese_stable.xlsx"',
    colab_cfg_src
)
colab_cfg_src = re.sub(
    r'IMG_DIR\s*=\s*"output/[^"]*"',
    'IMG_DIR = "analysis_images"',
    colab_cfg_src
)
# makedirs: output/ → analysis_images のみ
colab_cfg_src = re.sub(
    r'os\.makedirs\("output(?:/[^"]*)?",\s*exist_ok=True\)\n?',
    '',
    colab_cfg_src
)
# GENERATED_IMAGE_PATHS が未定義なら追加
if "GENERATED_IMAGE_PATHS" not in colab_cfg_src:
    colab_cfg_src += "\nos.makedirs(IMG_DIR, exist_ok=True)\nGENERATED_IMAGE_PATHS = {}\n"
else:
    colab_cfg_src = colab_cfg_src.replace(
        "GENERATED_IMAGE_PATHS = {}",
        f"os.makedirs(IMG_DIR, exist_ok=True)\nGENERATED_IMAGE_PATHS = {{}}"
    )

set_src(colab_cfg, colab_cfg_src)
print("Colab[11]: 設定セル同期 ✓")

# ── ② 前処理セル (Colab[15]) : localの前処理セル全体で上書き ──
set_src(colab_nb["cells"][15], src(local_nb["cells"][3]))
print("Colab[15]: 前処理セル同期 ✓")

# ── ③ 感情分析セル (Colab[21]) ──
set_src(colab_nb["cells"][21], src(local_nb["cells"][6]))
print("Colab[21]: 感情分析セル同期 ✓")

# ── ④ クラスタ名セル (Colab[25]) : 重複排除ロジック同期 ──
set_src(colab_nb["cells"][25], src(local_nb["cells"][8]))
print("Colab[25]: クラスタ名セル同期 ✓")

# ── ⑤ サマリーセル (Colab[27]) ──
set_src(colab_nb["cells"][27], src(local_nb["cells"][9]))
print("Colab[27]: サマリーセル同期 ✓")

# ── ⑥ コメント単位結果セル (Colab[29]) ──
set_src(colab_nb["cells"][29], src(local_nb["cells"][10]))
print("Colab[29]: コメント結果セル同期 ✓")

# ── ⑦ 可視化セル (Colab[31]) ──
set_src(colab_nb["cells"][31], src(local_nb["cells"][11]))
print("Colab[31]: 可視化セル同期 ✓")

# ── ⑧ Excel出力セル (Colab[33]) : localから取得しColab用に調整 ──
excel_src = src(local_nb["cells"][12])

# output/ サブディレクトリ参照を除去（Colabはカレントに直接出力）
excel_src = excel_src.replace('os.makedirs("output", exist_ok=True)\n', '')

# 末尾にColab用ダウンロードを追加
excel_src = excel_src.rstrip()
excel_src += '\n\n# Colabからファイルをダウンロード\nfrom google.colab import files as _colab_files\n_colab_files.download(OUTPUT_EXCEL)\n'

set_src(colab_nb["cells"][33], excel_src)
print("Colab[33]: Excel出力セル同期 ✓")

with open(COLAB, "w", encoding="utf-8") as f:
    json.dump(colab_nb, f, ensure_ascii=False, indent=1)
print("\nColab版保存完了:", COLAB)
