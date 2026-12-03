# -*- coding: utf-8 -*-
"""
============================================================
 日経225オプション ダッシュボード一括生成スクリプト
============================================================
JPX(日本取引所グループ)が無料公開しているデータから、
以下の7種類のチャートをPNG画像として一括生成します。

  1. ボラティリティ・ターム構造 + 想定変動幅 (1_term_structure.png)
       ※次のマイナーSQ限月と次のメジャーSQ限月の2本のみ表示
  2. ボラティリティ・スマイル/スキュー      (2_smile_skew.png)
  3. ガンマ・エクスポージャー GEX          (3_gex.png)
  4. OIミラーチャート(全体)              (4_oi_mirror.png)
  5. OIミラーチャート(ATM±10%ズーム)     (5_oi_mirror_zoom.png)
  6. MAX Pain 分析                       (6_max_pain.png)
  7. ネットポジション・ヒートマップ        (7_net_position.png)

【使い方】ターミナル(コマンドプロンプト)で:
  python jpx_dashboard.py 20260710 --r1    ... 第1報(17:30〜: 当日IV+前営業日OI)
  python jpx_dashboard.py 20260710 --r2    ... 第2報(20:00〜: 当日OI概算)
  python jpx_dashboard.py 20260710 --r3    ... 確報(翌朝3時〜: J-Quants ※契約後実装)
  python jpx_dashboard.py 20260710         ... 段階指定なし(当日OI→無ければ前日OI)
  python jpx_dashboard.py --demo           ... デモデータで動作確認(ネット不要)
  python jpx_dashboard.py 20260710 --inspect ... 建玉xlsxの中身の構造を表示
  ※画像は段階タグ付きで保存されます(例: 20260710_R1_3_gex.png)

【必要なライブラリ】(最初に1回だけインストール)
  pip install pandas numpy matplotlib openpyxl requests

【データソース】
  ・清算値段等CSV(IV/清算価格/残日数など):
      https://www.jpx.co.jp/markets/derivatives/settlement-price/
      → rbYYYYMMDD.csv  (当日16時頃更新)
  ・デリバティブ建玉残高表xlsx(OI):
      https://www.jpx.co.jp/markets/derivatives/trading-volume/
      → YYYYMMDDopen_interest.xlsx  (当日20時頃更新)

※JPXの営業日のみデータが存在します(土日祝は前営業日の日付を指定)。
※GEX・MaxPain等は本スクリプト内の簡易的な計算式による参考値です。
  投資判断は自己責任でお願いします。
============================================================
"""

import io
import os
import re
import sys
import math
import datetime as dt

import numpy as np
import pandas as pd
import matplotlib

matplotlib.use("Agg")  # 画面表示せずファイル保存だけするモード
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter

# ------------------------------------------------------------
# 設定(必要ならここだけ書き換えればOK)
# ------------------------------------------------------------
OUT_DIR = "output"          # 画像の保存先フォルダ
OI_NOTE = ""                # 前営業日OIで代用した場合の注記(自動設定)
STAGE = ""                  # レポート段階: "R1"(17:30) / "R2"(20:00) / "R3"(翌朝・J-Quants)
STAGE_LABELS = {
    "R1": "R1 First Report (17:30 / IV: same-day, OI: prev-day)",
    "R2": "R2 Second Report (20:00 / same-day OI, nearest 3 contract months)",
    "R3": "R3 Final Report (J-Quants full data)",
}
MULTIPLIER = 1000           # 日経225オプション(ラージ)の取引単位
GEX_BAND = 0.20             # GEXの対象範囲(先物±20%)
N_EXPIRIES = 3              # 直近いくつの限月を分析するか
IV_CAP = 60.0               # スマイル図の外れ値カット上限(%)
MAXPAIN_BAND = 0.30         # MaxPain探索をATM±30%に制限
ITM_LIMIT = 0.20            # スマイル図でITM側を描画する深さ(ATM±20%まで)
SMILE_TRADED_ONLY = False   # Trueにすると当日取引のあった銘柄のみ描画
ZOOM_BAND = 0.10            # ズーム版OIミラーの表示範囲(ATM±10%)
HEAT_BIN = 500              # ヒートマップのストライク集計幅(円)
HEAT_BAND = 0.15            # ヒートマップの表示範囲(ATM±15%)

SETTLE_URL = ("https://www.jpx.co.jp/markets/derivatives/settlement-price/"
              "tvdivq00000014l6-att/rb{date}.csv")
OI_URL = ("https://www.jpx.co.jp/markets/derivatives/trading-volume/"
          "tvdivq00000014nn-att/{date}open_interest.xlsx")

# ライト(白ベース)テーマの配色(お好みで変更可)
BG = "#ffffff"
FG = "#24292f"
RED = "#d64550"
BLUE = "#3f7fbf"
GREEN = "#2f9e44"
YELLOW = "#d98b00"
PURPLE = "#7a5af5"


# ------------------------------------------------------------
# 共通ユーティリティ
# ------------------------------------------------------------
def download(url: str, dest: str) -> str:
    """URLからファイルをダウンロードして保存する。既にあれば再利用。"""
    if os.path.exists(dest) and os.path.getsize(dest) > 0:
        print(f"  (キャッシュ利用) {dest}")
        return dest
    import requests
    print(f"  ダウンロード中: {url}")
    try:
        r = requests.get(url, timeout=60,
                         headers={"User-Agent": "Mozilla/5.0"})
    except Exception as e:
        raise FileNotFoundError(f"接続できません: {e}")
    if r.status_code != 200 or len(r.content) < 100:
        raise FileNotFoundError(
            f"取得失敗 (HTTP {r.status_code})。日付がJPXの営業日か、"
            f"データ公開時刻(清算値段=16時頃/建玉=20時頃)を過ぎているか確認してください。\n{url}")
    with open(dest, "wb") as f:
        f.write(r.content)
    return dest


OI_INDEX_URL = ("https://www.jpx.co.jp/markets/derivatives/"
                "trading-volume/index.html")


def find_oi_url(date_str: str) -> str:
    """建玉残高xlsxのURLを返す。JPXはURL途中のフォルダ名を変更することが
    あるため、まず一覧ページから該当日のリンクを探し、無ければ旧URLを使う。
    (キャッシュ済みならネット接続せず旧URLを返す=download側でキャッシュ利用)"""
    if os.path.exists(f"data/{date_str}open_interest.xlsx"):
        return OI_URL.format(date=date_str)
    try:
        import requests
        html = requests.get(OI_INDEX_URL, timeout=30,
                            headers={"User-Agent": "Mozilla/5.0"}).text
        m = re.search(r'href="([^"]*%sopen_interest\.xlsx)"' % date_str, html)
        if m:
            href = m.group(1)
            return href if href.startswith("http") else \
                "https://www.jpx.co.jp" + href
    except Exception as e:
        print(f"  (一覧ページからのURL取得に失敗: {e})")
    return OI_URL.format(date=date_str)


def setup_dark(ax):
    """グラフをライトテーマに整える"""
    ax.set_facecolor("#ffffff")
    for s in ax.spines.values():
        s.set_color("#c4c9d0")
    ax.tick_params(colors=FG, labelsize=9)
    ax.xaxis.label.set_color(FG)
    ax.yaxis.label.set_color(FG)
    ax.title.set_color(FG)
    ax.grid(True, color="#e6e9ed", lw=0.5, alpha=0.6)


def new_fig(nrows, height_per=5.2, width=13):
    fig, axes = plt.subplots(nrows, 1, figsize=(width, height_per * nrows))
    fig.patch.set_facecolor(BG)
    if nrows == 1:
        axes = [axes]
    return fig, list(axes)


def yen_k(x, _pos=None):
    return f"¥{x/1000:.0f}K"


def save(fig, name, date_str):
    day_dir = os.path.join(OUT_DIR, date_str)   # 日付ごとのフォルダにまとめる
    os.makedirs(day_dir, exist_ok=True)
    if STAGE:
        fig.text(0.005, 0.003, STAGE_LABELS.get(STAGE, STAGE), ha="left",
                 va="bottom", color="#7a8088", fontsize=9, fontweight="bold")
    if OI_NOTE and any(k in name for k in
                       ("gex", "oi_mirror", "max_pain", "net_position")):
        fig.text(0.99, 0.005, OI_NOTE, ha="right", va="bottom",
                 color="#d98b00", fontsize=9, fontweight="bold")
    tag = f"{STAGE}_" if STAGE else ""
    path = os.path.join(day_dir, f"{date_str}_{tag}{name}.png")
    fig.savefig(path, dpi=110, facecolor=BG, bbox_inches="tight")
    plt.close(fig)
    print(f"  ✔ 保存: {path}")
    return path


def norm_pdf(x):
    """標準正規分布の確率密度関数(scipyを使わない簡易実装)"""
    return math.exp(-0.5 * x * x) / math.sqrt(2 * math.pi)


def norm_cdf(x):
    """標準正規分布の累積分布関数"""
    return 0.5 * (1.0 + math.erf(x / math.sqrt(2.0)))


def b76_price(F, K, sigma, T, is_call):
    """Black-76モデルのオプション理論価格(割引は省略)"""
    if sigma <= 0 or T <= 0:
        return max(F - K, 0.0) if is_call else max(K - F, 0.0)
    sq = sigma * math.sqrt(T)
    d1 = (math.log(F / K) + 0.5 * sigma * sigma * T) / sq
    d2 = d1 - sq
    if is_call:
        return F * norm_cdf(d1) - K * norm_cdf(d2)
    return K * norm_cdf(-d2) - F * norm_cdf(-d1)


def implied_vol_b76(price, F, K, T, is_call):
    """清算価格からBlack-76のインプライドボラティリティを逆算(二分法)。
    返り値は % 単位。逆算できない場合は NaN。"""
    if not (np.isfinite(price) and price > 0 and F > 0 and K > 0 and T > 0):
        return np.nan
    intrinsic = max(F - K, 0.0) if is_call else max(K - F, 0.0)
    if price <= intrinsic + 1e-6:
        return np.nan
    lo, hi = 0.001, 5.0
    if b76_price(F, K, hi, T, is_call) < price:
        return np.nan
    for _ in range(80):
        mid = (lo + hi) / 2
        if b76_price(F, K, mid, T, is_call) > price:
            hi = mid
        else:
            lo = mid
    return (lo + hi) / 2 * 100


def implied_forward(g, F_guess):
    """プット・コール・パリティ(F = K + C − P)から限月ごとの理論先物価格を推定。
    参考ツールと同様、ATM近辺の複数ストライクの中央値を使いノイズに強くする。"""
    if "settle" not in g.columns:
        return None
    piv = g.pivot_table(index="strike", columns="pc", values="settle",
                        aggfunc="first")
    if "C" not in piv.columns or "P" not in piv.columns:
        return None
    both = piv.dropna()
    both = both[(both["C"] > 0) & (both["P"] > 0)]
    near = both[(both.index >= F_guess * 0.96)
                & (both.index <= F_guess * 1.04)]
    if len(near) < 3:
        near = both
    if len(near) == 0:
        return None
    fwd = near.index.values + near["C"].values - near["P"].values
    return float(np.median(fwd))


def recompute_iv_from_prices(g, F, T):
    """清算価格からIVを再計算して g['iv'] を置き換える。
    JPXのボラティリティ列は指数ベースの計算のためC/Pに系統的な差が出るので、
    参考ツールと同じく価格ベース(Black-76 vs 理論先物)で統一する。
    逆算できない銘柄(価格が本質的価値以下のディープITM等)はNaNのままとし、
    チャートには描画しない(参考ツールと同じ挙動)。元の値はiv_jpx列に保持。"""
    if "settle" not in g.columns or T <= 0:
        return g
    g = g.copy()
    g["iv_jpx"] = g["iv"]
    g["iv"] = [implied_vol_b76(r["settle"], F, r["strike"], T, r["pc"] == "C")
               for _, r in g.iterrows()]
    return g


def b76_delta(F, K, iv_pct, dte, is_call):
    """Black-76のデルタ(コール: N(d1) / プット: N(d1)-1)"""
    T = max(dte, 0.5) / 365.0
    sigma = max(iv_pct, 1e-6) / 100.0
    d1 = (math.log(F / K) + 0.5 * sigma * sigma * T) / (sigma * math.sqrt(T))
    return norm_cdf(d1) if is_call else norm_cdf(d1) - 1.0


def delta25(g, F, dte):
    """25デルタのコール/プットのIVと権利行使価格を求める。
    OTM側の銘柄のデルタを計算し、|デルタ|=0.25 になる位置を線形補間する。
    返り値: (コールIV, コール行使価格, プットIV, プット行使価格)"""
    out = []
    for pc, is_call in (("C", True), ("P", False)):
        s = g[(g["pc"] == pc) & g["iv"].notna() & (g["iv"] > 0)]
        s = s[s["strike"] > F] if is_call else s[s["strike"] < F]
        s = s.sort_values("strike")
        if len(s) < 2:
            out += [np.nan, np.nan]
            continue
        ks = s["strike"].values.astype(float)
        ivs = s["iv"].values.astype(float)
        ad = np.array([abs(b76_delta(F, k, v, dte, is_call))
                       for k, v in zip(ks, ivs)])
        hit = (np.nan, np.nan)
        # ATMに近い側から順に、0.25をまたぐ区間を探す
        idx = range(len(ks) - 1) if is_call else range(len(ks) - 2, -1, -1)
        for i in idx:
            a, b = ad[i], ad[i + 1]
            if (a - 0.25) * (b - 0.25) <= 0 and a != b:
                t = (0.25 - a) / (b - a)
                hit = (ivs[i] + t * (ivs[i + 1] - ivs[i]),
                       ks[i] + t * (ks[i + 1] - ks[i]))
                break
        out += list(hit)
    return tuple(out)


def gex_total_at(S, strikes, ivs, net_oi, dte):
    """先物がSだった場合のGEX合計(1%動いたときの円換算)"""
    return sum(b76_gamma(S, k, v, dte) * n * MULTIPLIER * S * S * 0.01
               for k, v, n in zip(strikes, ivs, net_oi))


def b76_gamma(F, K, iv_pct, dte, r=0.0):
    """Black-76モデルによるオプションのガンマ(コール/プット共通)"""
    T = max(dte, 0.5) / 365.0
    sigma = max(iv_pct, 1e-6) / 100.0
    if F <= 0 or K <= 0:
        return 0.0
    d1 = (math.log(F / K) + 0.5 * sigma * sigma * T) / (sigma * math.sqrt(T))
    return norm_pdf(d1) / (F * sigma * math.sqrt(T))


# ------------------------------------------------------------
# 1) 清算値段CSV(rbYYYYMMDD.csv)の読み込み
#    列: 銘柄コード, 銘柄名称, PUT/CAL, 限月, 権利行使価格,
#        清算価格, 理論価格, 原資産価格, ボラティリティ, 金利, 残日数, 原資産名称
# ------------------------------------------------------------
def load_settlement(path: str) -> pd.DataFrame:
    raw = pd.read_csv(path, encoding="cp932", header=None, dtype=str,
                      on_bad_lines="skip")
    # 先頭行が日本語ヘッダーなら読み飛ばす
    if raw.iloc[0].astype(str).str.contains("銘柄|コード").any():
        raw = raw.iloc[1:].reset_index(drop=True)
    cols = ["code", "series", "pc", "cm", "strike", "settle", "theo",
            "underlying", "iv", "rate", "dte", "und_name"]
    raw = raw.iloc[:, :len(cols)]
    raw.columns = cols[:raw.shape[1]]

    for c in ["strike", "settle", "theo", "underlying", "iv", "rate", "dte"]:
        if c in raw.columns:
            raw[c] = pd.to_numeric(
                raw[c].astype(str).str.replace(",", "").str.strip(),
                errors="coerce")

    raw["series"] = raw["series"].astype(str).str.strip()
    raw["cm"] = raw["cm"].astype(str).str.strip()

    # --- 日経225オプション(ラージ・月限)だけを抽出 ---
    #     銘柄名称の例: CAL_225_211210_7000 / PUT_225_211210_6000
    #     ミニ/Weeklyは限月が8桁(yyyymmdd)なので6桁(yyyymm)に限定
    opt = raw[raw["series"].str.match(r"^(CAL|PUT)_225_\d+")
              & raw["cm"].str.match(r"^\d{6}$")].copy()
    opt["pc"] = np.where(opt["series"].str.startswith("CAL"), "C", "P")

    # --- 日経225先物(ラージに加え、ミニ/マイクロ等の月次限月も取り込む) ---
    fut = raw[raw["series"].str.match(r"^FUT_[A-Z0-9]*225[A-Z0-9]*_\d")
              & raw["cm"].str.match(r"^\d{6}$")].copy()
    if len(fut):
        fut["large"] = fut["series"].str.match(r"^FUT_225_")

    if opt.empty:
        raise ValueError("CSVから日経225オプションを抽出できませんでした。"
                         "ファイルの中身をご確認ください。")
    return opt, fut


def pick_expiries(opt: pd.DataFrame):
    """分析対象の限月を選ぶ: 直近2限月 + 次のクォータリー限月(3,6,9,12月)。
    例) 7/8時点 → 07, 08, 09(09が直近クォータリー)
        7/10(7月SQ後) → 08, 09, 12(09は直近2に含まれるので次の12月限)"""
    cms = (opt[opt["dte"] > 0].groupby("cm")["dte"].min()
           .sort_values().index.tolist())
    sel = cms[:2]
    quarterly = [c for c in cms if is_major_sq(c) and c not in sel]
    if quarterly:
        sel.append(quarterly[0])
    return sorted(set(sel))[:N_EXPIRIES]


def futures_price_for(cm, fut, opt_rows):
    """限月に対応する先物価格を返す。優先順:
    1) 同一限月のラージ先物
    2) 同一限月のミニ/マイクロ先物(8月限などラージが無い月次限月用)
       ※VI先物・配当指数先物等の誤検出を防ぐため価格帯チェックを行う
    3) 期近のラージ先物
    4) オプションの原資産価格"""
    if len(fut):
        lg = fut[fut.get("large", pd.Series(False, index=fut.index))]
        ref = (float(lg.sort_values("dte")["settle"].iloc[0])
               if len(lg) else None)
        # 1) 同一限月のラージ
        if len(lg):
            row = lg[lg["cm"] == cm]
            if len(row):
                return float(row["settle"].iloc[0])
        # 2) 同一限月のミニ等(価格が日経225水準のものだけ採用)
        oth = fut[(~fut.get("large", pd.Series(True, index=fut.index)))
                  & (fut["cm"] == cm)]
        base = ref
        if base is None:
            u = opt_rows["underlying"].dropna()
            base = float(u.iloc[0]) if len(u) else None
        if base is not None and len(oth):
            oth = oth[(oth["settle"] > base * 0.7)
                      & (oth["settle"] < base * 1.3)]
        if len(oth):
            return float(oth["settle"].median())
        # 3) 期近ラージ
        if ref is not None:
            return ref
    return float(opt_rows["underlying"].dropna().iloc[0])


def sq_time_days(cm, date_str, jpx_dte):
    """取引日 date_str の15:45 から 限月cm のSQ日(第2金曜) 9:00 までの日数(小数)"""
    try:
        y, m = int(cm[:4]), int(cm[4:6])
        d0 = dt.date(y, m, 1)
        fr = [d0 + dt.timedelta(i) for i in range(31)
              if (d0 + dt.timedelta(i)).month == m
              and (d0 + dt.timedelta(i)).weekday() == 4]
        sq = dt.datetime.combine(fr[1], dt.time(9, 0))
        # JPXの残日数(暦日)とSQ日の整合を確認(祝日でSQ日がずれる場合はJPX値に合わせる)
        t0 = dt.datetime.strptime(date_str, "%Y%m%d")
        if abs((sq.date() - t0.date()).days - jpx_dte) > 1:
            sq = dt.datetime.combine(t0.date() + dt.timedelta(days=int(jpx_dte)), dt.time(9, 0))
        days = (sq - t0.replace(hour=15, minute=45)).total_seconds() / 86400
        return max(days, 0.05)
    except Exception:
        return max(jpx_dte - 1, 0.5)


def expiry_label(cm):
    return f"{int(cm[4:6]):02d}-Exp"


def is_major_sq(cm: str) -> bool:
    """メジャーSQ限月(3,6,9,12月=先物・オプション同時清算)かどうか"""
    return int(cm[4:6]) in (3, 6, 9, 12)


def select_sq_expiries(data):
    """ターム構造用: 次のマイナーSQ限月と次のメジャーSQ限月の2つを選ぶ。
    例) 7/10(7月SQ通過後)なら 8月限(Minor) と 9月限(Major)。"""
    minors = [d for d in data if not is_major_sq(d["cm"])]
    majors = [d for d in data if is_major_sq(d["cm"])]
    sel = []
    if minors:
        sel.append(minors[0])   # dataは限月順なので先頭=直近
    if majors:
        sel.append(majors[0])
    sel.sort(key=lambda d: d["cm"])
    return sel if sel else data


# ------------------------------------------------------------
# 2) 建玉残高xlsxの読み込み(柔軟パーサ)
#    → シート内から CAL_225_/PUT_225_ 形式の銘柄名称を探し、
#      同じ行の数値列から建玉残高を拾う。
# ------------------------------------------------------------
# 建玉xlsx(別紙1)の銘柄名の例: "NIKKEI 225 P2608-20000"
#   → P/C区分, 限月(yymm), 権利行使価格。ミニは "NK225 MINI ..." なので対象外。
# 行のレイアウト: [銘柄名, 取引高, 当日建玉残高, 前日比, 前日建玉残高]
#   → 建玉残高(OI)は銘柄名の「2つ右」のセル。
SERIES_RE = re.compile(r"^NIKKEI\s*225\s+([CP])(\d{4})-(\d+)\s*$")


def load_oi(path: str, inspect=False) -> pd.DataFrame:
    sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
    if inspect:
        print("\n===== xlsx構造 (--inspect) =====")
        for name, df in sheets.items():
            print(f"\n[シート] {name}  ({df.shape[0]}行 x {df.shape[1]}列)")
            print(df.head(8).to_string())
        print("================================\n")

    records = []
    for name, df in sheets.items():
        arr = df.values
        for i in range(arr.shape[0]):
            for j in range(arr.shape[1]):
                v = arr[i, j]
                if not isinstance(v, str):
                    continue
                m = SERIES_RE.match(v.strip())
                if not m:
                    continue
                pc = m.group(1)                 # "C" or "P"
                cm = "20" + m.group(2)          # 2608 → 202608
                strike = float(m.group(3))
                # 銘柄名の1つ右 = 取引高, 2つ右 = 当日建玉残高
                vol_val, oi_val = np.nan, np.nan
                if j + 1 < arr.shape[1]:
                    vol_val = pd.to_numeric(
                        str(arr[i, j + 1]).replace(",", ""), errors="coerce")
                if j + 2 < arr.shape[1]:
                    oi_val = pd.to_numeric(
                        str(arr[i, j + 2]).replace(",", ""), errors="coerce")
                if pd.isna(oi_val):
                    # 万一レイアウトが違う場合は右側の最初の「2番目の数値」を探す
                    nums = []
                    for k in range(j + 1, arr.shape[1]):
                        x = pd.to_numeric(
                            str(arr[i, k]).replace(",", ""), errors="coerce")
                        if pd.notna(x):
                            nums.append(float(x))
                        if len(nums) >= 2:
                            break
                    oi_val = nums[1] if len(nums) >= 2 else (
                        nums[0] if nums else np.nan)
                if pd.notna(oi_val):
                    records.append((pc, cm, strike, float(oi_val),
                                    float(vol_val) if pd.notna(vol_val) else 0.0))
    if not records:
        return pd.DataFrame(columns=["pc", "cm", "strike", "oi", "vol"])
    oi = pd.DataFrame(records, columns=["pc", "cm", "strike", "oi", "vol"])
    oi = oi.groupby(["pc", "cm", "strike"], as_index=False)[["oi", "vol"]].sum()
    return oi


# ------------------------------------------------------------
# 3) 各チャートの描画
# ------------------------------------------------------------
def atm_info(g, F):
    """限月データgと先物価格Fから ATMストライクとC/PのATM IVを返す。

    ATM IVは「ATMの1銘柄の生値」だと気配ノイズでC/P差が過大に出るため、
    F近傍(±2.5%)のストライク群に2次曲線をフィットしてF地点の値を推定する。
    (点が少ない場合は線形補間→最近傍値の順にフォールバック)
    """
    piv = g.pivot_table(index="strike", columns="pc", values="iv",
                        aggfunc="first")
    if piv.empty:
        ks = np.sort(g["strike"].unique())
        atm_k = ks[int(np.argmin(np.abs(ks - F)))] if len(ks) else F
        return atm_k, np.nan, np.nan
    both = piv.dropna(subset=[c for c in ["C", "P"] if c in piv.columns])
    if both.empty:
        both = piv
    atm_k = both.index[np.argmin(np.abs(both.index.values - F))]

    def side_iv(pc):
        if pc not in piv.columns:
            return np.nan
        s = piv[pc].dropna()
        s = s[(s > 0) & (s <= IV_CAP * 1.5)]
        if s.empty:
            return np.nan
        near = s[(s.index >= F * 0.975) & (s.index <= F * 1.025)].sort_index()
        if len(near) < 2:  # ±2.5%に無ければ±5%まで広げる
            near = s[(s.index >= F * 0.95) & (s.index <= F * 1.05)].sort_index()
        try:
            if len(near) >= 4:
                coef = np.polyfit(near.index.values.astype(float),
                                  near.values.astype(float), 2)
                return float(np.polyval(coef, F))
            if len(near) >= 2:
                return float(np.interp(F, near.index.values.astype(float),
                                       near.values.astype(float)))
            if len(near) == 1:
                return float(near.iloc[0])
        except Exception:
            pass
        # ATM±5%に取引データが無い限月は参考ツールと同様「-」扱い
        return np.nan

    return atm_k, side_iv("C"), side_iv("P")


def chart_term_structure(data, date_str):
    fig, axes = plt.subplots(1, 2, figsize=(15, 6.2))
    fig.patch.set_facecolor(BG)
    fig.suptitle(f"[{date_str[:4]}/{date_str[4:6]}/{date_str[6:]}]  "
                 f"Volatility Term Structure", color=FG,
                 fontsize=16, fontweight="bold")
    ax1, ax2 = axes
    setup_dark(ax1)
    setup_dark(ax2)

    labels, civ, piv_, moves, pcts, dtes = [], [], [], [], [], []
    for d in data:
        sq = "Major SQ" if is_major_sq(d["cm"]) else "Minor SQ"
        labels.append(f"{d['label']}\n({int(d['dte'])}d)\n{sq}")
        civ.append(d["atm_ivc"])
        piv_.append(d["atm_ivp"])
        mid = np.nanmean([d["atm_ivc"], d["atm_ivp"]])
        mv = d["F"] * mid / 100 * math.sqrt(max(d["dte"], 0.5) / 365)
        moves.append(mv)
        pcts.append(mv / d["F"] * 100)
        dtes.append(d["dte"])

    x = range(len(labels))
    ax1.plot(x, civ, "-o", color=RED, lw=2.5, ms=9, label="CALL ATM IV")
    ax1.plot(x, piv_, "-s", color=BLUE, lw=2.5, ms=9, label="PUT ATM IV")
    for i in x:
        ax1.annotate(f"{civ[i]:.1f}%", (i, civ[i]), xytext=(0, 12),
                     textcoords="offset points", ha="center",
                     color=RED, fontweight="bold")
        ax1.annotate(f"{piv_[i]:.1f}%", (i, piv_[i]), xytext=(0, -20),
                     textcoords="offset points", ha="center",
                     color=BLUE, fontweight="bold")
    ax1.set_xticks(list(x), labels)
    ax1.margins(x=0.12, y=0.30)
    ax1.set_title("ATM IV  Term Structure", fontweight="bold")
    ax1.set_ylabel("ATM IV (%)")
    ax1.set_xlabel("DTE (Days to Expiry)")
    ax1.legend(facecolor="#f0f2f6", labelcolor=FG, edgecolor="#c4c9d0")
    if len(civ) >= 2 and np.nanmean([civ[0], piv_[0]]) > np.nanmean([civ[-1], piv_[-1]]):
        ax1.text(0.5, 0.08, "Backwardation (Caution)\nShort IV > Long IV",
                 transform=ax1.transAxes, ha="center", color=RED,
                 fontweight="bold",
                 bbox=dict(fc="none", ec=RED, boxstyle="round,pad=0.4"))

    ax2.bar(x, moves, color=BLUE, width=0.6)
    for i in x:
        ax2.annotate(f"±{moves[i]:,.0f}\n(±{pcts[i]:.1f}%)",
                     (i, moves[i]), xytext=(0, 8),
                     textcoords="offset points", ha="center",
                     color=FG, fontweight="bold")
    ax2.set_xticks(list(x), labels)
    ax2.set_title("Implied Move  (ATM IV based)", fontweight="bold")
    ax2.set_ylabel("Implied Move (JPY)")
    ax2.set_xlabel("Expiry")
    ax2.set_ylim(0, max(moves) * 1.35)
    return save(fig, "1_term_structure", date_str)


def chart_smile(data, date_str):
    fig, axes = new_fig(len(data))
    fig.suptitle(f"[{date_str[:4]}/{date_str[4:6]}/{date_str[6:]}]  "
                 f"Volatility Smile / Skew", color=FG,
                 fontsize=16, fontweight="bold", y=0.995)

    def fmt(v, suffix="%"):
        return f"{v:.1f}{suffix}" if np.isfinite(v) else "-"

    for ax, d in zip(axes, data):
        setup_dark(ax)
        g = d["g"]
        atm_mid = np.nanmean([d["atm_ivc"], d["atm_ivp"]])
        cap = min(atm_mid * 2, IV_CAP) if np.isfinite(atm_mid) else IV_CAP
        for pc, color, lbl in (("C", RED, "CALL IV"), ("P", BLUE, "PUT IV")):
            s = g[(g["pc"] == pc) & g["iv"].notna() & (g["iv"] <= cap)
                  & (g["iv"] > 0)]
            # ITM側の描画はATM±20%まで(OTM側は無制限、capで足切り)
            if pc == "C":
                s = s[s["strike"] >= d["atm_k"] * (1 - ITM_LIMIT)]
            else:
                s = s[s["strike"] <= d["atm_k"] * (1 + ITM_LIMIT)]
            if SMILE_TRADED_ONLY and "vol" in s.columns \
                    and s["vol"].notna().any():
                s = s[s["vol"] > 0]   # 当日取引のあった銘柄のみ描画
            s = s.sort_values("strike")
            ax.plot(s["strike"], s["iv"], "-o", color=color, ms=3.5,
                    lw=1.4, label=lbl)
        ax.axvline(d["atm_k"], color=YELLOW, lw=1.5)
        ax.set_title(f"{d['label']}  Volatility Smile / Skew  "
                     f"(cap {cap:.0f}%)", fontweight="bold")
        # 25デルタのリスクリバーサル(RR)とバタフライ(BF)
        c25, kc25, p25, kp25 = delta25(g, d["F"], d["dte"])
        rr = c25 - p25
        bf = (c25 + p25) / 2 - atm_mid
        if np.isfinite(kc25):
            ax.axvline(kc25, color=RED, lw=1.0, ls="--", alpha=0.7)
        if np.isfinite(kp25):
            ax.axvline(kp25, color=BLUE, lw=1.0, ls="--", alpha=0.7)
        if np.isfinite(rr):
            bias = "Upside skew" if rr >= 0 else "Downside skew"
            bcol = GREEN if rr >= 0 else RED
            ax.text(0.5, 0.93, f"25Δ RR: {rr:+.2f}pt  {bias}",
                    transform=ax.transAxes, ha="center", color=bcol,
                    fontweight="bold",
                    bbox=dict(fc="#ffffff", ec=bcol, boxstyle="round,pad=0.3"))
        if np.isfinite(atm_mid):
            ax.annotate(f"ATM IV\nC:{fmt(d['atm_ivc'])}\nP:{fmt(d['atm_ivp'])}",
                        (d["atm_k"], atm_mid),
                        xytext=(15, -10), textcoords="offset points",
                        color=YELLOW, fontweight="bold",
                        bbox=dict(fc="#ffffff", ec=YELLOW))
        rr_txt = f"{rr:+.2f}pt" if np.isfinite(rr) else "-"
        bf_txt = f"{bf:+.2f}pt" if np.isfinite(bf) else "-"
        info = (f"ATM CALL IV : {fmt(d['atm_ivc'])}\n"
                f"ATM PUT  IV : {fmt(d['atm_ivp'])}\n"
                f"25Δ CALL IV : {fmt(c25)}\n"
                f"25Δ PUT  IV : {fmt(p25)}\n"
                f"25Δ RR      : {rr_txt}\n"
                f"25Δ BF      : {bf_txt}")
        ax.text(0.99, 0.97, info, transform=ax.transAxes, va="top",
                ha="right", color=FG, family="monospace", fontsize=9,
                bbox=dict(fc="#f0f2f6", ec="#c4c9d0"))
        ax.set_xlabel("Strike")
        ax.set_ylabel("Implied Volatility (%)")
        ax.xaxis.set_major_formatter(FuncFormatter(yen_k))
        ax.legend(facecolor="#f0f2f6", labelcolor=FG, edgecolor="#c4c9d0",
                  loc="upper right", bbox_to_anchor=(1.0, 0.72))
    fig.tight_layout(rect=[0, 0, 1, 0.98])
    return save(fig, "2_smile_skew", date_str)


def gex_calc(d):
    """限月データdからGEX(1%動いたときの円換算)を計算する。
    返り値: (行使価格別のDataFrame, 合計, Gamma Flip)"""
    g, F, dte = d["g_oi"], d["F"], d["dte"]
    cols = ["strike", "gex", "iv", "net"]
    if g.empty:
        return pd.DataFrame(columns=cols), np.nan, np.nan
    lo, hi = F * (1 - GEX_BAND), F * (1 + GEX_BAND)
    rows = []
    for k, grp in g.groupby("strike"):
        if k < lo or k > hi:
            continue
        ivs = grp["iv"].dropna()
        iv = float(ivs.mean()) if len(ivs) else np.nan
        if not np.isfinite(iv) or iv <= 0:
            continue
        oc = grp.loc[grp["pc"] == "C", "oi"].sum()
        op = grp.loc[grp["pc"] == "P", "oi"].sum()
        # 「コール建玉=+ / プット建玉=−」とし、先物が1%動いたときの
        # 円換算で表す: ガンマ × 建玉差 × 取引単位 × 先物^2 × 1%
        gex = b76_gamma(F, k, iv, dte) * (oc - op) * MULTIPLIER * F * F * 0.01
        rows.append((k, gex, iv, oc - op))
    gexdf = pd.DataFrame(rows, columns=cols).sort_values("strike")
    if gexdf.empty:
        return gexdf, np.nan, np.nan
    total = float(gexdf["gex"].sum())
    # Gamma Flip: 先物の水準を動かしてGEX合計を計算し直し、
    # 合計の符号が変わる水準のうち現在の先物に最も近いものを採る
    flip = np.nan
    grid = np.linspace(lo, hi, 161)
    ks_, ivs_, net_ = (gexdf["strike"].values, gexdf["iv"].values,
                       gexdf["net"].values)
    tot = np.array([gex_total_at(S, ks_, ivs_, net_, dte) for S in grid])
    cross = [grid[i] - tot[i] * (grid[i + 1] - grid[i]) / (tot[i + 1] - tot[i])
             for i in range(len(grid) - 1) if tot[i] * tot[i + 1] < 0]
    if cross:
        flip = float(min(cross, key=lambda v: abs(v - F)))
    return gexdf, total, flip


def build_summary(data, date_str):
    """その日の主要な数値を辞書にまとめる(summary.json用)"""
    def num(v, nd=2):
        return None if v is None or not np.isfinite(v) else round(float(v), nd)

    months = []
    for d in data:
        g, go = d["g"], d["g_oi"]
        mid = np.nanmean([d["atm_ivc"], d["atm_ivp"]])
        move = d["F"] * mid / 100 * math.sqrt(max(d["dte"], 0.5) / 365)
        c25, kc25, p25, kp25 = delta25(g, d["F"], d["dte"])
        m = dict(month=d["cm"], label=d["label"],
                 sq="major" if is_major_sq(d["cm"]) else "minor",
                 dte=num(d["dte"], 2), futures=num(d["Ffut"], 0),
                 forward=num(d["F"], 0), atm=num(d["atm_k"], 0),
                 atm_iv_call=num(d["atm_ivc"]), atm_iv_put=num(d["atm_ivp"]),
                 implied_move=num(move, 0),
                 implied_move_pct=num(move / d["F"] * 100),
                 d25_call_iv=num(c25), d25_put_iv=num(p25),
                 d25_call_strike=num(kc25, 0), d25_put_strike=num(kp25, 0),
                 d25_rr=num(c25 - p25),
                 d25_bf=num((c25 + p25) / 2 - mid), has_oi=not go.empty)
        if not go.empty:
            gexdf, total, flip = gex_calc(d)
            oc = go[go["pc"] == "C"].groupby("strike")["oi"].sum()
            op = go[go["pc"] == "P"].groupby("strike")["oi"].sum()
            net = oc.sub(op, fill_value=0)
            cw, pw = gross_walls(go)
            mp, _, mp_full = max_pain(go, d["atm_k"])
            m.update(
                gex_total=num(total, 0), gamma_flip=num(flip, 0),
                gex_max_strike=(num(gexdf.loc[gexdf["gex"].idxmax(), "strike"], 0)
                                if len(gexdf) else None),
                gex_min_strike=(num(gexdf.loc[gexdf["gex"].idxmin(), "strike"], 0)
                                if len(gexdf) else None),
                call_wall=num(cw, 0), put_wall=num(pw, 0),
                call_wall_oi=num(oc.max(), 0), put_wall_oi=num(op.max(), 0),
                net_call_strike=num(net.idxmax(), 0), net_call=num(net.max(), 0),
                net_put_strike=num(net.idxmin(), 0), net_put=num(net.min(), 0),
                max_pain=num(mp, 0), max_pain_full=num(mp_full, 0),
                oi_call=num(oc.sum(), 0), oi_put=num(op.sum(), 0),
                pcr_oi=num(op.sum() / oc.sum()) if oc.sum() else None)
        months.append(m)
    return dict(date=date_str, stage=STAGE or "", oi_note=OI_NOTE,
                units=dict(gex="JPY per 1% move", iv="%", oi="contracts"),
                source="JPX settlement prices CSV + JPX open interest xlsx",
                months=months)


def write_summary(data, date_str):
    import json
    day_dir = os.path.join(OUT_DIR, date_str)
    os.makedirs(day_dir, exist_ok=True)
    tag = f"{STAGE}_" if STAGE else ""
    path = os.path.join(day_dir, f"{date_str}_{tag}summary.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(build_summary(data, date_str), f, ensure_ascii=False, indent=2)
    print(f"  ✔ 保存: {path}")
    return path


def chart_gex(data, date_str):
    fig, axes = new_fig(len(data))
    fig.suptitle(f"[{date_str[:4]}/{date_str[4:6]}/{date_str[6:]}]  "
                 f"Gamma Exposure (GEX)", color=FG,
                 fontsize=16, fontweight="bold", y=0.995)
    for ax, d in zip(axes, data):
        setup_dark(ax)
        g, F, dte = d["g_oi"], d["F"], d["dte"]
        if g.empty:
            ax.text(0.5, 0.5, "No OI data", transform=ax.transAxes,
                    ha="center", color=FG)
            continue
        import matplotlib.transforms as mtransforms
        lo, hi = F * (1 - GEX_BAND), F * (1 + GEX_BAND)
        gexdf, total, flip = gex_calc(d)
        if gexdf.empty:
            ax.text(0.5, 0.5, "No OI data", transform=ax.transAxes,
                    ha="center", color=FG)
            continue
        colors = [GREEN if v >= 0 else RED for v in gexdf["gex"]]
        w = np.median(np.diff(gexdf["strike"])) * 0.8 if len(gexdf) > 1 else 100
        ax.bar(gexdf["strike"], gexdf["gex"], color=colors, width=w)
        ax.axhline(0, color="#888", lw=1)
        ax.set_xlim(lo, hi)

        tr = mtransforms.blended_transform_factory(ax.transData, ax.transAxes)
        ax.axvline(d["atm_k"], color=YELLOW, lw=1.5)
        ax.text(d["atm_k"], 0.97, f"ATM\n{d['atm_k']:,.0f}", transform=tr,
                va="top", ha="center", color=YELLOW, fontsize=8,
                fontweight="bold", bbox=dict(fc="#ffffff", ec=YELLOW))
        if np.isfinite(flip):
            ax.axvline(flip, color=PURPLE, lw=1.5, ls="--")
            ax.text(flip, 0.86, f"Gamma Flip\n{flip:,.0f}", transform=tr,
                    va="top", ha="center", color=PURPLE, fontsize=8,
                    fontweight="bold", bbox=dict(fc="#ffffff", ec=PURPLE))
        imax, imin = gexdf["gex"].idxmax(), gexdf["gex"].idxmin()
        gmaxk, gmink = gexdf.loc[imax, "strike"], gexdf.loc[imin, "strike"]
        ax.plot([gmaxk], [gexdf.loc[imax, "gex"]], "o", color=GREEN, ms=7,
                mec="#ffffff")
        ax.plot([gmink], [gexdf.loc[imin, "gex"]], "o", color=RED, ms=7,
                mec="#ffffff")
        zone = "GEX+ → Stabilizing zone" if total >= 0 else "GEX- → Destabilizing zone"
        flip_txt = f"{flip:,.0f}" if np.isfinite(flip) else "-"
        info = (f"Total GEX  : {total/1e9:+,.2f}B JPY/1%\n"
                f"Gamma Flip : {flip_txt}\n"
                f"GEX+Max K  : {gmaxk:,.0f}\n"
                f"GEX-Max K  : {gmink:,.0f}\n"
                f"Futures    : {d['Ffut']:,.0f}\n{zone}")
        ax.text(0.99, 0.97, info, transform=ax.transAxes, va="top",
                ha="right", color=FG, family="monospace", fontsize=9,
                bbox=dict(fc="#f0f2f6", ec="#c4c9d0"))
        ax.set_title(f"{d['label']}  GEX  Futures={d['Ffut']:,.0f}  "
                     f"ATM={d['atm_k']:,.0f}  (strikes F±{GEX_BAND*100:.0f}%)",
                     fontweight="bold")
        ax.set_xlabel("Strike")
        ax.set_ylabel("GEX (JPY per 1% move)")
        ax.xaxis.set_major_formatter(FuncFormatter(yen_k))
        ax.yaxis.set_major_formatter(
            FuncFormatter(lambda v, _: f"{v/1e9:,.2f}B"))
        m = np.abs(gexdf["gex"]).max() * 1.45
        ax.set_ylim(-m, m)
        hndl = [plt.Rectangle((0, 0), 1, 1, fc=GREEN),
                plt.Rectangle((0, 0), 1, 1, fc=RED)]
        ax.legend(hndl, ["GEX+ (Stabilizing)", "GEX- (Destabilizing)"],
                  facecolor="#f0f2f6", labelcolor=FG, edgecolor="#c4c9d0",
                  loc="upper left")
    fig.tight_layout(rect=[0, 0, 1, 0.98])
    return save(fig, "3_gex", date_str)


def max_pain(g_oi, atm_k):
    """買い手総損失(=売り手ペイアウト)が最小になる清算価格を探す。
    返り値: (ATM±30%制限のMaxPain, 損失カーブ, 制限なしのMaxPain)"""
    if g_oi.empty:
        return np.nan, None, np.nan
    ks = np.sort(g_oi["strike"].unique())
    lo, hi = atm_k * (1 - MAXPAIN_BAND), atm_k * (1 + MAXPAIN_BAND)
    cand = ks[(ks >= lo) & (ks <= hi)]
    if len(cand) == 0:
        cand = ks
    oc = g_oi[g_oi["pc"] == "C"].groupby("strike")["oi"].sum()
    op = g_oi[g_oi["pc"] == "P"].groupby("strike")["oi"].sum()
    losses = []
    for k0 in ks:
        call_pay = sum(o * max(k0 - k, 0) for k, o in oc.items())
        put_pay = sum(o * max(k - k0, 0) for k, o in op.items())
        losses.append((k0, call_pay + put_pay))  # 単位: 枚×円(参考ツール準拠)
    ldf = pd.DataFrame(losses, columns=["strike", "loss"])
    band = ldf[ldf["strike"].isin(cand)]
    mp = band.loc[band["loss"].idxmin(), "strike"]
    mp_full = ldf.loc[ldf["loss"].idxmin(), "strike"]  # 制限なしの全域最小
    return mp, ldf, mp_full


def _placeholder(ax, label):
    """OIデータが無い限月用の空パネル(レイアウトを参考ツールに合わせるため)"""
    setup_dark(ax)
    ax.set_xticks([])
    ax.set_yticks([])
    ax.text(0.5, 0.5, f"{label}: No OI data\n(not included in JPX daily OI file)",
            transform=ax.transAxes, ha="center", va="center", color="#7a8088")


def gross_walls(g_oi, xlim=None):
    """コール壁・プット壁 = コール建玉・プット建玉がそれぞれ最大の行使価格"""
    oc = g_oi[g_oi["pc"] == "C"].groupby("strike")["oi"].sum()
    op = g_oi[g_oi["pc"] == "P"].groupby("strike")["oi"].sum()
    if xlim:
        oc = oc[(oc.index >= xlim[0]) & (oc.index <= xlim[1])]
        op = op[(op.index >= xlim[0]) & (op.index <= xlim[1])]
    cw = float(oc.idxmax()) if len(oc) and oc.max() > 0 else np.nan
    pw = float(op.idxmax()) if len(op) and op.max() > 0 else np.nan
    return cw, pw


def _mirror(ax, g_oi, F, atm_k, mp, title, xlim=None, walls=True):
    import matplotlib.transforms as mtransforms
    setup_dark(ax)
    oc = g_oi[g_oi["pc"] == "C"].groupby("strike")["oi"].sum()
    op = g_oi[g_oi["pc"] == "P"].groupby("strike")["oi"].sum()
    ks = np.sort(g_oi["strike"].unique())
    w = np.median(np.diff(ks)) * 0.7 if len(ks) > 1 else 100
    ax.bar(oc.index, oc.values, color=RED, width=w, label="CALL OI")
    ax.bar(op.index, -op.values, color=BLUE, width=w, label="PUT OI")
    _vc, _vp = oc, op
    if xlim is not None:
        _vc = oc[(oc.index >= xlim[0]) & (oc.index <= xlim[1])]
        _vp = op[(op.index >= xlim[0]) & (op.index <= xlim[1])]
    _m = max(_vc.max() if len(_vc) else 0, _vp.max() if len(_vp) else 0)
    if _m > 0:
        ax.set_ylim(-_m * 1.12, _m * 1.12)   # 上下(CALL/PUT)の目盛りを同じにする
    ax.axvline(atm_k, color=YELLOW, lw=1.4)
    ax.axvline(F, color=GREEN, lw=1.2, ls=":")
    if np.isfinite(mp):
        ax.axvline(mp, color=RED, lw=1.2, ls="--")
    ax.axhline(0, color="#888", lw=1)
    if xlim:
        ax.set_xlim(*xlim)

    # --- コール壁/プット壁(コール建玉・プット建玉それぞれの最大)の線とラベル ---
    tr = mtransforms.blended_transform_factory(ax.transData, ax.transAxes)
    cw, pw = gross_walls(g_oi, xlim)
    if walls and np.isfinite(cw) and np.isfinite(pw):
        cl, pl = (("CW(Zoom)", "PW(Zoom)") if xlim
                  else ("Call Wall", "Put Wall"))
        ax.axvline(cw, color=RED, lw=1.0, ls="-.")
        ax.axvline(pw, color=BLUE, lw=1.0, ls="-.")
        ax.text(cw, 0.05, f"{cl}\n{cw:,.0f}", transform=tr,
                va="bottom", ha="center", color=RED, fontsize=8,
                fontweight="bold", bbox=dict(fc="#ffffff", ec=RED))
        # 同じ行使価格のときは重ならないよう上下にずらす
        ax.text(pw, 0.17 if cw == pw else 0.05, f"{pl}\n{pw:,.0f}",
                transform=tr, va="bottom", ha="center", color=BLUE,
                fontsize=8, fontweight="bold",
                bbox=dict(fc="#ffffff", ec=BLUE))

    # --- 上部のATM/Futures/MaxPainラベル(参考ツールと同じ縦積み) ---
    ax.text(atm_k, 0.99, f"ATM\n{atm_k:,.0f}", transform=tr, va="top",
            ha="center", color=YELLOW, fontsize=8, fontweight="bold",
            bbox=dict(fc="#ffffff", ec=YELLOW))
    ax.text(F, 0.86, f"Futures\n{F:,.0f}", transform=tr, va="top",
            ha="center", color=GREEN, fontsize=8, fontweight="bold",
            bbox=dict(fc="#ffffff", ec=GREEN))
    if np.isfinite(mp):
        ax.text(mp, 0.73, f"MaxPain\n{mp:,.0f}", transform=tr, va="top",
                ha="center", color=RED, fontsize=8, fontweight="bold",
                bbox=dict(fc="#ffffff", ec=RED))

    ax.set_title(title, fontweight="bold")
    ax.set_ylabel("OI (contracts)")
    ax.xaxis.set_major_formatter(FuncFormatter(yen_k))
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{abs(v):,.0f}"))
    ax.legend(facecolor="#f0f2f6", labelcolor=FG, edgecolor="#c4c9d0",
              loc="upper left")
    ax.text(0.02, 0.02, "▼ PUT", transform=ax.transAxes, color=BLUE,
            fontweight="bold")


def _net(ax, g_oi, F, atm_k, mp, title, xlim=None):
    setup_dark(ax)
    oc = g_oi[g_oi["pc"] == "C"].groupby("strike")["oi"].sum()
    op = g_oi[g_oi["pc"] == "P"].groupby("strike")["oi"].sum()
    net = oc.sub(op, fill_value=0).sort_index()
    if xlim:
        net_v = net[(net.index >= xlim[0]) & (net.index <= xlim[1])]
    else:
        net_v = net
    ks = net.index.values
    w = np.median(np.diff(ks)) * 0.7 if len(ks) > 1 else 100
    ax.bar(net.index, net.values,
           color=[RED if v >= 0 else BLUE for v in net.values], width=w)
    ax.axvline(atm_k, color=YELLOW, lw=1.4)
    if np.isfinite(mp):
        ax.axvline(mp, color=RED, lw=1.2, ls="--")
    ax.axhline(0, color="#888", lw=1)
    if len(net_v):
        _m = float(net_v.abs().max())
        if _m > 0:
            ax.set_ylim(-_m * 1.35, _m * 1.35)   # 上下の目盛りを同じにする(注記の余白込み)
        cw = net_v.idxmax()  # Call Wall(ネットコール最大)
        pw = net_v.idxmin()  # Put Wall(ネットプット最大)
        ax.annotate(f"CALL+\n{cw:,.0f}\n({net_v.max():+,.0f})",
                    (cw, net_v.max()), xytext=(0, 10),
                    textcoords="offset points", ha="center", color=RED,
                    fontweight="bold", bbox=dict(fc="#ffffff", ec=RED))
        ax.annotate(f"PUT+\n{pw:,.0f}\n({net_v.min():+,.0f})",
                    (pw, net_v.min()), xytext=(0, -35),
                    textcoords="offset points", ha="center", color=BLUE,
                    fontweight="bold", bbox=dict(fc="#ffffff", ec=BLUE))
        mp_txt = f"{mp:,.0f}" if np.isfinite(mp) else "-"
        # 壁は建玉そのものの最大(CALL+/PUT+の注記はコール−プットの差の最大)
        gcw, gpw = gross_walls(g_oi)
        if xlim:
            zcw, zpw = gross_walls(g_oi, xlim)
            info = (f"CW(Zoom)  : {zcw:,.0f}\n"
                    f"PW(Zoom)  : {zpw:,.0f}\n"
                    f"Call Wall : {gcw:,.0f}\n"
                    f"Put Wall  : {gpw:,.0f}\n"
                    f"Max Pain  : {mp_txt}")
        else:
            info = (f"Call Wall : {gcw:,.0f}\n"
                    f"Put Wall  : {gpw:,.0f}\n"
                    f"Max Pain  : {mp_txt}")
        ax.text(0.99, 0.97, info, transform=ax.transAxes, va="top",
                ha="right", color=FG, family="monospace", fontsize=9,
                bbox=dict(fc="#f0f2f6", ec="#c4c9d0"))
    if xlim:
        ax.set_xlim(*xlim)
    ax.set_title(title, fontweight="bold")
    ax.set_ylabel("CALL − PUT (contracts)")
    ax.set_xlabel("Strike")
    ax.xaxis.set_major_formatter(FuncFormatter(yen_k))


def chart_oi_mirror(data, date_str, zoom=False):
    if all(d["g_oi"].empty for d in data):
        print("  (OIデータが無いためOIミラーはスキップ)")
        return None
    fig, axes = new_fig(len(data) * 2, height_per=4.2)
    z = " (ATM±10% Zoom)" if zoom else ""
    fig.suptitle(f"[{date_str[:4]}/{date_str[4:6]}/{date_str[6:]}]  "
                 f"OI Mirror Chart{z}", color=FG,
                 fontsize=16, fontweight="bold", y=0.998)
    i = 0
    for d in data:
        zt0 = " [ATM±10% Zoom]" if zoom else ""
        if d["g_oi"].empty:
            _placeholder(axes[i], f"{d['label']}{zt0}  Mirror OI")
            _placeholder(axes[i + 1], f"{d['label']}{zt0}  Net OI")
            i += 2
            continue
        mp, _, mp_full = max_pain(d["g_oi"], d["atm_k"])
        xlim = ((d["atm_k"] * (1 - ZOOM_BAND), d["atm_k"] * (1 + ZOOM_BAND))
                if zoom else None)
        zt = " [ATM±10% Zoom]" if zoom else ""
        full_txt = (f"  (full:{mp_full:,.0f})"
                    if np.isfinite(mp_full) and mp_full != mp else "")
        t1 = (f"{d['label']}{zt}  Mirror OI  Futures={d['Ffut']:,.0f}  "
              f"ATM={d['atm_k']:,.0f}  MaxPain={mp:,.0f}{full_txt}")
        _mirror(axes[i], d["g_oi"], d["Ffut"], d["atm_k"], mp, t1, xlim)
        _net(axes[i + 1], d["g_oi"], d["F"], d["atm_k"], mp,
             f"{d['label']}{zt}  CALL − PUT  Net OI", xlim)
        i += 2
    fig.tight_layout(rect=[0, 0, 1, 0.99])
    return save(fig, "5_oi_mirror_zoom" if zoom else "4_oi_mirror", date_str)


def chart_max_pain(data, date_str):
    if all(d["g_oi"].empty for d in data):
        print("  (OIデータが無いためMAX Painはスキップ)")
        return None
    fig, axes = new_fig(len(data) * 2, height_per=4.2)
    fig.suptitle(f"[{date_str[:4]}/{date_str[4:6]}/{date_str[6:]}]  "
                 f"MAX Pain Analysis", color=FG,
                 fontsize=16, fontweight="bold", y=0.998)
    i = 0
    for d in data:
        if d["g_oi"].empty:
            _placeholder(axes[i], f"{d['label']}  MAX Pain")
            _placeholder(axes[i + 1], f"{d['label']}  Buyer Total Loss")
            i += 2
            continue
        mp, ldf, mp_full = max_pain(d["g_oi"], d["atm_k"])
        full_txt = (f"  / full:{mp_full:,.0f}"
                    if np.isfinite(mp_full) and mp_full != mp else "")
        t1 = f"{d['label']}  MAX Pain = {mp:,.0f}  [OI-based]{full_txt}"
        _mirror(axes[i], d["g_oi"], d["Ffut"], d["atm_k"], mp, t1,
                walls=False)
        ax = axes[i + 1]
        setup_dark(ax)
        import matplotlib.transforms as mtransforms
        from matplotlib.lines import Line2D
        ax.plot(ldf["strike"], ldf["loss"], color=YELLOW, lw=2)
        ax.fill_between(ldf["strike"], ldf["loss"], color=YELLOW, alpha=0.12)
        ax.axvline(d["atm_k"], color=YELLOW, lw=1, ls=":")
        tr = mtransforms.blended_transform_factory(ax.transData, ax.transAxes)
        ax.text(d["atm_k"], 0.97, f"ATM:{d['atm_k']:,.0f}", transform=tr,
                va="top", ha="center", color=YELLOW, fontsize=8,
                bbox=dict(fc="#ffffff", ec=YELLOW))
        # 全域最小(制限なし)のグレーマーカー
        if np.isfinite(mp_full):
            mpf_loss = float(
                ldf.loc[ldf["strike"] == mp_full, "loss"].iloc[0])
            ax.plot([mp_full], [mpf_loss], "o", color="#aaaaaa", ms=8)
            if mp_full != mp:
                ax.annotate(f"full min\n{mp_full:,.0f}",
                            (mp_full, mpf_loss), xytext=(-10, -35),
                            textcoords="offset points", ha="center",
                            color="#aaaaaa", fontsize=8,
                            bbox=dict(fc="#ffffff", ec="#666666"))
        # ATM±30%制限のMAX Pain(赤マーカー)
        mp_loss = float(ldf.loc[ldf["strike"] == mp, "loss"].iloc[0])
        ax.plot([mp], [mp_loss], "o", color=RED, ms=9)
        ax.annotate(f"MAX Pain\n{mp:,.0f}\n[ATM±30%]", (mp, mp_loss),
                    xytext=(15, 40), textcoords="offset points",
                    color=RED, fontweight="bold",
                    bbox=dict(fc="#ffffff", ec=RED))
        handles = [Line2D([0], [0], marker="o", ls="", color="#aaaaaa",
                          label="Min Loss(Full)"),
                   Line2D([0], [0], marker="o", ls="", color=RED,
                          label="MAX Pain(ATM±30%)")]
        ax.legend(handles=handles, facecolor="#f0f2f6", labelcolor=FG,
                  edgecolor="#c4c9d0", loc="upper right", fontsize=8)
        ax.set_title(f"{d['label']}  Buyer Total Loss  (Min = MAX Pain)",
                     fontweight="bold")
        ax.set_ylabel("Total Loss")
        ax.set_xlabel("Strike")
        ax.xaxis.set_major_formatter(FuncFormatter(yen_k))
        ax.yaxis.set_major_formatter(
            FuncFormatter(lambda v, _: f"{v/1e6:,.0f}M"))
        i += 2
    fig.tight_layout(rect=[0, 0, 1, 0.99])
    return save(fig, "6_max_pain", date_str)


def chart_heatmap(data, date_str):
    if all(d["g_oi"].empty for d in data):
        print("  (OIデータが無いためヒートマップはスキップ)")
        return None
    live = data
    n = len(live)
    fig, axes = plt.subplots(n, 2, figsize=(17, 5.0 * n),
                             gridspec_kw={"width_ratios": [1.15, 1]})
    fig.patch.set_facecolor(BG)
    if n == 1:
        axes = [axes]
    fig.suptitle(f"[{date_str[:4]}/{date_str[4:6]}/{date_str[6:]}]  "
                 f"Net Position Heatmap  (bin:{HEAT_BIN} / "
                 f"ATM±{HEAT_BAND*100:.0f}%)",
                 color=FG, fontsize=16, fontweight="bold", y=0.995)
    for row, d in zip(axes, live):
        axL, axR = row
        if d["g_oi"].empty:
            _placeholder(axL, f"{d['label']}  Mirror OI (bin:{HEAT_BIN})")
            axR.set_facecolor(BG)
            axR.axis("off")
            continue
        g = d["g_oi"].copy()
        lo = d["atm_k"] * (1 - HEAT_BAND)
        hi = d["atm_k"] * (1 + HEAT_BAND)
        g = g[(g["strike"] >= lo) & (g["strike"] <= hi)]
        g["bin"] = (g["strike"] // HEAT_BIN) * HEAT_BIN + HEAT_BIN / 2
        oc = g[g["pc"] == "C"].groupby("bin")["oi"].sum()
        op = g[g["pc"] == "P"].groupby("bin")["oi"].sum()
        mp, _, _mpf = max_pain(d["g_oi"], d["atm_k"])
        setup_dark(axL)
        axL.bar(oc.index, oc.values, color=RED, width=HEAT_BIN * 0.42,
                label="CALL")
        axL.bar(op.index + HEAT_BIN * 0.42, -op.values, color=BLUE,
                width=HEAT_BIN * 0.42, label="PUT")
        _m = max(oc.max() if len(oc) else 0, op.max() if len(op) else 0)
        if _m > 0:
            axL.set_ylim(-_m * 1.12, _m * 1.12)   # 上下(CALL/PUT)の目盛りを同じにする
        axL.axhline(0, color="#888", lw=1)
        axL.axvline(d["atm_k"], color=YELLOW, lw=1.4)
        axL.axvline(d["Ffut"], color=GREEN, lw=1.2, ls=":")
        if np.isfinite(mp):
            axL.axvline(mp, color=RED, lw=1.2, ls="--")
        axL.set_title(f"{d['label']}  Mirror OI (bin:{HEAT_BIN})  "
                      f"MP={mp:,.0f}", fontweight="bold")
        axL.set_ylabel("OI (contracts)")
        axL.set_xlabel("Strike")
        axL.xaxis.set_major_formatter(FuncFormatter(yen_k))
        axL.yaxis.set_major_formatter(
            FuncFormatter(lambda v, _: f"{abs(v):,.0f}"))
        axL.legend(facecolor="#f0f2f6", labelcolor=FG, edgecolor="#c4c9d0")
        axL.text(0.02, 0.05, "▼ PUT", transform=axL.transAxes, color=BLUE,
                 fontweight="bold")

        # 右側: ネット上位5ストライク表
        net = oc.sub(op, fill_value=0)
        top_call = net.sort_values(ascending=False).head(5)
        top_put = net.sort_values().head(5)
        axR.set_facecolor(BG)
        axR.axis("off")
        axR.set_title(f"{d['label']}  Top5 CALL/PUT Dominant Strikes",
                      color=FG, fontweight="bold")
        cell = [[f"{int(k - HEAT_BIN/2 + HEAT_BIN/2):,}", f"{v:+,.0f}",
                 f"{int(pk - HEAT_BIN/2 + HEAT_BIN/2):,}", f"{pv:+,.0f}"]
                for (k, v), (pk, pv) in zip(top_call.items(), top_put.items())]
        tbl = axR.table(cellText=cell,
                        colLabels=["CALL+ Strike", "Net", "PUT+ Strike", "Net"],
                        loc="center", cellLoc="center")
        tbl.scale(1, 1.9)
        tbl.auto_set_font_size(False)
        tbl.set_fontsize(10)
        for (r, c), cellobj in tbl.get_celld().items():
            cellobj.set_facecolor("#f0f2f6" if r == 0 else "#ffffff")
            cellobj.set_edgecolor("#c4c9d0")
            col = FG if r == 0 else (RED if c <= 1 else BLUE)
            cellobj.get_text().set_color(col)
            if r == 0:
                cellobj.get_text().set_fontweight("bold")
    fig.tight_layout(rect=[0, 0, 1, 0.98])
    return save(fig, "7_net_position", date_str)


# ------------------------------------------------------------
# 4) デモデータ生成(--demo): ネット接続なしで動作確認するため
# ------------------------------------------------------------
def make_demo():
    rng = np.random.default_rng(7)
    F = 67250.0
    rows_opt, rows_oi = [], []
    for cm, dte in (("202607", 2), ("202608", 37), ("202609", 65)):
        base_iv = {2: 42.8, 37: 34.5, 65: 33.5}[dte]
        strikes = np.arange(F * 0.55, F * 1.5, 250)
        strikes = (strikes // 125) * 125
        for k in strikes:
            m = math.log(k / F)
            skew = -12 * m + 25 * m * m
            for pc in ("C", "P"):
                iv = base_iv + skew + rng.normal(0, 0.8)
                oi = max(0, rng.normal(1500, 1200)) * math.exp(-abs(m) * 2)
                if pc == "C" and k < F * 0.9:
                    oi *= 0.2
                if pc == "P" and k > F * 1.1:
                    oi *= 0.2
                rows_opt.append(("CAL" if pc == "C" else "PUT", cm, float(k),
                                 max(iv, 5), F, dte))
                vol = round(oi * 0.4) if rng.random() > 0.25 else 0
                rows_oi.append((pc, cm, float(k), round(oi), vol))
    opt = pd.DataFrame(rows_opt, columns=["pfx", "cm", "strike", "iv",
                                          "underlying", "dte"])
    opt["pc"] = np.where(opt["pfx"] == "CAL", "C", "P")
    opt["series"] = opt["pfx"] + "_225_x_" + opt["strike"].astype(int).astype(str)
    fut = pd.DataFrame([{"cm": "202609", "settle": F, "dte": 64, "large": True}])
    oi = pd.DataFrame(rows_oi, columns=["pc", "cm", "strike", "oi", "vol"])
    return opt, fut, oi


# ------------------------------------------------------------
# メイン処理
# ------------------------------------------------------------
def main():
    args = [a for a in sys.argv[1:]]
    demo = "--demo" in args
    inspect = "--inspect" in args
    global STAGE
    for s in ("--r1", "--r2", "--r3"):
        if s in args:
            STAGE = s[2:].upper()
    args = [a for a in args if not a.startswith("--")]
    date_str = args[0] if args else dt.date.today().strftime("%Y%m%d")

    if STAGE == "R3" and not demo:
        print("R3(確報)はJ-Quants API版で提供予定です。"
              "契約完了後に実装しますので、現在はR1/R2をご利用ください。")
        return

    print(f"=== JPXオプションダッシュボード  対象日: {date_str} "
          f"{'(デモモード)' if demo else ''} ===")

    if demo:
        opt, fut, oi = make_demo()
    else:
        os.makedirs("data", exist_ok=True)
        p1 = download(SETTLE_URL.format(date=date_str),
                      f"data/rb{date_str}.csv")
        opt, fut = load_settlement(p1)
        try:
            global OI_NOTE
            oi_date, p2 = date_str, None
            if STAGE == "R1":
                oi_date = (dt.datetime.strptime(date_str, "%Y%m%d")
                           - dt.timedelta(days=1)).strftime("%Y%m%d")
                print(f"  [R1] OIは前営業日({oi_date})分を使用します"
                      f"(当日分は20時公表のため)")
            for back in range(6):  # 当日→最大5日前まで遡って探す
                try:
                    p2 = download(find_oi_url(oi_date),
                                  f"data/{oi_date}open_interest.xlsx")
                    break
                except FileNotFoundError:
                    prev = (dt.datetime.strptime(oi_date, "%Y%m%d")
                            - dt.timedelta(days=1)).strftime("%Y%m%d")
                    print(f"  {oi_date}の建玉xlsxは未公表(20時頃公表)。"
                          f"前日({prev})を試します...")
                    oi_date = prev
            if p2 is None:
                raise FileNotFoundError("建玉xlsxが見つかりませんでした")
            if oi_date != date_str:
                OI_NOTE = (f"OI: {oi_date[:4]}/{oi_date[4:6]}/{oi_date[6:]} "
                           f"(prev. business day)")
                print(f"  ※OI系チャートは前営業日({oi_date})の建玉で暫定計算します")
            oi = load_oi(p2, inspect=inspect)
            if oi.empty:
                print("  ⚠ 建玉xlsxから日経225オプションのOIを検出できません"
                      "でした。`--inspect` で構造を確認してください。\n"
                      "    IV系チャートのみ生成します。")
        except FileNotFoundError as e:
            print(f"  ⚠ 建玉データ取得失敗: {e}\n    IV系チャートのみ生成します。")
            oi = pd.DataFrame(columns=["pc", "cm", "strike", "oi"])

    cms = pick_expiries(opt)
    print(f"  対象限月: {cms}")
    if len(oi):
        cov = oi.groupby("cm").agg(n=("strike", "count"),
                                   oi=("oi", "sum")).to_dict("index")
        print("  OI収載状況(建玉xlsx):",
              {k: f"{v['n']}銘柄/計{v['oi']:,.0f}枚" for k, v in cov.items()})

    data = []
    for cm in cms:
        g = opt[opt["cm"] == cm].copy()
        F_fut = futures_price_for(cm, fut, g)      # 実際の先物清算値(表示用)
        # JPXの残日数はSQ日までの暦日数。参考ツールに合わせて1日引いた値を使う
        # 満期までの時間: 当日の日中取引終了(15:45)からSQ日の朝9:00までの実時間(日単位・小数)。
        # 参考サイトと同じ数え方。SQ日を求められない場合は従来の「残日数-1」
        dte_adj = sq_time_days(cm, date_str, float(g["dte"].min()))
        T = dte_adj / 365.0
        # パリティから限月ごとの理論先物価格を推定(計算用)。失敗時は先物清算値
        F_imp = implied_forward(g, F_fut)
        F_use = F_imp if F_imp else F_fut
        # 清算価格からIVを再計算(JPXのIV列のC/P系統差を解消)
        g = recompute_iv_from_prices(g, F_use, T)
        # 取引高を結合しておく(SMILE_TRADED_ONLY=True時のフィルタ用)
        o = oi[oi["cm"] == cm]
        if len(o) and "vol" in o.columns:
            g = g.merge(o[["pc", "strike", "vol"]],
                        on=["pc", "strike"], how="left")
            g["vol"] = g["vol"].fillna(0)
        else:
            g["vol"] = np.nan
        atm_k, ivc, ivp = atm_info(g, F_use)
        g_oi = o.merge(
            g[["pc", "strike", "iv"]], on=["pc", "strike"], how="left")
        _f = lambda v: f"{v:.2f}%" if np.isfinite(v) else "-"
        print(f"  {expiry_label(cm)}: Futures={F_fut:,.0f} 理論Fwd={F_use:,.0f} "
              f"ATM={atm_k:,.0f} C={_f(ivc)} P={_f(ivp)} ({dte_adj:.2f}d)")
        data.append(dict(cm=cm, label=expiry_label(cm), g=g, g_oi=g_oi,
                         F=F_use, Ffut=F_fut, dte=dte_adj,
                         atm_k=float(atm_k), atm_ivc=ivc, atm_ivp=ivp))

    print("チャート生成中...")
    # ターム構造のみ「次のマイナーSQ限月+次のメジャーSQ限月」の2本に絞る
    term_data = data   # 対象の全限月を表示
    print(f"  ターム構造の対象: {[d['cm'] for d in term_data]} "
          f"(all expiries)")
    chart_term_structure(term_data, date_str)
    chart_smile(data, date_str)
    chart_gex(data, date_str)
    chart_oi_mirror(data, date_str, zoom=False)
    chart_oi_mirror(data, date_str, zoom=True)
    chart_max_pain(data, date_str)
    chart_heatmap(data, date_str)
    write_summary(data, date_str)
    print(f"完了! 画像は ./{OUT_DIR}/{date_str}/ フォルダに保存されました。")


if __name__ == "__main__":
    main()
