# JPXの清算値段・建玉データを取得して jpx_dashboard.py を実行し、結果を data/ に保存する。
# GitHub Actions から呼ばれる。手元でも実行可:
#   python scripts/run.py                  … 今日(JST)、第1報/第2報は自動判定
#   python scripts/run.py --date 20261203 --stage r2 --force
import argparse, datetime as dt, glob, json, os, re, shutil, subprocess, sys, tempfile

import requests

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOOL = os.path.join(ROOT, "tools", "jpx_dashboard.py")
DATA = os.path.join(ROOT, "data")
JST = dt.timezone(dt.timedelta(hours=9))
UA = {"User-Agent": "Mozilla/5.0"}
SETTLE_INDEX = "https://www.jpx.co.jp/markets/derivatives/settlement-price/index.html"
OI_INDEX = "https://www.jpx.co.jp/markets/derivatives/trading-volume/index.html"


def now_iso():
    return dt.datetime.now(JST).isoformat(timespec="seconds")


def get(url):
    r = requests.get(url, headers=UA, timeout=60)
    r.raise_for_status()
    return r.text


def write_json(path, obj):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def set_status(result, msg, date=None, stage=None):
    write_json(os.path.join(DATA, "status.json"),
               {"at": now_iso(), "result": result, "msg": msg, "date": date, "stage": stage})
    print(f"[status] {result}: {msg}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", default="")
    ap.add_argument("--stage", default="auto", choices=["auto", "r1", "r2"])
    ap.add_argument("--force", action="store_true")
    a = ap.parse_args()

    today = dt.datetime.now(JST).date()
    D = a.date.strip() or today.strftime("%Y%m%d")
    if not a.date and today.weekday() >= 5:
        print("土日のため終了"); return 0
    os.makedirs(DATA, exist_ok=True)

    # 1) 清算値段CSVが公表済みか
    try:
        sp = get(SETTLE_INDEX)
    except Exception as e:
        set_status("error", f"清算値段ページに接続できない: {e}", D); return 0
    if not re.search(r"rb%s\.csv" % D, sp):
        set_status("nodata", f"rb{D}.csv 未公表", D); return 0

    # 2) 第1報/第2報の判定（建玉一覧の最新ファイルが D なら第2報）
    stage = a.stage
    if stage == "auto":
        try:
            ti = get(OI_INDEX)
            dates = sorted(set(re.findall(r"(\d{8})open_interest\.xlsx", ti)))
            stage = "r2" if dates and dates[-1] == D else "r1"
        except Exception as e:
            print(f"建玉一覧の取得に失敗（第1報で計算）: {e}")
            stage = "r1"
    tag = stage.upper()

    outdir = os.path.join(DATA, D)
    summary = os.path.join(outdir, f"{D}_{tag}_summary.json")
    if os.path.exists(summary) and not a.force:
        print(f"{D} {tag} は作成済みのため終了"); return 0
    # 第2報ができていれば第1報は作り直さない
    if tag == "R1" and os.path.exists(os.path.join(outdir, f"{D}_R2_summary.json")) and not a.force:
        print(f"{D} は第2報まで作成済みのため終了"); return 0

    # 3) 計算（作業フォルダで実行し、生データはリポジトリに入れない）
    work = tempfile.mkdtemp()
    p = subprocess.run([sys.executable, TOOL, D, f"--{stage}"], cwd=work,
                       capture_output=True, text=True)
    print(p.stdout[-4000:]); print(p.stderr[-4000:], file=sys.stderr)
    produced = sorted(glob.glob(os.path.join(work, "output", D, f"{D}_{tag}_*")))
    pngs = [f for f in produced if f.endswith(".png")]
    js = [f for f in produced if f.endswith("summary.json")]
    if p.returncode != 0 or len(pngs) != 7 or not js:
        err = (p.stderr.strip().splitlines() or ["不明なエラー"])[-1]
        set_status("error", f"{D} {tag} 計算失敗（図{len(pngs)}枚）: {err[:300]}", D, tag); return 1

    os.makedirs(outdir, exist_ok=True)
    for f in produced:
        shutil.copy2(f, outdir)
    files = [os.path.basename(f) for f in pngs]
    latest = {"date": D, "stage": tag, "updatedAt": now_iso(),
              "summary": os.path.basename(js[0]), "images": files}
    write_json(os.path.join(outdir, f"{D}_{tag}_index.json"), latest)
    write_json(os.path.join(DATA, "latest.json"), latest)
    set_status("ok", f"{D} {'第2報' if tag == 'R2' else '第1報'} を作成", D, tag)
    return 0


if __name__ == "__main__":
    sys.exit(main())
