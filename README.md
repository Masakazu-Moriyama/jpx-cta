# jpx-cta

日経225オプションの清算値段・建玉データ（JPX公表）から、CTA Analysis 用の図7枚と summary.json を毎営業日自動で作るリポジトリです。
GitHub Actions がJPXから直接データを取得するので、PCやChromeが起動していなくても動きます。

## 動き方

| 時刻（JST・平日） | 内容 |
|---|---|
| 16:10 / 16:40 / 17:10 / 17:40 | 清算値段CSVが出ていれば第1報（R1）を作成。作成済みならスキップ |
| 20:20 / 21:00 | 当日の建玉残高表が出ていれば第2報（R2）を作成 |

※ GitHub の定時実行は混雑時に10〜30分遅れることがあります。

結果は `data/` に保存されます。

- `data/latest.json` … 最新の対象日・報（R1/R2）・ファイル名
- `data/status.json` … 直近の実行結果（ok / nodata / error）
- `data/YYYYMMDD/` … 図7枚、summary.json、index.json

JPXの元データ（CSV・xlsx）はリポジトリに保存しません。

## 手動実行

Actions タブ → 「JPX CTA data」→「Run workflow」。対象日・報・作り直しの有無を指定できます。

## 設定

1. 公開リポジトリとして作成し、このフォルダの中身をすべてアップロードする（`.github/workflows/jpx.yml` を含む）。
2. Settings → Actions → General → Workflow permissions を「Read and write permissions」にする。
3. Actions タブで「JPX CTA data」を一度手動実行し、`data/status.json` ができることを確認する。

※ 公開リポジトリで60日間コミットがないと定時実行が止まりますが、このワークフローは毎営業日コミットするため通常は止まりません。

## ファイル

- `tools/jpx_dashboard.py` … 計算・作図本体（cta_tools と同じもの）
- `scripts/run.py` … 公表確認、第1報/第2報の判定、実行、保存
- `.github/workflows/jpx.yml` … 定時実行の設定
