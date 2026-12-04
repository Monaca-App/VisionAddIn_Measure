# 拡張サンプルガイド：VisionAnalysis.Measure

## 概要
ワーク幅・高さ・面積の実寸計測サンプル です。同梱の `TestImages/` を使用することで、実機カメラ不要で動作検証できます。

## 同梱ファイル
* `Vision_Measure.csv`: `VisionAnalysis.Measure` 向けシーケンス定義
* `Vision_Measure.vemu.xml`: `VisionEmulator` 読込用 2 ステップ回帰パック（ポート `18103`）
* `TestImages/`: 良品（`01_ok.png`）・不良（`02_ng.png`）合成テスト画像

## 実行手順
1. `Vision.exe` の「フォルダを開く」から `TestImages` フォルダを選択して撮像・判定を確認します。
2. `VisionEmulator.exe` を使用する場合は `Vision_Measure.vemu.xml` を読み込んで配信を開始します。