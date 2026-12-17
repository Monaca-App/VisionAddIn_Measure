<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# VisionAddIn_Measure - 寸法・面積・角度計測アドオン

👉 [← VisionAddIn 統合本体に戻る](https://github.com/Monaca-App/VisionAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-VisionAddIn%20Addon-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Active%20(v0.9.7)-brightgreen.svg)]()

## 📖 概要

> [!TIP]
> **ノギスも投影機も不要！カメラに映すだけで「幅・高さ・面積・傾き角度」を実寸（mm / mm² / deg）で非接触・自動計測！**  
> **VisionAddIn_Measure** を導入すると、柔らかい部品や塗布剤など触れられないワークでも、カメラ撮像だけで寸法・面積・傾きを一瞬で数値化し、そのまま Excel 成績書へ自動記録できます。  
> 外部 SDK 不要の純 C# 内蔵エンジンで軽量に動作するため、市販の USB カメラや USB マイクロスコープと Excel だけで手軽に非接触寸法検査を始められます。

**VisionAddIn_Measure** は、Excel 外観自動化アドイン **[VisionAddIn](https://github.com/Monaca-App/VisionAddIn)** 上で動作する **エッジ・輪郭解析による寸法・面積・傾き計測専用アドオン（`VisionAnalysis.Measure.dll`）** です。

> [!NOTE]
> **公開ステータスおよび利用前提**  
> 本アドオンは実装完了済み（Active / v0.9.7）の選択購入型アドオンです。  
> [VisionAddIn 本体](https://github.com/Monaca-App/VisionAddIn) 上で動作します（対応ライセンスファイル：`VisionAddIn_Measure.License`、ライセンス未配置時は 10 分間の期間限定試用モードで動作）。校正係数の求め方や公差判定レシピは **[Measure 取扱説明書](./Manual/Measure/Measure取扱説明書.Md)** 、システム設計仕様は **VisionAddIn設計仕様書.md** をご参照ください。

---

## 🌟 導入メリット（Before / After）

| 比較項目 | 導入前（ノギス・定規による手計測） | 導入後（VisionAddIn_Measure 導入） |
| :--- | :--- | :--- |
| **個人差・ワーク変形** | ノギスの当て方や押し付け力で作業者ごとに値がばらつく | 非接触・画像解析のため個人差ゼロ。柔らかい部品も傷つけない |
| **面積・傾きの定量化** | 接着剤の塗布面積やシールの斜め貼りを数値化できない | `AREA`（mm²）や `ANGLE`（deg）で一瞬で数値化・公差判定 |
| **転記・集計の手間** | 測定値をメモして Excel へ手入力するためミスが発生 | 計測直後に Excel セルへ自動出力。グラフ・Cp/Cpk 集計へ直結 |

---

## 🏭 こんな現場・業務におすすめ（活用シーン）

| 現場・業務 | 推奨モード | 具体的な活用イメージ |
| :--- | :--- | :--- |
| **樹脂成形品・プレス品の外形寸法検査** | `WIDTH` / `HEIGHT` | 成形収縮・バリによる外寸異常を非接触で自動チェック |
| **接着剤・グリス・はんだ塗布量管理** | `AREA` | 塗布領域の面積（mm²）を計測し、塗布不足・過多を定量判定 |
| **銘板シール・ラベルの貼付傾き検査** | `ANGLE` | シールや部品が基準角度から傾いていないかを自動検査 |
| **コネクタピン・リード線の高さ確認** | `HEIGHT` / `WIDTH` | 横方向からの撮像でピンの浮き・曲がり量を数値管理 |

---

## ✨ 主な機能・特徴

1. **1 コマンドで 4 種の計測（`WIDTH` / `HEIGHT` / `AREA` / `ANGLE`）を実寸出力**
   * 基準ゲージ等で求めた校正係数（`mm/px`）に基づき、外接矩形から幅・高さ（`mm`）、前景画素数から面積（`mm2`）、二次モーメントから主軸の傾き角度（`deg`）を小数点以下 3 桁で算出します。
2. **外部 SDK 不要の純 C# 軽量エンジン（`DimensionMeasurer`）**
   * OpenCV 等の外部ライブラリを一切必要としない内蔵実装のため、追加セットアップ不要で安定・高速に動作します。
3. **Excel 公差判定 ＆ 証跡画像貼付・DB 連携**
   * 計測値と計測枠付き画像を `Cam_PasteToCell` で Excel 成績書へ自動記録し、Excel 数式や [DBAddIn](https://github.com/Monaca-App/DBAddIn) と連携してロット別統計・工程能力管理まで自動化できます。

---

## 🚀 最短 3 ステップ導入イメージ ＆ マクロ記述例

1. **定規や基準ゲージを撮像して校正係数（`mm/px = 実寸mm ÷ ピクセル数`）を求める**
2. **計測したいワーク範囲に ROI を登録する**
3. **Excel シートから `Vis_MeasureDim` を実行するだけ！**

```csv
,PARAM, SCALE_MM_PX, Text, "校正係数(mm/px)", "0.025"
,SEQUENCE, 010, Cam_Open, "FILE:.\TestImages"
,SEQUENCE, 020, Cam_SetROI, "ROI_PART", "0.15,0.15,0.70,0.70"
,SEQUENCE, 030, Cam_Capture
,SEQUENCE, 040, Vis_MeasureDim, "ROI_PART", "WIDTH", "$SCALE_MM_PX$"
,SEQUENCE, 042, Vis_MeasureDim, "ROI_PART", "AREA", "$SCALE_MM_PX$"
,SEQUENCE, 044, Vis_MeasureDim, "ROI_PART", "ANGLE", "$SCALE_MM_PX$"
,SEQUENCE, 050, Cam_PasteToCell, "B14", "320,240"
,SEQUENCE, 060, Cam_Close
```

* **セル出力例**: `OK: WIDTH=12.345mm` ／ `OK: HEIGHT=8.500mm` ／ `OK: AREA=104.933mm2` ／ `OK: ANGLE=1.250deg`

---

## 🔌 提供コマンド仕様

| コマンド名（別名） | 引数（Param 1 〜 Param 3） | 結果セル戻り値 | 主な用途 |
| :--- | :--- | :--- | :--- |
| **`Vis_MeasureDim`**<br>（別名：`Vis_Measure`） | `P1`: ROI 名<br>`P2`: 計測モード（`WIDTH` / `HEIGHT` / `AREA` / `ANGLE`、省略時 `WIDTH`）<br>`P3`: 校正係数（`mm/px`、省略時 `0.05`） | `OK: WIDTH=12.345mm` 等（`mm` / `mm2` / `deg`） | ワーク幅・高さ・塗布面積・部品傾きの非接触自動計測 |

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須本体** | [VisionAddIn](https://github.com/Monaca-App/VisionAddIn) |
| **使用エンジン** | `DimensionMeasurer`（純 C# 内蔵実装：輝度二値化・外接矩形・二次モーメント解析、外部 SDK 不要） |
| **対応ライセンス** | `VisionAddIn_Measure.License`（未配置時は 10 分間試用モード対応） |

---

## 🔗 VisionAddIn 機能別アドオン・ラインナップ

| フェーズ | アドオン名 | 提供コマンド | ページ |
| :---: | :--- | :--- | :---: |
| **Phase 1** | **`VisionAddIn_Barcode`** | `Vis_ReadBarcode`（QR / 1D・2D 読取） | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_Barcode) |
| **Phase 1** | **`VisionAddIn_Color`** | `Vis_CheckColor`（LED 点灯色・点滅判定） | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_Color) |
| **Phase 1** | **`VisionAddIn_Inspect`** | `Vis_CheckPresence` / `Vis_DiffCheck`（部品有無・差分） | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_Inspect) |
| **Phase 2** | **`VisionAddIn_7Seg`** | `Vis_Read7Seg`（7 セグ数値読取） | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_7Seg) |
| **Phase 2** | **`VisionAddIn_Ocr`** | `Vis_Ocr`（液晶・銘板 OCR） | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_Ocr) |
| **Phase 2** | **`VisionAddIn_Measure`** *(本ページ)* | `Vis_MeasureDim`（寸法・角度計測） | 本ページ |
| **Phase 3** | **`VisionAddIn_AI`** | `Vis_OnnxInfer`（ONNX 外観 AI 推論） | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_AI) |

---

## 🚀 インストール・セットアップ手順

<a href="https://github.com/Monaca-App/VisionAddIn_Measure/raw/main/Setup/VisionAddIn_Measure_Setup.zip" title="クリックするとセットアッププログラム一式をダウンロードします">
  <img src="images/Monaca_app_get.jpg" width="140" alt="プログラム（入手）" />
</a>

> 上記の **「プログラム（入手）」アイコン** をクリックすると、セットアッププログラム一式（[`VisionAddIn_Measure_Setup.zip`](https://github.com/Monaca-App/VisionAddIn_Measure/raw/main/Setup/VisionAddIn_Measure_Setup.zip)）が直接ダウンロードされます。展開後、`VisionAnalysis.Measure\setup.exe`（または `VisionAnalysis.Measure.Setup.msi`）を実行してください。

> [!IMPORTANT]
> **導入前提**  
> 本エクステンションを利用するには、事前に **[VisionAddIn 本体](https://github.com/Monaca-App/VisionAddIn)** （`Vision.Setup` および `VisionAddIn.Setup`）をインストールしておく必要があります。

### 配布アーカイブ（本リポジトリ `Setup/` 配下）

* **アーカイブ**: [`Setup/VisionAddIn_Measure_Setup.zip`](https://github.com/Monaca-App/VisionAddIn_Measure/raw/main/Setup/VisionAddIn_Measure_Setup.zip)（収録内容: `VisionAnalysis.Measure/setup.exe`, `VisionAnalysis.Measure/VisionAnalysis.Measure.Setup.msi`）

### 導入ステップ

1. **Microsoft Excel** および **Vision** をすべて終了します。
2. ダウンロードした **`VisionAddIn_Measure_Setup.zip`** を展開し、 **`VisionAnalysis.Measure/`** フォルダ内の **`setup.exe`** （または **`VisionAnalysis.Measure.Setup.msi`** ）を実行します。
   * ※ 管理者権限（UAC 承認）が必要です。Windows SmartScreen の警告が表示された場合は、「詳細情報」→「実行」をクリックして続行してください。
   * ※ 拡張 DLL は `C:\Program Files (x86)\Monaca_App_Store\Monaca Common\` へ、サンプル資材は `C:\Program Files (x86)\Monaca_App_Store\Monaca Sample\VisionAddIn\Inspect\Measure\` へ配置されます。
3. インストール完了後、Excel（または `Vision.exe`）を起動し、`Vis_MeasureDim` コマンドが利用可能であることを確認します。

### アンインストール手順
* Windows の「設定」>「アプリ」>「インストールされているアプリ」から **`Monaca VisionAnalysis.Measure`** を選択してアンインストールしてください。

---

## 💳 ライセンス・購入プラン（VisionAddIn_Measure）

> [!NOTE]
> **試用動作およびオンライン決済について**  
> ライセンス未配置・無効時は、Excel アドイン（`VisionAddIn`）・`Vision.exe` 単体起動ともに 10 分間の期間限定版として動作します（10 分超過後は未保有機能のみスルー／ロック）。  
> 用途や利用期間に合わせて、一括購入（買い切り）またはサブスクリプション（月額・週額）からお選びいただけます。メールアドレスの誤入力によるライセンス不着を防ぐため、 **事前のメールアドレス確認** を行った上で、 **Stripe** による安全なオンライン決済へご案内いたします（表記価格はすべて税別です）。

| プラン | 価格（税別） | お支払い・お申込み |
| :--- | :---: | :---: |
| **一括購入（買い切りライセンス）**<br>無期限で永続利用できるライセンスです。 | **¥98,000** | [👉 一括購入手続きへ](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=vision_measure) |
| **月額サブスクリプション**<br>月単位で利用できる定期プランです。中長期のプロジェクトにおすすめです。 | **¥8,800** / 月 | [👉 月額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=vision_measure) |
| **週額サブスクリプション**<br>週単位で手軽に利用できるプランです。短期評価や単発テストにおすすめです。 | **¥3,000** / 週 | [👉 週額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=vision_measure) |

* ※ **ライセンスファイル名**: `VisionAddIn_Measure.License`
* ※ **推奨配置先**: `%USERPROFILE%\Desktop\Monaca\License\VisionAddIn_Measure.License`（または `%USERPROFILE%\Desktop\Monaca\VisionAddIn_Measure.License`、`VisionEmulator` と共用可能）
* ※ **ライセンス形態**: 1 ユーザー / 1 PC（ノードロック方式：`PC名` および `ログインユーザー名` に紐づけ。ご購入前の `whoami` 確認手順は [VisionAddIn 本体 README](https://github.com/Monaca-App/VisionAddIn) をご参照ください）

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **本体製品ページ**: [VisionAddIn - Excel 検査工程・外観自動化アドイン](https://github.com/Monaca-App/VisionAddIn)
* **詳細マニュアル**: [Measure 取扱説明書](./Manual/Measure/Measure取扱説明書.Md)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: ご要望やお問い合わせは GitHub の Issue までお気軽にご連絡ください。
