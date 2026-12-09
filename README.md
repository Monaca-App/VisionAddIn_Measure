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

**VisionAddIn_Measure** は、Excel 外観自動化アドイン **[VisionAddIn](https://github.com/Monaca-App/VisionAddIn)** 上で動作する **エッジ・輪郭解析による寸法・面積・傾き計測専用アドオン（`VisionAnalysis.Measure.dll`）** です。

事前に校正したスケール係数（`mm/px`）に基づき、ROI 内のワークエッジ間距離（幅・高さ・外径）・輪郭面積・傾き角度を実寸値（`mm` / `mm²` / `deg`）で自動計測し、標準 `.xlsx` ワークシートの結果セルへ転記します。USB マイクロスコープや固定カメラを用いた非接触簡易寸法検査・公差判定に最適です。

> [!NOTE]
> **公開ステータスおよび利用前提**  
> 本アドオンは実装完了済み（Active / v0.9.7）の選択購入型アドオンです。  
> [VisionAddIn 本体](https://github.com/Monaca-App/VisionAddIn) 上で動作します（対応ライセンスファイル：`VisionAddIn_Measure.License`、ライセンス未配置時は 10 分間の期間限定試用モードで動作）。詳細マニュアルは **[Measure 取扱説明書](./Manual/Measure/Measure取扱説明書.Md)** 、システム設計仕様は **VisionAddIn設計仕様書.md** をご参照ください。

---

## ✨ 主な機能・特徴

1. **スケール校正（`mm/px`）による実寸計測（幅・高さ・面積・角度）**
   * 基準ゲージや既知寸法の治具で校正した係数を用いて、非接触で幅（`WIDTH`）・高さ（`HEIGHT`）・面積（`AREA`）・傾き（`ANGLE`）を数値化します。
2. **エッジ・輪郭オーバーレイ付きエビデンス画像の自動生成**
   * 計測基準線と実測値（mm / deg）を画像上に重畳描画し、`Cam_PasteToCell` でそのまま検査成績書へ貼付できます。
3. **Excel 公差判定 ＆ トレーサビリティ DB 連携**
   * 取得した実寸値はそのまま Excel の上下限規格式（または `Judge` コマンド）で自動合否判定でき、`DBAddIn` によるロット別統計・工程能力管理へシームレスに連携します。

---

## 🔌 提供コマンド仕様

| コマンド名 | 引数（Param 1 〜 Param 3） | 結果セル戻り値 | 主な用途 |
| :--- | :--- | :--- | :--- |
| **`Vis_MeasureDim`** | `P1`: ROI 名<br>`P2`: 計測モード（`WIDTH` / `HEIGHT` / `AREA` / `ANGLE`）<br>`P3`: 校正係数（`mm/px`） | 数値（`mm` / `mm²` / `deg`） | ワーク幅・外径・塗布面積・部品傾きの非接触自動計測 |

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

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **本体製品ページ**: [VisionAddIn - Excel 検査工程・外観自動化アドイン](https://github.com/Monaca-App/VisionAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: ご要望やお問い合わせは GitHub の Issue までお気軽にご連絡ください。
