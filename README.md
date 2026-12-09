<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# DBAddIn_SQLite - SQLite データベース連携アドオン

👉 [← DBAddIn 統合本体に戻る](https://github.com/Monaca-App/DBAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-DBAddIn%20Addon-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Active%20(v0.9.7)-brightgreen.svg)]()

## 📖 概要

**DBAddIn_SQLite** は、Excel データベース連携アドイン **[DBAddIn](https://github.com/Monaca-App/DBAddIn)** 上で動作する **SQLite 専用データベースアドオン（`DbAnalysis.SQLite.dll`）** です。

外部 DB サーバの構築・管理を一切必要とせず、単一のローカル DB ファイル（`.db` / `.sqlite`）およびインメモリ DB（`:memory:`）に対して、標準 `.xlsx` ワークシートから VBA マクロ不要で規格マスタ取得・測定値登録・過去ロット統計展開・波形／画像 BLOB 保存を実行できます。WAL（Write-Ahead Logging）モード標準有効により、読み取りと書き込みの並行性を高め、オフライン現場の単体ロギングから導入前の試用・デモ環境まで幅広く対応します。

> [!NOTE]
> **公開ステータスおよび利用前提**  
> 本アドオンは **Active (v0.9.7)** 製品です。  
> [DBAddIn 本体](https://github.com/Monaca-App/DBAddIn) 上で動作する選択購入型アドオン（対応ライセンスファイル：`DBAddIn_SQLite.License`、ライセンス未配置時は 10 分間の期間限定試用モードで動作）として提供されます。詳細マニュアルは **[SQLite 取扱説明書](./Manual/SQLite/SQLite取扱説明書.Md)** 、システム設計仕様は **DBAddIn設計仕様書.md** をご参照ください。

---

## ✨ 主な機能・特徴

1. **サーバレス・ゼロ設定で即座にトレーサビリティ運用開始**
   * DB サーバのインストールやネットワーク設定が不要。ファイルパスを指定するだけで、検査 PC 単体のローカル DB へ即座に全測定履歴を蓄積できます。
2. **WAL モード標準有効 ＆ 高速 `ON CONFLICT DO UPDATE` Upsert**
   * WAL モードを既定で有効化し、検査ログ登録中でも別アプリ・別シートからの参照を阻害しにくい設計です。`Db_Upsert` では SQLite 標準の `ON CONFLICT DO UPDATE` 構文へ自動変換します。
3. **`:memory:` / ローカル `.db` ファイル即時作成 ＆ サンプル資材による即時試用・検証**
   * 外部サーバなしでインメモリ DB（`:memory:`）や新規ローカル `.db` ファイルを即座に作成でき、`Apr/DB/ExtAnalysis/DbAnalysis.SQLite/Sample/` のサンプル資材と合わせて規格参照・結果登録・2 次元配列展開の全 15 コマンドを体験・自動テストできます。
4. **本体共通のセキュリティ・安全ガード完全継承**
   * パラメータ化クエリ強制（SQL インジェクション防止）、Read-Only ガード、SHA-256 監査証跡ハッシュ、DPAPI 暗号化プロファイル管理をすべて共通利用できます。

---

## 🔌 対応コマンド一覧（DBAddIn 共通 15 コマンド）

| コマンド群 | コマンド名 | SQLite における主な動作・用途 |
| :--- | :--- | :--- |
| **接続・トランザクション** | `Db_Open` / `Db_Close` / `Db_Begin` / `Db_Commit` / `Db_Rollback` | ローカル `.db` ファイル接続（WAL 自動適用）・一括コミット制御 |
| **ノーコード登録・参照** | `Db_Lookup` / `Db_InsertRow` / `Db_Upsert` | 規格マスタ取得、1 行登録、`ON CONFLICT DO UPDATE` によるシリアル／ロット更新 |
| **抽出・統計・汎用 SQL** | `Db_SelectToRange` / `Db_Query` / `Db_Execute` / `Db_Scalar` | 過去ロット一覧の 2 次元配列一括展開、件数・平均・最大値取得 |
| **バイナリ・同期** | `Db_InsertBlob` / `Db_SyncQueue` | 波形 CSV・エビデンス PNG・成績書 PDF の BLOB 格納、退避キュー同期 |
| **拡張方言 SQL** | `Db_NativeSql` | 当該 DB 固有の方言 SQL（ストアド・固有構文等）の直接実行 |

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須本体** | [DBAddIn](https://github.com/Monaca-App/DBAddIn)（または `TermAddIn` シーケンス統合環境） |
| **接続インタフェース / 必要ドライバ（別途導入）** | **外部 ODBC ドライバ**: **`SQLite3 ODBC Driver`**（Excel と同一ビット数：32bit / 64bit）<br>**正規 .NET ドライバ（優先・任意）**: `System.Data.SQLite.dll` または `Microsoft.Data.Sqlite.dll`（GAC または `Drivers\` フォルダへ配置時は自動優先接続）<br>**ドライバ未導入時**: ローカル起動中の `DbEmulator` がドライバを自動シミュレート |
| **対応ライセンス** | `DBAddIn_SQLite.License`（未配置時は 10 分間試用モード） |

---

## 🔗 DBAddIn データベース別アドオン・ラインナップ

| フェーズ | アドオン名 | 対象データベース | ページ |
| :---: | :--- | :--- | :---: |
| **Phase 1** | **`DBAddIn_SQLite`** *(本ページ)* | SQLite（WAL モード） | 本ページ |
| **Phase 1** | **`DBAddIn_SqlServer`** | SQL Server / Express / LocalDB | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SqlServer) |
| **Phase 1** | **`DBAddIn_PostgreSQL`** | PostgreSQL（＋ TimescaleDB） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_PostgreSQL) |
| **Phase 1** | **`DBAddIn_ODBC`** | 汎用 ODBC（Db2 / HANA / 独自 DB） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_ODBC) |
| **Phase 2** | **`DBAddIn_MySQL`** | MySQL / MariaDB | [詳細を見る](https://github.com/Monaca-App/DBAddIn_MySQL) |
| **Phase 2** | **`DBAddIn_Oracle`** | Oracle Database（マネージド単体） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Oracle) |
| **Phase 2** | **`DBAddIn_Access`** | Microsoft Access（`.accdb` / `.mdb`） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Access) |
| **Phase 3** | **`DBAddIn_DuckDB`** | DuckDB（大量波形・Parquet 高速集計） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_DuckDB) |
| **Phase 3** | **`DBAddIn_InfluxDB`** | InfluxDB（時系列ロギング・Grafana 連携） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_InfluxDB) |

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **本体製品ページ**: [DBAddIn - Excel データベース連携・トレーサビリティアドイン](https://github.com/Monaca-App/DBAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: ご要望やお問い合わせは GitHub の Issue までお気軽にご連絡ください。
