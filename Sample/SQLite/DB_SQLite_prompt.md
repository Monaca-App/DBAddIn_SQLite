# 拡張サンプルガイド：DbAnalysis.SQLite

## 概要
SQLite ローカルファイル DB 連携・オフライン退避キュー検証 を行うための専用サンプルです。

## 同梱ファイル
* `DB_SQLite.csv`: `DbAnalysis.SQLite` 向けシーケンス定義
* `DB_SQLite.demu.xml`: `DbEmulator` 読込用チャネル定義（ポート `15401` / プリセット `Factory_QC`）
* `DB_SQLite_Profile_Sample.xml`: 接続プロファイルサンプル（書き込み用 `Local_Factory_QC` / 閲覧専用 `Local_Factory_QC_RO`）
* `SQLite_NativeSql_Sample.csv`: `Db_NativeSql` によるプロバイダ固有 SQL サンプル

## 実行手順
1. `DbEmulator.exe` で `DB_SQLite.demu.xml` を読み込み、チャネルを開始します。
2. `DB.exe` または Excel の `DBAddIn` からプロファイル `Local_Factory_QC` を選択して `DB_SQLite.csv` を実行します。
