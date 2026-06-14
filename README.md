# tcci - 小規模事業者持続化補助金 申請書自動生成システム（2026年版）

土浦商工会議所（TCCI）向け。Googleフォームの回答をもとに、Gemini APIで
「経営計画書 兼 補助事業計画書（様式2）」のドラフトを自動生成し、Googleドキュメント化・
メール通知するGoogle Apps Script（GAS）アプリです。

## 構成

| ファイル | 内容 |
| --- | --- |
| `src/コード.gs` | 本体（フォーム生成・AI生成・ドキュメント化・通知） |
| `src/appsscript.json` | GASマニフェスト |
| `.clasp.json` | clasp連携設定（scriptId 紐付け済み） |

- Script ID: `1gg5gT-wxOq65AjD4CR0DsOEZDdzQJA6uuMMRKpN9Ph_CrQoyvZU8fMgG`
- 所有者アカウント: `kubota@banso.tokyo.jp`

## 2026年版の主な変更点

- Geminiモデルを `gemini-2.5-flash` に更新（1.5系は提供終了のため）
- APIキーを**スクリプトプロパティ管理**に変更（コード直書きを廃止）
- 年度・年号（令和8年度／2026）を `CONFIG` で一元管理
- AIプロンプトを様式2の公式構成に沿って改善（数値目標・強み活用・加点項目・ハルシネーション防止）
- 生成ドキュメントを**見出し／太字／箇条書き**で整形出力
- 通知メールをHTML化
- フォームの45項目は従来どおり（変更なし）

## セットアップ

### 1. APIキーの登録（必須）
Apps Scriptエディタ →「プロジェクトの設定」→「スクリプト プロパティ」で
`GEMINI_API_KEY` に**新しく発行したGemini APIキー**を登録してください。

> ⚠️ 旧コードに直書きされていたAPIキーは漏洩しているため、必ず再発行（無効化）してください。

### 2. デプロイ
- `createFormAndSetup()` を一度実行 → フォーム作成・送信トリガー設定
- `testGemini()` で接続確認

## clasp での開発（任意）

```bash
npm install -g @google/clasp
clasp login                 # kubota@banso.tokyo.jp でログイン
clasp pull                  # 最新を取得
# 編集後
clasp push                  # GASへ反映
```
