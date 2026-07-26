# 成果物・作業引き継ぎ仕様書 (HANDOVER)

**プロジェクト名**: 店舗専用 AIシステムアラカルト (みっきーCAFE&LIFE)  
**格納ディレクトリ**: `/Users/mickey/dev/Business Develop/`  
**最終更新日**: 2026年7月26日

---

## 📁 1. 成果物の全体ファイル構造

全成果物は、ご指定の `/Users/mickey/dev/Business Develop/` 配下にすべて綺麗に整理されて格納されています。

```text
/Users/mickey/dev/Business Develop/
├── HANDOVER.md                   ← 【本ドキュメント】引き継ぎ仕様書
├── sales_script.md               ← 営業トークスクリプト・価格提案資料
│
├── demo-lp/                      ← 【主要成果物 1】Web LP ＆ インタラクティブデモ
│   ├── index.html                ← LP全体HTML (全9デモタブ、保証、FAQ、問合せ)
│   ├── app.js                    ← 実物デモエンジン (LINE、オーダー計算、タイピング等)
│   ├── styles.css                ← カフェトンマナ (＃FAF8F5, ＃3B5B3E) ＆ スマホ対応CSS
│   └── mickey_icon.png           ← 開発者みっきーのアイコン画像
│
└── flyer/                        ← 【主要成果物 2】印刷用A4チラシ・PPTX
    ├── flyer.html                ← A4チラシ印刷用HTML (300DPI高解像度対応)
    ├── flyer.css                ← チラシ用レイアウトスタイル
    ├── mickey_icon.png           ← チラシ掲載用アイコン
    └── ... (各種ビルド用スクリプト・背景画像等)
```

---

## 🚀 2. 各成果物の概要と確認方法

### ① WEBアプリケーション・デモLP (`demo-lp/`)
- **概要**: `https://mickeycafelife.com/ai/` の全9機能（インスタAI、専用HP、MEO返信、LINE自動応答、自社予約、モバイルオーダー、シフトAI、マニュアルBot、POP作成）の実物デモエンジンを完全復元し、温かみのあるカフェアースグリーン/カフェブラウンのトンマナとスマートフォンレスポンシブ表示に対応させたWebサイト。
- **起動方法**:
  - **ブラウザ直接開く**: `file:///Users/mickey/dev/Business%20Develop/demo-lp/index.html`
  - **ターミナル一発起動**: `open "/Users/mickey/dev/Business Develop/demo-lp/index.html"`
  - **ローカルサーバー経由**: `python3 -m http.server 8080` を実行後 `http://localhost:8080/demo-lp/` にアクセス

### ② 印刷用A4チラシ (`flyer/`)
- **概要**: 印刷・配布用のA4フルカラーチラシデザインHTML。
- **確認方法**: `open "/Users/mickey/dev/Business Develop/flyer/flyer.html"`

### ③ 営業スクリプト (`sales_script.md`)
- **概要**: 飲食店オーナー向けのアラカルトシステム提案トークおよび価格プラン・購入手続き案内テキスト。

---

## 🛠️ 3. 今後の運用・カスタマイズ手順

1. **デザイン・トーン＆マナーの微調整**:
   - `demo-lp/styles.css` の `:root` カラー定義（`--color-green: #3B5B3E;`, `--color-brown: #6E5039;` 等）を変更することで、全ページのテーマカラーを即座に一括変更可能です。
2. **デモ動的処理の拡張**:
   - `demo-lp/app.js` に各機能のレスポンスデータやロジックが集約されています。新しいシミュレーションパターンを追加する場合は `app.js` を編集します。
3. **サーバーデプロイ・公開**:
   - `demo-lp/` フォルダ内のファイル（`index.html`, `app.js`, `styles.css`, `mickey_icon.png`）をそのままレンタルサーバー（ロリポップ、エックスサーバー、ConoHa WING等）またはFTPでアップロードするだけで即時公開可能です。

---

以上で作業の引き継ぎ準備は完了しています。
