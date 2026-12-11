# e-Gov 電子申請API 連携の設計（調査と設計のみ・送信はしない）

調査 2026-12-11（一次ソース：developer.e-gov.go.jp・厚生労働省）。【確】公式で確認／【推】推測。

## 1. 分かった事
| 論点 | 結論 |
|---|---|
| 系統 | 【確】現行は「電子申請API」1系統（旧「外部連携API」は 2024-01-31 終了・旧キー不可） |
| 36協定は対象か | 【確】一般 4950013320681000・特別 4950013320677000・1年変形 4950013309667000 の3つとも API対象手続一覧に「標準形式」で掲載 |
| 送る中身 | 【確】kousei.xml＋様式XML＋添付をZIP→Base64で `POST /apply`。今回の読込用ZIPとほぼ同じ構成（ルートフォルダ名が手続IDになる点だけ違う） |
| 認証 | 【確】OAuth2/OpenID Connect の認可コード方式（client_id＝ソフトウェアID）。アクセストークン1時間・リフレッシュ180日で1回ごとに差し替え。ログインは e-Govアカウント／GビズID 等 |
| 電子署名 | 【確】労働基準関係は署名不要（付けるとエラー）。社労士の提出代行は「提出代行に関する証明書」PDFの添付で可 |
| 必要な登録 | 【確】検証環境APIキー発行（申請不要・ソフトウェアID払い出し）→開発→最終確認試験（2週間以内）→成績書提出→本番APIキー。【推】費用の条項なし＝無料と見込み、法人番号は任意＝個人事業者でも登録できそう（明記なし） |
| 状況・控え | 【確】`GET /apply/lists`・`GET /apply/{到達番号}` で状況、`GET /notice/lists`→`GET /official_document/...` で公文書取得→取得完了登録 |
| 先行事例 | 【確】厚労省「電子申請様式作成支援ツール」が試験合格・36協定と1年変形に対応（控え取得あり） |

**出典**
- API仕様の入口・区分: https://developer.e-gov.go.jp/contents/specification
- 旧外部連携APIの終了: https://developer.e-gov.go.jp/contents/preparation/notice.html
- API対象手続一覧（PDF）: https://developer.e-gov.go.jp/sites/default/files/filebrowser/e-gov/specification/shinsei-api/doc/taisho_list.pdf
- API仕様書（エンドポイント）: https://developer.e-gov.go.jp/sites/default/files/filebrowser/e-gov/redoc/redoc-static.html
- 利用ガイド（登録・試験の流れ）: https://developer.e-gov.go.jp/sites/default/files/filebrowser/e-gov/doc/specification/specification/denshishinsei-guide_20260925.pdf
- 開発FAQ（トークン期限・検証環境）: https://developer.e-gov.go.jp/sites/default/files/filebrowser/e-gov/doc/specification/specification/denshishinsei-api_faq_v3.pdf
- 利用規約: https://developer.e-gov.go.jp/contents/specification/shinsei-api/shinsei-api-terms.html
- 労働基準関係手続（署名不要・様式仕様）: https://developer.e-gov.go.jp/contents/specification/document-api/labour-standards.html
- 社労士の提出代行証明書: https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/0000184033.html
- 厚労省 電子申請様式作成支援ツール: https://www.startup-roudou.mhlw.go.jp/support_1.html

## 2. 設計（梅の範囲）
```
[ZIP作成（実装済み）] → 形式チェック POST /apply/check → 送信 POST /apply（到達番号を台帳へ）
   → 状況照会（毎朝・GET /apply/{到達番号}）→ 公文書 GET /official_document → 取得完了 POST → 顧問先フォルダへ保存
```
- 認可：社労士本人のアカウントでブラウザ1回ログイン→リフレッシュトークンを鍵置き場へ（1回ごとに上書き保存・180日で再ログイン）。
- 送信は1件ずつ人が「送信」を押す（自動一括送信はしない＝誤送信の毀損が大きい）。形式チェックが通らない物は送らない。
- 台帳：事業所・手続・到達番号・状況・公文書の保存先。
- 稼働場所：社労士事務所のPC（顧問先情報と認可トークンをクラウドに置かない）。

## 3. 分からない事（API利用登録の前に確かめる）
- 自社内利用でも最終確認試験が要るか（本番キー有効化に試験が要る＝実質必要と見る）
- 提出代行者情報を kousei.xml のどこに書くか（様式仕様ZIP v3.5 未展開）
- 公文書の中身（受付印つき控えか通知のみか）・取得期限・呼び出し回数上限
- 社労夢など既存ソフトのAPI対応状況
