# 漢方くらべ

同じ処方（例：抑肝散加陳皮半夏）を、ツムラ・クラシエ・コタローなど各社の医療用エキス製剤で並べて、違うところだけ黄色で目立たせるWebアプリ。

- 画面: GitHub Pages（index.html）。iPhoneはホーム画面に追加して使う
- サーバー: Supabase Edge Function `kampo-kurabe`（quruquruyuki's Project）。ログイン済み・ALLOWED_EMAIL のアカウントのみ
- 表: `kk_products`（1製品1行。生薬は herbs に [{name, g}]。使用上の注意 precautions。出典URL・取得日・前回の中身のハッシュつき）/ `kk_prices`（読み込んだ薬価）/ `kk_revisions`（改訂のお知らせ）/ `kk_config`
- 追加のしかた: ＋ → PMDAの添付文書ページのURL／PDF／貼り付けた文章 → AIが項目を読み取る → 確かめて保存
- 読み込みに行くのはPMDA（pmda.go.jp）と厚労省（mhlw.go.jp）だけ。社内資料は使わない
- 比べる項目: 剤形・1日量・エキス量・薬価・構成生薬（g）・効能又は効果・用法及び用量・改訂・出典・取得日
- 薬価: 設定 → 厚労省の「薬価基準収載品目リスト」（内用薬のExcel）を選ぶかURL（mhlw.go.jp）を入れて読み込む。漢方製剤（コード520…）の行だけを表 `kk_prices` に入れ、販売名が一致する製品に自動で出す。読み込み直すと前のものと入れ替わる（4月の改定ごと）。基準日と出どころを画面に表示。手で入れた薬価があればそちらを先に出す
- 改訂見張り: 設定（⋯）の「改訂見張り」でオン・オフ（初期値オフ。値は app_settings の app=kampo, key=revision_watch）。オフの間は定期実行が来てもすぐ終わり、PMDAもAIも使わない。オンのときは pg_cron `kampo-kurabe-weekly-mon0600`（毎週日曜 21:00 UTC = 月曜 6:00 JST）。出典がPMDAの製品を1件ずつ3秒あけて読み、前回と同じ（中身のハッシュ or 改訂年月が同じ）ならAIは使わない。変わっていたらAIで読み直し、項目ごとの違い（改訂・剤形・1日量・エキス量・生薬・効能・用法・使用上の注意など）を `kk_revisions` に残す。1回にAIで読み直すのは3件まで（残りは次の回）。画面の🔔「改訂のお知らせ」に出る。「今すぐ確かめる」もある
- 自動で読めない製品は、製品の画面の「新しい版の添付文書を読み込む」でPDFや文章を入れ直すと、前の版との違いが同じお知らせに残る
- 定期実行の合言葉は `kk_config` の cron_key
- 使うシークレット: ALLOWED_EMAIL / ANTHROPIC_API_KEY（ほかのアプリと共通）
- AIのモデルは app_settings（app = kampo）の `extract_model` で変えられる（初期値 claude-sonnet-5-6）
- 先生に見せるときは社内確認を通すこと（画面にも表示）

## 動き
全アプリ共通の動き（https://quruquruyuki.github.io/motion/）を読み込んでいます。ボタンの押し心地、読み込み中の文字、一覧の出方などが自動でつきます。止めたいときは `<html data-motion="off">`。
