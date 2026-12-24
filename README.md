# 漢方くらべ

同じ処方（例：抑肝散加陳皮半夏）を、ツムラ・クラシエ・コタローなど各社の医療用エキス製剤で並べて、違うところだけ黄色で目立たせるWebアプリ。

- 画面: GitHub Pages（index.html）。iPhoneはホーム画面に追加して使う
- サーバー: Supabase Edge Function `kampo-kurabe`（quruquruyuki's Project）。ログイン済み・ALLOWED_EMAIL のアカウントのみ
- 表: `kk_products`（1製品1行。生薬は herbs に [{name, g}]。出典URL・取得日つき）/ `kk_prices`（読み込んだ薬価）
- 追加のしかた: ＋ → PMDAの添付文書ページのURL／PDF／貼り付けた文章 → AIが項目を読み取る → 確かめて保存
- 読み込みに行くのはPMDA（pmda.go.jp）と厚労省（mhlw.go.jp）だけ。社内資料は使わない
- 比べる項目: 剤形・1日量・エキス量・薬価・構成生薬（g）・効能又は効果・用法及び用量・改訂・出典・取得日
- 薬価: 設定 → 厚労省の「薬価基準収載品目リスト」（内用薬のExcel）を選ぶかURL（mhlw.go.jp）を入れて読み込む。漢方製剤（コード520…）の行だけを表 `kk_prices` に入れ、販売名が一致する製品に自動で出す。読み込み直すと前のものと入れ替わる（4月の改定ごと）。基準日と出どころを画面に表示。手で入れた薬価があればそちらを先に出す
- 使うシークレット: ALLOWED_EMAIL / ANTHROPIC_API_KEY（ほかのアプリと共通）
- AIのモデルは app_settings（app = kampo）の `extract_model` で変えられる（初期値 claude-sonnet-5-6）
- 先生に見せるときは社内確認を通すこと（画面にも表示）
