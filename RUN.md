# 毎日の更新手順（予約実行用）

Googleドライブ: フォルダ「グランシャトー」(id 1O3_kSCZ9grnI-zZT8yE0wzfqnwNWdZXK)
出力先: その中の「出力」(id 1j8Z2-yk2NjQ6HBEgbu8E7aWVIplOl_cg)

1. `python3 scripts/update.py --last` で履歴の最新日 LAST を確認
2. ドライブで「グランシャトー」フォルダ直下の `gc_YYYYMMDD.csv` を探し、LAST より後の日付のものを read_file_content で読み、
   内容をそのまま `inbox/gc_YYYYMMDD.csv` に書く（1行目は見出し `日付,台番,機種名,差枚,G数`、行末の空白は削る）
3. `gc_osusume.csv` があれば同様に `inbox/gc_osusume.csv` に書く
4. `python3 scripts/update.py` を実行（1日あたり約1分）。`NO_NEW_DAYS` なら終了
5. `out/` の2ファイルを「出力」フォルダへ create_file でアップロード
   （base64Content は `sha256:<sha256>:<絶対パス>` のファイル参照、contentMimeType は
   application/vnd.openxmlformats-officedocument.spreadsheetml.sheet、disableConversionToGoogleType=true）。
   アップロード後、「出力」フォルダ内の古い日付のファイルは trash_file で消す
6. `git add -A && git commit -m "update <日付>" && git push`（out/ はコミットしない）
