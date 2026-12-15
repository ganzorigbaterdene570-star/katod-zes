# Катодын зэсийн бүртгэл – «Мак аранжин зэс»

Excel бүртгэлээс автоматаар үүсдэг статик вэб сайт (GitHub Pages).

## Нэвтрэлт
Өгөгдөл нь нэвтрэх нэр + кодоор AES-256 шифрлэгдсэн (`site/data.enc.json`). Excel болон код repo-д **орохгүй** (`data/` нь .gitignore-д).

## Шинэчлэх арга
1. Excel-ийг `data/katod-zes.xlsx` болгон хадгална.
2. `pip install openpyxl cryptography`
3. `python scripts/build_data.py` — нэвтрэх нэр, кодыг асууна (код солих бол энд шинээр оруулна).
4. `git add site/data.enc.json && git commit -m "update" && git push`

## GitHub дээр анх тохируулах
Repo → Settings → Pages → Source: **GitHub Actions**.
