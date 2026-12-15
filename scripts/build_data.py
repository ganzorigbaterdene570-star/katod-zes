"""Excel -> site/data.enc.json (AES-GCM шифрлэгдсэн; нэвтрэх нэр+кодоор л нээгдэнэ)

Ашиглах:  python scripts/build_data.py [excel] [out]
Нэвтрэх нэр/код: SITE_USER, SITE_PASS орчны хувьсагч, эсвэл асуугаад оруулна.
"""
import base64, datetime as dt, getpass, hashlib, json, os, sys
import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ITER = 200_000
src = sys.argv[1] if len(sys.argv) > 1 else "data/katod-zes.xlsx"
out = sys.argv[2] if len(sys.argv) > 2 else "site/data.enc.json"
user = os.environ.get("SITE_USER") or input("Нэвтрэх нэр: ")
pw = os.environ.get("SITE_PASS") or getpass.getpass("Нэвтрэх код: ")

wb = openpyxl.load_workbook(src, data_only=True)


def d(v):
    return v.strftime("%Y-%m-%d") if isinstance(v, (dt.datetime, dt.date)) else None


bundles = []
for r in wb["Бүртгэл"].iter_rows(min_row=5, values_only=True):
    if not r[1] or not r[3]:
        continue
    bundles.append(dict(no=r[0], date=d(r[1]), batch=r[2], bundle=r[3], plates=r[4] or 0,
                        weight=r[5] or 0, scrap=r[6] or 0, avg=r[7], check=r[8], note=r[9]))

days = []
for r in wb["Өдрийн нэгтгэл"].iter_rows(min_row=5, values_only=True):
    if not isinstance(r[0], (dt.datetime, dt.date)):
        continue
    days.append(dict(date=d(r[0]), bundles=r[1], plates=r[2], weight=r[3], scrap=r[4],
                     docPlates=r[5], docWeight=r[6], diffPlates=r[7], diffWeight=r[8], status=r[9]))

plain = json.dumps(dict(bundles=bundles, days=days), ensure_ascii=False).encode()
salt, iv = os.urandom(16), os.urandom(12)
key = hashlib.pbkdf2_hmac("sha256", f"{user}\n{pw}".encode(), salt, ITER, 32)
ct = AESGCM(key).encrypt(iv, plain, None)
b = lambda x: base64.b64encode(x).decode()
with open(out, "w", encoding="utf-8") as f:
    json.dump(dict(iter=ITER, salt=b(salt), iv=b(iv), data=b(ct)), f)
print(len(bundles), "боодол,", len(days), "өдөр ->", out)
