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


def rows(sheet, first):
    """Толгой мөрийг (first баганын нэрээр) олж, баганын нэрээр dict болгон буцаана."""
    ws = wb[sheet]
    it = ws.iter_rows(values_only=True)
    head = None
    for r in it:
        if r and r[0] == first:
            head = list(r)
            break
    for r in it:
        yield dict(zip(head, r))


bundles = []
for r in rows("Бүртгэл", "№"):
    if not r["Огноо"] or not r["Боодлын дугаар"]:
        continue
    bundles.append(dict(no=r["№"], date=d(r["Огноо"]), doc=r.get("Баримтын дугаар"),
                        batch=r.get("Багцын дугаар"), bundle=r["Боодлын дугаар"],
                        plates=r["Хавтангийн тоо, ш"] or 0, weight=r["Цэвэр жин, кг"] or 0,
                        avg=r["1 хавтангийн дундаж жин, кг"], check=r["Шалгалт"], note=r["Тайлбар"]))

scrap = []
for r in rows("Гологдол", "№"):
    if not r["Огноо"] or not r["Гологдол зэс жин, кг"]:
        continue
    scrap.append(dict(no=r["№"], date=d(r["Огноо"]), doc=r.get("Баримтын дугаар"),
                      plates=r["Хавтангийн тоо, ш"] or 0, weight=r["Гологдол зэс жин, кг"],
                      reason=r.get("Шалтгаан"), check=r["Шалгалт"], note=r["Тайлбар"]))

days = []
for r in rows("Өдрийн нэгтгэл", "Огноо"):
    if not isinstance(r["Огноо"], (dt.datetime, dt.date)):
        continue
    days.append(dict(date=d(r["Огноо"]), bundles=r["Боодлын тоо"], plates=r["Хавтангийн тоо, ш"],
                     weight=r["Цэвэр жин, кг"], scrap=r["Гологдол зэс жин, кг"] or 0,
                     scrapPct=r.get("Гологдлын хувь") or 0,
                     docPlates=r["Баримтын нийт хавтан, ш"], docWeight=r["Баримтын нийт жин, кг"],
                     diffPlates=r["Хавтангийн зөрүү"], diffWeight=r["Жингийн зөрүү, кг"],
                     status=r["Шалгалт"]))

plain = json.dumps(dict(bundles=bundles, scrap=scrap, days=days), ensure_ascii=False).encode()
salt, iv = os.urandom(16), os.urandom(12)
key = hashlib.pbkdf2_hmac("sha256", f"{user}\n{pw}".encode(), salt, ITER, 32)
ct = AESGCM(key).encrypt(iv, plain, None)
b = lambda x: base64.b64encode(x).decode()
with open(out, "w", encoding="utf-8") as f:
    json.dump(dict(iter=ITER, salt=b(salt), iv=b(iv), data=b(ct)), f)
print(len(bundles), "боодол,", len(days), "өдөр ->", out)
