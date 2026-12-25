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
user = (os.environ.get("SITE_USER") or input("Нэвтрэх нэр: ")).strip()
pw = os.environ.get("SITE_PASS")
while not pw:
    pw = getpass.getpass("Нэвтрэх код: ")
    if pw != getpass.getpass("Нэвтрэх код (давтах): "):
        print("Хоёр код таарахгүй байна, дахин оруулна уу.")
        pw = None
print("Нэвтрэх нэр:", user, "| кодын урт:", len(pw))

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
                        bath=r.get("Банны дугаар", r.get("Багцын дугаар")), bundle=r["Боодлын дугаар"],
                        plates=r["Хавтангийн тоо, ш"] or 0, weight=r["Цэвэр жин, кг"] or 0,
                        avg=r["1 хавтангийн дундаж жин, кг"], check=r["Шалгалт"], note=r["Тайлбар"]))

scrap = []
for r in rows("Гологдол", "№"):
    if not r["Огноо"] or not r["Гологдол зэс жин, кг"]:
        continue
    scrap.append(dict(no=r["№"], date=d(r["Огноо"]), doc=r.get("Баримтын дугаар"),
                      plates=r["Хавтангийн тоо, ш"] or 0, weight=r["Гологдол зэс жин, кг"],
                      reason=r.get("Шалтгаан"), check=r["Шалгалт"], note=r["Тайлбар"]))

# Баримтын дүнг л «Өдрийн нэгтгэл»-ээс авна; өдрийн дүнг бүртгэлээс бодно
# (нэгтгэл хуудсанд огноо дутуу байсан ч өдөр орхигдохгүй).
docs = {d(r["Огноо"]): r for r in rows("Өдрийн нэгтгэл", "Огноо")
        if isinstance(r["Огноо"], (dt.datetime, dt.date))}

days = []
for day in sorted({x["date"] for x in bundles + scrap}):
    bs = [x for x in bundles if x["date"] == day]
    plates = sum(x["plates"] for x in bs)
    weight = sum(x["weight"] for x in bs)
    lost = sum(x["weight"] for x in scrap if x["date"] == day)
    doc = docs.get(day, {})
    dp, dw = doc.get("Баримтын нийт хавтан, ш"), doc.get("Баримтын нийт жин, кг")
    if dp is None or dw is None:
        dp = dw = diff_p = diff_w = None
        status = "Баримт оруулаагүй"
    else:
        diff_p, diff_w = plates - dp, weight - dw
        status = "Таарсан" if not diff_p and abs(diff_w) < 0.01 else "Зөрүүтэй"
    days.append(dict(date=day, bundles=len(bs), plates=plates, weight=weight, scrap=lost,
                     scrapPct=lost / (weight + lost) if weight + lost else 0,
                     docPlates=dp, docWeight=dw, diffPlates=diff_p, diffWeight=diff_w,
                     status=status))

plain = json.dumps(dict(bundles=bundles, scrap=scrap, days=days), ensure_ascii=False).encode()
salt, iv = os.urandom(16), os.urandom(12)
key = hashlib.pbkdf2_hmac("sha256", f"{user}\n{pw}".encode(), salt, ITER, 32)
ct = AESGCM(key).encrypt(iv, plain, None)
b = lambda x: base64.b64encode(x).decode()
with open(out, "w", encoding="utf-8") as f:
    json.dump(dict(iter=ITER, salt=b(salt), iv=b(iv), data=b(ct)), f)
print(len(bundles), "боодол,", len(days), "өдөр ->", out)
