---
name: outlook-toplu-mail
description: Use when preparing the same Outlook draft email for multiple recipients listed in an Excel file. Creates one ready draft per recipient in Drafts; never sends. Triggers when user asks to send/prepare an RFQ, inquiry, or any draft to a supplier/company list in an Excel table.
---

# Outlook Toplu Mail Taslakları

Outlook'ta hazır bir taslağı, Excel'deki firma listesindeki her adres için ayrı bir taslak olarak
Taslaklar klasörüne kaydeder. **Mail gönderilmez** — Outlook'ta gönderme, taşıma, silme yasak;
gönderen her zaman kullanıcıdır.
Orijinal taslağa dokunulmaz; Subject, gövde, CC, **ekler** birebir korunur, sadece To değişir.

---

## RFQ / TALEP MAİLLERİ HAKKINDA ÖNEMLI KURAL

> **Mail gövdesi kısa tutulur.** Asıl talep (ürün listesi, teknik şartname vb.) **EK olarak** gönderilir —
> Excel, PDF veya Word dosyası. Mail gövdesine ürün tablosu, uzun liste **yazılmaz.**
>
> Doğru yaklaşım: *"Ekli talebimize göre fiyat teklifinizi iletmenizi rica ederiz."*
>
> Bu yüzden taslakta mutlaka **ek var mı kontrol et**. Ek yoksa kullanıcıyı uyar.

---

## AKIŞ — 4 ADIM

### Adım 1 — Excel'i oku ve alıcıları belirle

**ÖNEMLİ:** Aynı Excel dosyasının farklı sheet'leri farklı firma listeleri içerebilir.
`wb.active` dosyanın en son kaydedildiğindeki sheet'i döndürür — o anda Excel'de hangi
sheet'in seçili olduğunu yansıtmaz. Bu yüzden sheet'i kullanıcıyla doğrula.

```python
import openpyxl, shutil, sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# Dosya açıksa kopyala, kopyadan oku
src = r"EXCEL_YOLU"
tmp = r"C:\Users\tugrademirors\AppData\Local\Temp\kardex_tmp_read.xlsx"
shutil.copy2(src, tmp)

wb = openpyxl.load_workbook(tmp)
print("Mevcut sheet'ler:", wb.sheetnames)
print("Aktif sheet (son kayıt):", wb.active.title)
```

Çıktıyı kullanıcıya göster ve **hangi sheet'i kullanmasını istediğini sor.**

Kullanıcı onayladıktan sonra o sheet'i yükle ve alıcıları çıkar:

```python
ws = wb["KULLANICI_SHEET_ADI"]   # wb.active değil — kullanıcının seçtiği

firms = []
for row in ws.iter_rows(min_row=2, values_only=True):
    if row[1] and row[5]:   # Şirket adı ve email dolu
        firms.append({"name": row[1], "email": row[5]})

for f in firms:
    print(f["name"], "|", f["email"])
```

**Renk filtresi (sarı veya başka renk işaretli satırlar):**

Kullanıcı "sarı olanları gönder" veya "işaretli olanlara gönder" diyorsa:

```python
import openpyxl, shutil

src = r"EXCEL_YOLU"
tmp = r"C:\Users\tugrademirors\AppData\Local\Temp\kardex_tmp_read.xlsx"
shutil.copy2(src, tmp)

wb = openpyxl.load_workbook(tmp)
ws = wb["SHEET_ADI"]

firms = []
for row in ws.iter_rows(min_row=2):
    is_colored = False
    for cell in row:
        f = cell.fill
        if f and f.fgColor and f.fgColor.type == 'rgb':
            rgb = f.fgColor.rgb  # 'FFFFFFXX' formatında
            if len(rgb) == 8:
                r = int(rgb[2:4], 16)
                g = int(rgb[4:6], 16)
                b = int(rgb[6:8], 16)
                # Sarı: yüksek R, yüksek G, düşük B
                if r > 200 and g > 200 and b < 100:
                    is_colored = True
                    break
    if is_colored:
        vals = [c.value for c in row]
        if vals[1] and vals[5]:
            firms.append({"name": str(vals[1]), "email": str(vals[5])})

for f in firms:
    print(f["name"], "|", f["email"])
```

Firma listesini kullanıcıya göster, onay al.

---

### Adım 2 — Taslağı doğrula

Outlook'taki en son değiştirilen taslağı oku:

```python
import win32com.client as win32, pythoncom
pythoncom.CoInitialize()
outlook = win32.Dispatch('outlook.application')
ns = outlook.GetNamespace('MAPI')
drafts = ns.GetDefaultFolder(16)
items = drafts.Items
items.Sort('[LastModificationTime]', True)
draft = items.GetFirst()

print("KONU:", draft.Subject)
print("CC:", draft.CC)
print("EK SAYISI:", draft.Attachments.Count)
for i in range(1, draft.Attachments.Count + 1):
    print("  Ek:", draft.Attachments.Item(i).FileName)
print("GÖVDE (ilk 300 karakter):", draft.Body[:300])
```

Kullanıcıya göster:
```
KONU    : ...
CC      : ...
EKLER   : dosya1.xlsx, dosya2.pdf  (veya "Ek yok")
GÖVDE   : (ilk ~300 karakter)
```

> **Ek yoksa uyar:** "Taslakta ek bulunamadı. RFQ maillerinde asıl talep dosyasının ek olarak
> eklenmesi gerekir. Devam etmek istiyor musunuz?"

Kullanıcı "tamam" / "evet" deyene kadar taslakları oluşturma. Hiçbir durumda `Send()` çağırma.

---

### Adım 3 — Python ile taslakları oluştur (draft.Copy() kullanarak)

**ZORUNLU:** Her firma için `draft.Copy()` ile kopya oluştur ve `Save()` ile Taslaklar'a kaydet — orijinal taslak bozulmaz,
ekler ve CC dahil her şey korunur. `CreateItem(0)` **kullanma** — ekler kaybolur.

Script'i dosyaya yaz ve çalıştır:

```python
import win32com.client as win32, pythoncom, time
pythoncom.CoInitialize()
outlook = win32.Dispatch('outlook.application')
ns = outlook.GetNamespace('MAPI')
drafts = ns.GetDefaultFolder(16)
items = drafts.Items
items.Sort('[LastModificationTime]', True)
draft = items.GetFirst()

firms = [
    {"name": "Firma Adı 1", "email": "email1@domain.com"},
    # ... tüm firmalar
]

sent, failed = [], []

for i, firm in enumerate(firms, 1):
    try:
        kopya = draft.Copy()

        # To alıcılarını temizle, yeni ekle
        to_remove = [r for r in kopya.Recipients if r.Type == 1]
        for r in to_remove:
            r.Delete()

        yeni = kopya.Recipients.Add(firm["email"])
        yeni.Type = 1  # olTo
        kopya.Recipients.ResolveAll()
        kopya.Save()  # Taslaklar'da kalır; ASLA Send() kullanma

        sent.append(firm)
        print(f"[{i:>2}/{len(firms)}] TASLAK: {firm['name']} -> {firm['email']}")
        time.sleep(0.8)
    except Exception as e:
        failed.append(firm)
        print(f"[{i:>2}/{len(firms)}] HATA: {firm['name']} -> {e}")

print()
print(f"TAMAMLANDI: {len(sent)} taslak olusturuldu, {len(failed)} hata")
if failed:
    for f in failed:
        print(f"  HATALI: {f['name']} <{f['email']}>")
```

Script'i `C:/Users/tugrademirors/AppData/Local/Temp/draft_bulk.py` olarak kaydet, sonra çalıştır:

```bash
PYTHONUTF8=1 python "C:/Users/tugrademirors/AppData/Local/Temp/draft_bulk.py"
```

---

### Adım 4 — Sonucu raporla

Her firmayı `[N/X] TASLAK` veya `[N/X] HATA` olarak göster.
Sonunda özet: kaç taslak, kaç hatalı. Kullanıcıya taslakların Taslaklar klasöründe
olduğunu, kontrol edip kendisinin göndereceğini söyle. Orijinal taslak da orada kalır.

---

## TEKNİK NOTLAR

| Konu | Detay |
|------|-------|
| olDrafts klasör kodu | `16` |
| To recipient tipi | `1` (olTo), CC = `2`, BCC = `3` |
| Taslak kopyalama | `draft.Copy()` — ekler dahil her şey kopyalanır, orijinal bozulmaz |
| CreateItem(0) yasak | Elle kopyalamada ekler kaybolur — kullanma |
| Dosya kilitli | Excel açıkken `shutil.copy2()` ile temp'e kopyala, oradan oku |
| Encoding | `PYTHONUTF8=1` env var ile çalıştır |
| CC grupları | Outlook contact group isimleri olduğu gibi kalır, Outlook expand eder |
| Sarı renk RGB | `r > 200 and g > 200 and b < 100` — turuncu/yeşil için eşikleri ayarla |

---

## GÜVENLİK

- Orijinal taslağa **kesinlikle dokunma** — her zaman `draft.Copy()` kullan
- **Asla `Send()` çağırma** — sadece `Save()`; gönderen kullanıcıdır
- Taslakları oluşturmadan önce alıcı listesini ve taslak özetini (konu, CC, ekler) kullanıcıya göster
- **"Tamam" / "evet"** gibi açık onay olmadan taslak oluşturma
- Ek yoksa kullanıcıyı uyar — RFQ maillerinde ek olması beklenir

---

## ÖRNEK KULLANIM

**Senaryo A — Tüm listeye gönder:**
> "Şu Excel'deki ISG firmalarına taslak maili gönderir misin?"
1. Excel → sheet seç → firma + email listesi
2. Taslak doğrula (konu, CC, ekler) → onay al
3. draft.Copy() + Save() ile taslakları oluştur → raporla

**Senaryo B — Filtrelenmiş listeye gönder:**
> "Sarı işaretli firmalara gönder"
1. Excel → renk filtresi uygula → sadece sarı satırları al
2. Taslak doğrula → onay al
3. draft.Copy() + Save() ile taslakları oluştur → raporla

**Senaryo C — RFQ mail oluştur ve gönder:**
> "Bu RFQ dosyasını firmalara mail atsın"
1. Mail gövdesi kısa olmalı: "Ekli talebimize göre teklif verin"
2. RFQ dosyasını Outlook draft'a **ek olarak** ekle
3. Toplu taslak akışını uygula

---

## VAULT ENTEGRASYONU

**İlgili Topic:** `Topics/Satin-Alma-Otomasyonu.md`

Skill tamamlandıktan sonra session kaydet:

```bash
PYTHONUTF8=1 python ~/.claude/skills/session-memory/scripts/obsidian_writer.py save \
  --project "Satin-Alma-Otomasyonu" \
  --title "Toplu mail: <taslak konusu kısa>" \
  --summary "<N> firma için toplu mail taslağı oluşturuldu. Konu: <konu>. <M> başarılı, <K> hatalı." \
  --done "Excel okundu|Taslak doğrulandı|Toplu taslaklar oluşturuldu" \
  --tags "outlook,toplu-mail,satinalma"
```
