---
name: outlook-toplu-mail
description: Use when sending the same Outlook draft email to multiple recipients listed in an Excel file. Triggers when user asks to send an RFQ, inquiry, or any draft to a supplier/company list in an Excel table.
---

# Outlook Toplu Mail Gönderimi

Outlook'ta hazır bir taslağı, Excel'deki firma listesindeki her adrese ayrı ayrı gönderir.
Orijinal taslağa dokunulmaz; Subject, gövde, CC, ekler birebir korunur, sadece To değişir.

---

## AKIŞ — 4 ADIM

### Adım 1 — Excel'i oku (Python)

**ÖNEMLİ:** Aynı Excel dosyasının farklı sheet'leri farklı firma listeleri içerebilir.
`wb.active` dosyanın en son kaydedildiğindeki sheet'i döndürür — o anda Excel'de hangi
sheet'in seçili olduğunu yansıtmaz. Bu yüzden sheet'i kullanıcıyla doğrula.

```python
import openpyxl, sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
wb = openpyxl.load_workbook("EXCEL_YOLU")

# Tüm sheet'leri ve aktif sheet'i göster
print("Mevcut sheet'ler:", wb.sheetnames)
print("Aktif sheet (son kayıt):", wb.active.title)
```

Çıktıyı kullanıcıya göster ve **hangi sheet'i kullanmasını istediğini sor:**

> "Excel'de şu sheet'ler var: [...]. Hangi sheet'teki listeyi kullanayım?"

Kullanıcı onayladıktan sonra o sheet'i yükle:

```python
ws = wb["KULLANICI_SHEET_ADI"]   # wb.active değil — kullanıcının seçtiği
for row in ws.iter_rows(values_only=True):
    print(row)
```

- Hangi sütunda e-posta adresi olduğunu tespit et (genellikle header'da "E-Mail" geçer)
- Firma adı ve e-posta adreslerini listele, kullanıcıya göster

### Adım 2 — Taslağı doğrula

Göndermeden önce taslağın içeriğini kullanıcıya yaz:

```
KONU: ...
CC: ...
EK SAYISI: ...
GÖVDE (ilk ~500 karakter): ...
```

Kullanıcı "tamam gönder" deyene kadar bekle.

### Adım 3 — PowerShell script'i yaz ve çalıştır

Script'i `C:/Users/tugrademirors/AppData/Local/Temp/send_bulk.ps1` olarak yaz, sonra çalıştır:

```powershell
$outlook = New-Object -ComObject Outlook.Application
$ns = $outlook.GetNamespace('MAPI')
$drafts = $ns.GetDefaultFolder(16)   # 16 = olDrafts

# Taslağı bul (konu keyword'e göre)
$draft = $null
foreach ($item in $drafts.Items) {
    if ($item.Subject -like '*KEYWORD*') {
        $draft = $item
        break
    }
}

if ($draft -eq $null) { Write-Output "HATA: Taslak bulunamadi!"; exit 1 }

$firmalar = @(
    @{No=1; Ad="Firma Adı"; Email="email@domain.com"},
    # ... tüm firmalar
)

$basarili = 0; $basarisiz = 0

foreach ($firma in $firmalar) {
    try {
        $kopya = $draft.Copy()

        # Mevcut To alıcılarını temizle
        $kaldir = @()
        foreach ($r in $kopya.Recipients) {
            if ($r.Type -eq 1) { $kaldir += $r }   # 1 = olTo
        }
        foreach ($r in $kaldir) { $r.Delete() }

        # Yeni alıcı ekle
        $yeni = $kopya.Recipients.Add($firma.Email)
        $yeni.Type = 1
        $kopya.Recipients.ResolveAll() | Out-Null
        $kopya.Send()

        Write-Output ("[" + $firma.No + "/" + $firmalar.Count + "] GONDERILDI: " + $firma.Ad + " <" + $firma.Email + ">")
        $basarili++
        Start-Sleep -Milliseconds 800   # Outlook'u yormamak için
    }
    catch {
        Write-Output ("[" + $firma.No + "] HATA: " + $firma.Ad + " - " + $_.Exception.Message)
        $basarisiz++
    }
}

Write-Output ""
Write-Output ("TAMAMLANDI: " + $basarili + " basarili, " + $basarisiz + " basarisiz")
```

Çalıştırma komutu:
```bash
powershell -NoProfile -ExecutionPolicy Bypass -File "C:/Users/tugrademirors/AppData/Local/Temp/send_bulk.ps1" 2>&1
```

### Adım 4 — Sonucu raporla

Her firmayı `[N/16] GÖNDERİLDİ` veya `[N/16] HATA` olarak göster.
Sonunda özet yaz: kaç başarılı, kaç hatalı.

---

## TEKNİK NOTLAR

| Konu | Detay |
|------|-------|
| olDrafts klasör kodu | `16` |
| To recipient tipi | `1` (olTo), CC = `2`, BCC = `3` |
| Outlook COM | `New-Object -ComObject Outlook.Application` |
| PS değişken kaybı | Dollar sign'lar Bash'den geçerken kaybolur → Script'i Write ile dosyaya yaz, `powershell -File` ile çalıştır |
| Encoding sorunu | Python print için `sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')` |
| Taslak kopyalama | `$draft.Copy()` — orijinal taslak bozulmaz |
| CC grupları | Outlook contact group isimleri (örn. "volkswagen cc") olduğu gibi kalır, Outlook expand eder |

---

## GÜVENLİK

- Orijinal taslağa **kesinlikle dokunma** — her zaman `.Copy()` kullan
- Göndermeden önce taslak içeriğini ve alıcı listesini kullanıcıya göster, onay al
- "Gönder" / "tamam" / "evet" gibi açık onay olmadan gönderme

---

## ÖRNEK KULLANIM

Kullanıcı: *"Şu Excel'deki firmalara taslak maili gönderir misin?"*

1. Excel'i oku → firma + e-posta listesini çıkar
2. Outlook taslağını bul → konu, CC, ek sayısını kullanıcıya yaz
3. Onay al → "Tamam gönder" bekle
4. PowerShell script'i yaz → çalıştır → sonucu raporla
