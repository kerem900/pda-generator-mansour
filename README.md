# PDA Generator (web)

Telefondan da doldurulabilen, Excel + PDF ciktisi otomatik uretilen PDA
hazirlama uygulamasi. Windows'a, Excel'e ya da PowerShell'e ihtiyac yoktur --
her sey sunucuda (Linux) calisir.

## Icindekiler

- `app.py` - Flask web uygulamasi (form, giris, indirme)
- `pda_engine.py` - hesaplama motoru + Excel/PDF uretimi
- `tcmb_rates.py` - TCMB'den otomatik EUR/USD, USD/TRY kuru cekme
- `pda_tariff.json` - tarife (oranlar, secenekler) -- **asagidaki "Teyit
  edilmesi gerekenler" bolumunu mutlaka oku**
- `PDA_TEMPLATE.xlsx` - Excel ciktisinin taban sablonu
- `templates/`, `static/` - web arayuzu
- `Dockerfile` - deploy icin (LibreOffice dahil, PDF uretimi bunun icin gerekli)

## Yerelde deneme (bilgisayarinda)

```
pip install -r requirements.txt
export PDA_APP_PASSWORD=istedigin-sifre
python app.py
```

Sonra tarayicidan `http://localhost:8080` ac.

## Render.com'a deploy (onerilen, adim adim)

1. Bu klasordeki dosyalari bir GitHub reposuna yukle (private repo olabilir).
2. [render.com](https://render.com) uzerinde ucretsiz hesap ac, GitHub
   hesabini baglat.
3. "New +" -> "Web Service" -> reponu sec.
4. Render, `Dockerfile`'i otomatik algilar -- "Environment: Docker" secili
   gelmeli, degistirme.
5. "Environment Variables" kismina ekle:
   - `PDA_APP_PASSWORD` = uygulamaya girerken kullanilacak sifre
   - `PDA_SECRET_KEY` = rastgele uzun bir metin (oturum guvenligi icin)
6. Plan olarak en ucuz/free katmani secip "Create Web Service" de.
7. Ilk build 5-10 dakika surebilir (LibreOffice kurulumu nedeniyle). Bitince
   Render sana `https://xxxxx.onrender.com` gibi bir adres verir.
8. O adresi telefonunda Safari'de ac, sifreyi gir, ana ekrana kisayol
   eklersen normal bir uygulama gibi acilir (Paylas -> Ana Ekrana Ekle).

Not: Ucretsiz katmanlarda uygulama bir sure kullanilmayinca "uykuya
dalabilir" ve ilk istek birkac saniye gecikebilir -- bu normaldir.

## Railway.app'e deploy (alternatif)

1. [railway.app](https://railway.app) hesap ac, GitHub reponu bagla.
2. "Deploy from GitHub repo" -> reponu sec, Railway `Dockerfile`'i otomatik
   kullanir.
3. Ayni sekilde `PDA_APP_PASSWORD` ve `PDA_SECRET_KEY` degiskenlerini
   Variables sekmesinden ekle.
4. Deploy bitince "Settings -> Networking -> Generate Domain" ile herkese
   acik bir adres olustur.

## Onemli: Teyit edilmesi gereken tarife rakamlari

`pda_tariff.json` icindeki `_notes` alaninda detayli aciklama var. Ozetle:

**Gercek 22.07.2026 tarihli PDA ile dogrulanan (guvenilir):**
- Pilotaj formulu ve oranlar (107 / 600, %30 tanker) -- degismemis
- Tugboat escort: **10.000 USD** (eskiden 9.250)
- Sanitary dues: **NRT x 0.5025** (eskiden 0.43725)
- Transit light dues: **NRT x 0.67 + (NRT+800) x 1.407** (eskiden 0.583 / 1.2243)
- Chamber fee: 10 USD -- degismemis
- Attendance/Official fee: NRT dilim tablosu ayni; carpan **kat edilen bogaz
  sayisi** (Full transit = 2, tek bogaz = 1) -- eski programda full transit'te
  yanlislikla 4 kullaniliyordu, duzeltildi
- Yansitilan (charged) EUR tutari = Official Fee / 1.4, **en yakin 10 EUR'a
  asagi yuvarlanmis** -- otomatik uygulaniyor
- Ugrakli (port-call) fener/can kurtarma oranlari: **NRT/(NRT+800) x 0.143748**
  (eskiden 0.1502 tahminiydi, 12.08.2026'da teyit edildi)

**Teyit edilmedi, tahmini (LUTFEN KONTROL ET):**
- Overtime surcharge: %50 olarak birakildi, degismedigi varsayildi.

Bu rakamlari `pda_tariff.json` icinde `rates` altindan direkt duzenleyebilirsin,
kod degistirmene gerek yok. Degistirdikten sonra uygulamayi yeniden
baslatman (Render'da "Manual Deploy" ya da restart) yeterli.

## Eski programdan farklar / duzeltmeler

- Excel'deki logo/antet artik sayfaya doğrudan gomuluyor (Windows/Excel
  COM otomasyonuna gerek yok), hem Excel'de hem PDF'te ayni gorunuyor.
- PDF, LibreOffice ile sunucuda uretiliyor -- Windows/Excel kurulu olmasina
  gerek yok.
- Full transit attendance fee hesaplamasindaki 4x hatasi 2x olarak duzeltildi.
- Yansitilan EUR tutari otomatik olarak en yakin 10'a yuvarlaniyor (elle
  duzeltmene gerek kalmiyor, istersen "Official Fee EUR override" alanindan
  yine de elle girebilirsin).
- Python yolu sabit bir klasore bagli degil, normal bir web sunucusunda
  calisiyor.
