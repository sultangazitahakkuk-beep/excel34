# Kaçak İnşaat Takip — Web (Flask + Google E-Tablolar + Render)

Giriş, arama (tüm sayfalarda / tek sayfada), yeni kayıt, kayıt düzeltme ve işlem günlüğü (`_LOG` sayfası).
Veriler Google Drive'daki e-tabloda durur; uygulama oradan okur, oraya yazar.

## 1) Excel'i Google E-Tablo yap
1. EXCEL_34_1.xlsx dosyasını Drive'a yükle → sağ tık → Google E-Tablolar ile aç → **Dosya > Google E-Tablolar olarak kaydet**.
2. **Dosya > Ayarlar**: Yerel ayar = **Türkiye** (ondalık virgül için).
3. `GOP ÖDEME` sayfasında ~1 milyon boş satır var; bu satırları sil (Google 10 milyon hücre sınırı koyar).
4. Adres çubuğundaki `.../d/BURASI/edit` kısmı = **SHEET_ID**.

## 2) Google servis hesabı
1. console.cloud.google.com → proje oluştur → **Google Sheets API**'yi etkinleştir.
2. IAM ve Yönetim → Hizmet Hesapları → oluştur → Anahtarlar → **JSON anahtar** indir.
3. E-tabloyu, JSON içindeki `client_email` adresiyle **Düzenleyici** olarak paylaş.

## 3) GitHub (özel/private repo!)
```
git init
git add .
git commit -m "ilk sürüm"
git branch -M main
git remote add origin https://github.com/KULLANICI/kacak-insaat-web.git
git push -u origin main
```
JSON anahtarı ve şifreleri ASLA repoya koyma (.gitignore engeller).

## 4) Render
New + → **Blueprint** (render.yaml'ı okur) veya Web Service:
- Build: `pip install -r requirements.txt`
- Start: `gunicorn app:app --workers 1 --threads 4 --timeout 120`
- Ortam değişkenleri: `SHEET_ID`, `GOOGLE_CREDENTIALS_JSON` (JSON dosyasının tüm içeriği), `APP_USERS` (`ad:sifre,ad2:sifre2`), `SECRET_KEY`.

## Yerel deneme
```
pip install -r requirements.txt
set SHEET_ID=...  &  set APP_USERS=hakik:1234  &  set GOOGLE_CREDENTIALS_JSON=...   (Windows)
python -m flask --app app run
```

## Notlar
- Başlık satırları `sheets.py` içindeki `HEADER_ROW` sözlüğünde (örn. ARAÇ HACİZ = 3. satır). Sayfa yapısı değişirse oradan ayarla.
- Veri 60 sn önbelleğe alınır (CACHE_TTL); ⟳ düğmesi hemen yeniler. E-tabloyu elle de düzenleyebilirsin.
- Düzeltirken başkası aynı satırı değiştirdiyse uygulama uyarır, ezmez.
- TC/vergi no ve başı 0 olan sayılar metin olarak kaydedilir.
- Render ücretsiz planda 15 dk işlem olmazsa uyur, ilk açılış ~30 sn sürer.
