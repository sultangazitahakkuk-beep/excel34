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

## Ek kişiler (K.İNŞAAT)
- Aynı kayıtta birden fazla kişi varsa: ilk kişi ana satırda (ADI SOYARI + SİCİL), diğerleri formdaki **Ek kişiler** bölümünden eklenir.
- Ek kişiler e-tablodaki **KİŞİLER** sayfasına (KAYNAK, S.N., ADI SOYADI, SİCİL) yazılır; ilk kayıtta sayfa kendiliğinden açılır.
- Bağ: sayfa adı + **S.N.** Bu yüzden S.N. her kayıtta farklı olmalı (uygulama tekrarını engeller). Formdan S.N. değiştirilirse ek kişiler yeni numaraya taşınır.
- E-tabloda satır silip S.N. numaralarını elle yeniden dizersen bağlar kayar; numaraları elle değiştirirken KİŞİLER sayfasını da güncelle.
- Başka sayfalara da vermek için `sheets.py` içindeki `PEOPLE_SHEETS` kümesine sayfa adını yaz (küçük harf, Türkçe karakter yok: "k.insaat.").

## Borç, ödeme ve kalan (sicil üzerinden)
- İlk açılışta e-tabloda **BORÇLAR** (SİCİL, ADI SOYADI, BORÇ TÜRÜ, TARİH, K.NO./AÇIKLAMA, TUTAR) ve **ÖDEMELER** (SİCİL, ADI SOYADI, TARİH, MAKBUZ NO, AÇIKLAMA, TUTAR) sayfaları kendiliğinden açılır.
- Her borç ve her ödeme ayrı satırdır, **sicil** ile bağlanır. Kalan = o sicilin toplam borcu − toplam ödemesi (e-tabloya yazılmaz, uygulama hesaplar).
- Ana sayfada toplam borç / ödeme / kalan, sicil sorgulama kutusu ve kalan borcu en yüksek 10 sicil görünür. Sicil veya isme tıklayınca **sicil kartı** açılır (borçlar, ödemeler, kalan, + Borç ekle, + Ödeme ekle).
- Kayıtta sicil zorunlu ve tek olmalı; tutar sayı olmalı (8000 veya 8.000,50). Ad boşsa sicilden doldurulur.
- Tutarlar sayı olarak yazılır (yerel ayardan bağımsız). Okurken virgül ondalık, 3'lü nokta binlik kabul edilir; e-tablo yerel ayarı Türkiye olmalı.
- Eski sayfalardaki tutarlar (CEZA TU., TUTAR vb.) otomatik aktarılmaz; borç olarak BORÇLAR sayfasına girilir.
- Rapor sekmesinde "Kalan borç Excel" sicil bazında özet verir.

## TC kimlik no ve vergi no
- Sicilin yanında TC KİMLİK NO ve VERGİ NO tutulur. K.İNŞAAT'a (ve istediğin sayfalara) SİCİL sütununun yanına **TC KİMLİK NO** ve **VERGİ NO** sütunları eklenir; uygulama başlıktan tanır.
- Ek kişiler (KİŞİLER sayfası) için forma TC ve vergi no alanları eklendi. Eski 4 sütunlu KİŞİLER sayfasına başlıklar ilk kullanımda kendiliğinden eklenir.
- Üstteki arama kutusu ve ana sayfadaki sorgu kutusu sicil, isim, TC veya vergi no ile arar. Eşleşen kişinin sicil kartı (borç, ödeme, kalan) arama sonucunun en üstünde görünür.
- Kayıtta TC 11 haneli, vergi no 10 (şahıs için 11) haneli rakam olmalı; yanlışsa uyarır. Bir hücrede birden fazla numara virgülle ayrılabilir.

## SİCİLLER sayfası (kişi kayıt defteri)
- Google E-Tablo'da **SİCİLLER** sayfası kendiliğinden açılır: SİCİL, ADI SOYADI, TC KİMLİK NO, VERGİ NO.
- Ana sayfadaki **"SİCİLLER listesini kaçak inşaat kayıtlarından oluştur / güncelle"** düğmesi, K.İNŞAAT ve KİŞİLER'deki sicilleri (ad, TC, vergi no ile) bu sayfaya toplar. İstediğin kadar tekrar basılabilir: eksik sicilleri ekler, mevcut dolu bilgiyi ezmez.
- K.İNŞAAT'ta yeni kayıt eklenince / düzeltilince kişi (ve ek kişiler) SİCİLLER'e kendiliğinden eklenir, boş TC / vergi no alanları tamamlanır.
- SİCİLLER'de aynı sicil iki kez olamaz; TC 11, vergi no 10 haneli olmalı.
- Sicil kartında artık o sicile bağlı **kaçak inşaat kayıtları** (ana satır veya ek kişi olarak) da görünür; Düzelt linkiyle kayda gidilir.
- Borç / ödeme kaydında ad boşsa SİCİLLER'den doldurulur.

## Kişiler ↔ kaçak inşaat dosya numarası
- K.İNŞAAT formunda tek **Kişiler** bölümü var: her kişi için ad soyad, sicil, TC kimlik no, vergi no. Tek kişi de olsa, birden fazla kişi de olsa aynı yerden girilir.
- Kişiler **KİŞİLER** sayfasına dosya numarasıyla (S.N.) bağlanarak yazılır; ana satırdaki ADI SOYARI hücresi kişilerden otomatik doldurulur (alt alta).
- Eski kayıtlar düzeltilirken, KİŞİLER'de satırı yoksa mevcut ad forma hazır gelir; sicil ve TC eklenip kaydedilir.
- Sicili olan kişiler SİCİLLER sayfasına da eklenir. Sicil kartında o kişinin kaçak inşaat dosyası (ve borç/ödemesi) görünür.
- Dosya numarası (S.N.) her kayıtta farklı olmalı; kişisiz kayıt kaydedilmez.

## Görüntüle ve Geri
- Listelerde, aramada ve sicil kartında her kaydın yanında **Görüntüle · Düzelt** linkleri var.
- **Görüntüle**: kaydın bütün alanlarını okunur şekilde gösterir; kaçak inşaat dosyasında kişileri (sicil, TC, vergi no) ve her kişinin kalan borcunu da listeler. Sicile tıklayınca sicil kartı açılır.
- **← Geri** (görüntüle sayfasında) ve **Vazgeç / Kaydet** (düzelt sayfasında) seni geldiğin yere, aynı arama sonucu ya da aynı sayfaya döndürür; aramayı yeniden yapman gerekmez.
