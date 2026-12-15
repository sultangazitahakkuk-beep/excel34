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

## Kişiler ↔ kaçak inşaat dosya numarası
- K.İNŞAAT formunda tek **Kişiler** bölümü var: her kişi için ad soyad, sicil, TC kimlik no, vergi no. Tek kişi de olsa, birden fazla kişi de olsa aynı yerden girilir.
- Kişiler **KİŞİLER** sayfasına dosya numarasıyla (S.N.) bağlanarak yazılır; ana satırdaki ADI SOYARI hücresi kişilerden otomatik doldurulur (alt alta).
- Eski kayıtlar düzeltilirken, KİŞİLER'de satırı yoksa mevcut ad forma hazır gelir; sicil ve TC eklenip kaydedilir.
- Sicili olan kişiler SİCİLLER sayfasına da eklenir. Sicil kartında o kişinin kaçak inşaat dosyası (ve borç/ödemesi) görünür.
- Dosya numarası (S.N.) her kayıtta farklı olmalı; kişisiz kayıt kaydedilmez.

## İncele ve Geri
- Listelerde, aramada ve sicil kartında her kaydın yanında **İncele · Düzelt** linkleri var.
- **İncele**: kaydın bütün alanlarını okunur şekilde gösterir; kaçak inşaat dosyasında kişileri (sicil, TC, vergi no) ve her kişinin kalan borcunu da listeler. Sicile tıklayınca sicil kartı açılır.
- **← Geri** (görüntüle sayfasında) ve **Vazgeç / Kaydet** (düzelt sayfasında) seni geldiğin yere, aynı arama sonucu ya da aynı sayfaya döndürür; aramayı yeniden yapman gerekmez.

## Geri düğmesi ve SİCİLLER
- Ana sayfa dışındaki her menüde (liste, yeni kayıt, rapor, sicil sorgu, arama) üstte **← Geri** düğmesi var; geldiğin sayfaya döner.
- Ayrı SİCİLLER sayfasına gerek kalmadı: sicil, TC, vergi no ve dosya numarası bağı **KİŞİLER** sayfasında tutulur. Arama, sicil kartı ve borç/ödeme kayıtlarındaki ad doldurma KİŞİLER'den çalışır.
- Daha önce Drive'da oluşan **SİCİLLER** sekmesi artık kullanılmıyor; istersen silebilirsin (önce KİŞİLER'de bilgilerin durduğundan emin ol).

## Arama sonuçları kaçak inşaat dosyasına bağlı
- Aramada kişi (KİŞİLER), borç (BORÇLAR) ve ödeme (ÖDEMELER) eşleşmeleri ayrı bölümler olarak değil, ilgili **kaçak inşaat dosyasının** satırında görünür. Sicil, TC, vergi no veya isimle arasan da dosya çıkar.
- Dosya satırında iki ek sütun var: **KİŞİLER (SİCİL / TC)** ve **BORÇ / KALAN** (her kişinin borç, ödeme, kalan tutarı; sicil üzerinden hesaplanır). Aynı sütunlar sayfa listesinde de görünür.
- Dosyaya bağlanamayan kayıtlar (sicili hiçbir dosyada olmayan borç/ödeme) kaybolmaz; "dosyaya bağlı olmayan kayıtlar" başlığıyla altta listelenir.
- Her satırda **İncele · Düzelt** var. **İncele**: dosyanın tüm alanları, kişiler ve her kişi için borç / ödeme tabloları, kalan tutar, + Borç / + Ödeme düğmeleri. Borç ya da ödeme eklenince aynı İncele sayfasına dönülür.
- Borç veya ödeme satırının İncele sayfasında, bağlı kaçak inşaat dosyasına link vardır.

## Sürüm etiketi
Sayfanın en altında "sürüm vXX" yazar; Render yeni kodu aldı mı diye buradan anlaşılır.

## Haftalık e-posta raporu (otomatik + elle)
- **Rapor** sekmesinde "E-posta ile rapor" bölümü: haftalık alıcıları ekle/sil, istersen "Şimdi gönder" ile istediğin adrese ya da kayıtlı alıcılara hemen gönder.
- Alıcı listesi ve son gönderim durumu e-tabloda gizli **_AYARLAR** sayfasında tutulur.
- E-posta ekinde tüm sayfalar + "Kalan borç" özeti olan tek Excel gider; gövdede toplam borç/ödeme/kalan yazar.
- **Otomatik gönderim**: GitHub Actions her Pazartesi 08:00'de (Türkiye saati) `/cron/haftalik` adresini çağırır. Aynı gün ikinci çağrı 12 saat kuralıyla atlanır.

### Kurulum
1. **Gmail uygulama şifresi**: Google Hesabı → Güvenlik → 2 Adımlı Doğrulama (açık olmalı) → Uygulama şifreleri → "kacak-insaat" adıyla oluştur (16 haneli kod).
2. **Render ortam değişkenleri**: `SMTP_USER` (gönderen Gmail adresi), `SMTP_PASSWORD` (16 haneli kod), `CRON_TOKEN` (uzun rastgele bir yazı). İstersen `MAIL_FROM`, `SMTP_HOST`, `SMTP_PORT`.
3. **GitHub gizli anahtarları**: repo → Settings → Secrets and variables → Actions → New repository secret: `CRON_TOKEN` (Render'dakiyle aynı) ve `SITE_URL` (örn. https://kacak-insaat-web.onrender.com, sonunda / olmasın).
4. `.github/workflows/haftalik-rapor.yml` dosyası repoda olmalı. Actions sekmesinden **Run workflow** ile hemen denenebilir.

## Kişiler ve borç girişi
- K.İNŞAAT formundaki **Kişiler** bölümünde her kişi için ad soyad, sicil, TC ve vergi no **aynı satırda** yazılır; her kişinin üstünde koyu **"1. Kişi — AD SOYAD"** başlığı çıkar.
- Formun altındaki **Borç, ödeme ve iptal** bölümünden dosyaya borç, ödeme ve iptal satırları **doğrudan eklenir** ("+ Borç ekle", "+ Ödeme ekle", "+ İptal ekle"). Kişi, yukarıdaki sicili yazılı kişilerden seçilir; tarih bugün gelir; açıklama "Dosya <S.N.>" ile yazılır. Dosyanın geçmiş borç/ödeme/iptal kayıtları aynı bölümde listelenir (Düzelt ile ilgili sayfada değiştirilir). Hepsi kayıt sırasında BORÇLAR, ÖDEMELER, İPTALLER sayfalarına yazılır; gerekirse bu sayfalardan da takip edilir.
- İptalde tür seçilir (KISMİ / TAM); tamda tutar boş bırakılırsa kişinin tüm güncel borcu iptal edilir. İptal, kişinin güncel borcunu (aynı formda eklenen borç dahil) aşamaz.
- Borç, ödeme ve iptal **İncele** sayfasından da girilebilir (+ Borç, + Ödeme, İptal / Kısmi iptal). Yeni dosya kaydedilince doğrudan İncele sayfası açılır.
- Dosyanın borcu sistemde varsa **CEZA TUTARI** kilitlidir ve dosya toplamından (borç − iptal) otomatik yazılır; borcu yoksa elle yazılabilir.
- Dosya numarası (S.N.) değişirse BORÇLAR ve İPTALLER'deki "Dosya ..." açıklamaları da yeni numaraya güncellenir.

## TC / vergi no mali sayfalarda
- BORÇLAR, ÖDEMELER ve İPTALLER sayfalarının sonuna **TC KİMLİK NO** ve **VERGİ NO** sütunları eklenir (var olan sayfalara ilk açılışta başlıklar kendiliğinden eklenir). Yeni kayıtlarda sicilden otomatik dolar; eski satırlar **Ceza tutarı ve ödeme durumlarını yeniden hesapla** ile doldurulur. TC ile arama bu sayfalardaki kayıtları da bulur.

## Hız (v13)
- Veriler artık Google'dan **tek istekle** (tüm sayfalar birlikte) okunur; eskiden her sayfa için ayrı istek vardı.
- Önbellek süresi (varsayılan 60 sn) dolunca sayfa beklemez: eski veri hemen gösterilir, yenisi arka planda okunur. Kayıt ekleme/düzeltme sonrası ilgili sayfa hemen güncel okunur. Drive'da elle yapılan değişiklik en geç ~1 dk içinde yansır (⟳ ile anında).
- KİŞİLER, borç ve kalan hesapları sayfa başına yeniden yapılmaz, veri değişene kadar hazır tutulur.
- İşlem günlüğü (_LOG) arka planda yazılır; kaydet düğmesi bunu beklemez.
- Sayfanın altında sunucu süresi yazar (örn. "sürüm v13 · 0.04 sn"). Yavaşlık olursa bu sayıya bakılır.
- `/saglik` adresi giriş istemez, verileri arka planda ısıtır. Render ücretsiz planda uyku sorunu için bu adrese her 10 dakikada bir istek attıran dış bir servis (örn. cron-job.org) kullanılabilir.

## Gizli sayfalar
- `sheets.py` içindeki `HIDDEN_SHEETS` listesindeki sayfalar (şu an: SİCİLLER) Drive'da dursa bile uygulamada menüde, aramada, sicil sorguda ve Excel raporunda görünmez. Başında `_` olan sayfalar (_LOG, _AYARLAR) de gizlidir.

## CEZA TUTARI, ÖDEME DURUMU ve İptal
- **CEZA TUTARI** = dosya toplamı: dosyadaki kişilerin (borç − iptal) toplamı. Ödeme girildikçe **düşmez**, iptalde düşer. Ödenen ve kalan İncele sayfasındaki "Dosya toplamı" kartında, listedeki BORÇ / KALAN sütununda görünür.
- **ÖDEME DURUMU** (yalnızca borcu sistemde olan dosyalarda): kalan borç sıfırlanınca **TAHSİL**, tam iptalde **İPTAL**, yeniden kalan çıkarsa boşalır. Elle yazılmış başka durumlara (TERKİN vb.) dokunulmaz. Bir kişinin fazla ödemesi başkasının kalanını kapatmaz.
- Borç, ödeme, iptal ya da dosya kaydedilince kendiliğinden çalışır. Drive'da elle değişiklik yaptıysan ya da eski kayıtların güncellenmesini istiyorsan Rapor sekmesindeki **Ceza tutarı ve ödeme durumlarını yeniden hesapla** düğmesine bas; haftalık rapordan önce de otomatik çalışır.

### İptal
- **İPTALLER** sayfası kendiliğinden açılır: SİCİL, ADI SOYADI, TARİH, İPTAL TÜRÜ, K.NO./AÇIKLAMA, TUTAR. Hesap: **kalan = borç − iptal − ödeme** (sicil bazında).
- Kaçak inşaat dosyasının **İncele** sayfasındaki **İptal / Kısmi iptal** düğmesi iptal sayfasını açar:
  - **Kısmi iptal**: kişi başına iptal tutarı yazılır (güncel borcu aşamaz); borç o kadar düşer.
  - **Tam iptal**: dosyadaki herkesin güncel borcu sıfırlanır; CEZA TUTARI 0, ÖDEME DURUMU İPTAL olur.
  - Tarih ve karar/evrak no yazılabilir. Satırlar "Dosya <S.N.> · açıklama" ile İPTALLER'e yazılır.
- Hatalı iptal, İncele ya da sicil kartındaki iptal tablosundan **Geri al** ile geri alınır (satır boşaltılır, hesaplar yenilenir).
- Ana sayfa, sicil kartı, arama ve Excel raporlarında iptal ayrı gösterilir.

## Menü düzeni
- Üstte tek satır: **Takip**, **Ana sayfa**, **Rapor**, geniş **genel arama**, ⟳ ve kullanıcı/Çıkış. Hepsi aynı yükseklikte.
- Altında sayfa menüsü: önce çerçeveli **kaçak inşaat grubu** sırasıyla **K.İNŞAAT., KİŞİLER, BORÇLAR, ÖDEMELER, İPTALLER**, yanında diğer sayfalar. Bütün düğmeler aynı boyuttadır; K.İNŞAAT. yalnızca renkli. Açık sayfa çerçeveyle vurgulanır.
- Sayfa ekranın tamamını kullanır; yazılar ve düğmeler daha büyüktür (okunaklı). Menü ekrana sığmayınca alt satıra sarar.
- Menünün altında dolu mavi **← Geri** düğmesi (ana sayfa hariç).
- Ana sayfada yalnızca **Kaçak inşaat borç ve ödeme özeti** kartları, sorgu kutusu ve + Borç / + Ödeme düğmeleri vardır (kalan borç Excel'i ve en yüksek 10 sicil listesi Rapor sekmesine bırakıldı).
- Düzelt formunda **İPTAL TÜRÜ** sabit seçim kutusudur; tam iptalde tutar sicilin güncel borcuna eşit olmalıdır.

## Rapor Excel'leri
- **Tüm sayfalar** tek Excel (sekmeler) ve her sayfa ayrı.
- **Kalan borç** (sicil bazlı), **Ödemeler** ve **İptaller**: hem **sicil bazlı** (her sicil için adet, toplam, son tarih; TC/vergi no ile) hem **toplu** (tüm satırlar, altta toplam).
