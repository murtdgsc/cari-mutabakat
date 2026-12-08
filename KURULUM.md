# Otomatik Cari Hesap Mutabakat Sistemi – Kurulum Rehberi

## Ne yapar?

1. Panelden Excel listenizi yüklersiniz (**Firma, Mail, Bakiye, Borç/Alacak, Tarih**).
2. Sistem her firmaya, Microsoft 365 mail adresinizden bakiyesini gösteren bir mail atar.
3. Firma maildeki butona tıklar, **Mutabıkız** ya da **Mutabık değiliz** seçer, adını soyadını yazar.
   İtiraz ederse kendi kayıtlarındaki bakiyeyi ve açıklamayı da girer.
4. Cevaplar panelde anında görünür. **Excel olarak indir** butonuyla istediğiniz an raporu alırsınız.
5. Otomatik olarak:
   - her cevapta size bildirim maili gider,
   - cevap vermeyen firmalara 7 gün sonra hatırlatma gider (en fazla 2 kez),
   - ay sonunda o ayın Excel raporu mailinize gelir,
   - gönderim günü geldiği halde o ay liste yüklemediyseniz size hatırlatma gelir.

Tüm bu süreler ve günler **Ayarlar** sayfasından değiştirilebilir.

---

## Adım 1 – Microsoft 365 bağlantısı (bir kerelik, ~10 dk)

Microsoft, kullanıcı adı ve şifreyle uygulamalardan mail göndermeyi (SMTP Basic Auth) Aralık 2026 sonundan itibaren
varsayılan olarak kapatıyor. Bu yüzden sistem Microsoft'un önerdiği **Graph API** yöntemiyle gönderir.
Bunun için Microsoft 365 **yönetici** hesabı gerekir. Yönetici siz değilseniz bu adımı BT sorumlunuza ya da
Microsoft 365'i aldığınız firmaya yaptırın.

1. https://entra.microsoft.com adresine yönetici hesabıyla girin.
2. **Uygulamalar → Uygulama kayıtları → Yeni kayıt**. Ad: `Cari Mutabakat`. Diğer ayarlara dokunmadan **Kaydet**.
3. Açılan sayfadan iki değeri not alın:
   - **Uygulama (istemci) kimliği** → `MS_CLIENT_ID`
   - **Dizin (kiracı) kimliği** → `MS_TENANT_ID`
4. Soldan **Sertifikalar ve gizli diziler → Yeni istemci gizli anahtarı** (süre: 24 ay).
   Oluşan **Değer** sütunundaki metni hemen kopyalayın → `MS_CLIENT_SECRET` (sonra bir daha gösterilmez).
5. Soldan **API izinleri → İzin ekle → Microsoft Graph → Uygulama izinleri** → `Mail.Send` işaretleyin → **İzin ekle**.
6. Aynı sayfada **"… için yönetici onayı ver"** butonuna basın. Durum yeşil tik olmalı.

> **Güvenlik için önerilir:** Bu izin varsayılan olarak tüm posta kutularından göndermeye yetki verir.
> BT sorumlunuz Exchange Online PowerShell ile izni sadece muhasebe posta kutusuyla sınırlayabilir:
> `New-ApplicationAccessPolicy -AppId <MS_CLIENT_ID> -PolicyScopeGroupId muhasebe@firmaniz.com -AccessRight RestrictAccess -Description "Mutabakat"`

`GONDEREN_EMAIL` olarak mailin çıkacağı gerçek bir posta kutusu yazın (örn. `muhasebe@firmaniz.com`).
Gönderilen mailler bu kutunun **Gönderilmiş Öğeler** klasöründe de görünür.

---

## Adım 2 – Web'e kurulum (Render.com, ~15 dk)

Firmaların linke her yerden girebilmesi için sistem 7/24 açık bir sunucuda çalışmalı.
En kolay yol Render.com. **Starter** plan ve 1 GB kalıcı disk gerekir (aylık yaklaşık 7–8 $, güncel fiyatı Render'da kontrol edin).
Ücretsiz plan uygun değildir: uyku moduna geçer, otomatik işler çalışmaz ve veriler silinir.

1. **GitHub** hesabı açın (yoksa) → sağ üstte **+ → New repository** → ad: `cari-mutabakat`, **Private** seçin → oluşturun.
   "uploading an existing file" linkine tıklayıp bu klasördeki **tüm dosyaları** (`.env` hariç) sürükleyip bırakın → **Commit**.
2. https://render.com → GitHub ile giriş → **New → Blueprint** → `cari-mutabakat` deposunu seçin.
3. Render sizden değerleri isteyecek:

   | Ayar | Ne yazılacak |
   |---|---|
   | `FIRMA_ADI` | Mailde görünecek firma adınız |
   | `PANEL_SIFRE` | Panele giriş şifreniz (güçlü bir şifre) |
   | `YONETICI_EMAIL` | Bildirim ve raporların geleceği adres |
   | `GONDEREN_EMAIL` | Mailin çıkacağı Microsoft 365 adresi |
   | `SITE_ADRESI` | Şimdilik boş bırakın, 5. adımda dolduracağız |
   | `MS_TENANT_ID`, `MS_CLIENT_ID`, `MS_CLIENT_SECRET` | 1. adımda not aldıklarınız |
   | `TEST_EMAIL` | **İlk denemede kendi mail adresiniz** |

4. **Apply** deyin. Birkaç dakika içinde `https://cari-mutabakat-xxxx.onrender.com` gibi bir adres oluşur.
5. Servisin **Environment** sekmesinde `SITE_ADRESI` değerine bu adresi yazın → **Save** (servis yeniden başlar).
6. Adresi açın, şifrenizle girin → **Ayarlar → Test maili gönder**. Mail geldiyse bağlantı tamam.

**Kendi alan adınızla** kullanmak isterseniz (örn. `mutabakat.firmaniz.com`): Render'da **Settings → Custom Domain**,
sonra `SITE_ADRESI`'ni bu adresle güncelleyin. Firmalar kendi alan adınızı gördüğünde linke daha çok güvenir.

---

## Adım 2 (alternatif) – Kendi Windows / IIS sunucunuza kurulum

Render yerine kendi sunucunuzu kullanabilirsiniz. Yapı şöyle:

```
Firma tarayıcısı ──HTTPS──▶ IIS (mutabakat.firmaniz.com) ──▶ 127.0.0.1:5000 (uygulama, arka planda sürekli çalışır)
```

Uygulama IIS'in içinde değil, sunucu açılınca kendiliğinden başlayan bir Windows görevi olarak çalışır.
Bunun nedeni, IIS'in boşta kalan uygulamaları kapatmasıdır: öyle olsaydı hatırlatmalar ve ay sonu raporu zamanında gitmezdi.

**Ön koşullar**
- Sunucu internetten erişilebilir olmalı ve 443 portu açık olmalı.
- Bir alan adı ya da alt alan adı sunucunun IP'sini göstermeli (örn. `mutabakat.firmaniz.com` için DNS'te A kaydı).
- IIS'e **URL Rewrite** ve **Application Request Routing (ARR)** modüllerini Microsoft'un sitesinden kurun.

### 1) Uygulamayı kurun
1. Sunucuya Python kurun (https://www.python.org, kurulumda **Install for all users** ve **Add python.exe to PATH** seçin).
2. Zip'i `C:\cari-mutabakat` klasörüne açın. Bu klasörü `inetpub` altına **koymayın**: `.env` dosyasında şifreler var.
3. PowerShell'i **yönetici olarak** açın:
   ```
   cd C:\cari-mutabakat
   powershell -ExecutionPolicy Bypass -File .\iis\kurulum.ps1
   ```
   İlk seferde `.env` açılır. Doldurun, şu satırları da ekleyin ve kaydedin:
   ```
   DINLEME_ADRESI=127.0.0.1
   SITE_ADRESI=https://mutabakat.firmaniz.com
   ```
   Sonra komutu tekrar çalıştırın. "Uygulama çalışıyor" yazısını görmelisiniz.
   Betik, sunucu açılınca uygulamayı başlatan ve çökerse 1 dakika içinde yeniden başlatan `CariMutabakat` adlı bir görev kurar.

### 2) IIS sitesini kurun
1. **IIS Yöneticisi** → sunucu adı → **Application Request Routing Cache** → sağda **Server Proxy Settings** → **Enable proxy** işaretleyin → **Apply**.
2. Sunucu adı → **URL Rewrite** → sağda **View Server Variables** → **Add** ile şu ikisini ekleyin:
   `HTTP_X_FORWARDED_FOR` ve `HTTP_X_FORWARDED_PROTO`.
   (Bu sayede onay veren firmaların gerçek IP adresi kaydedilir.)
3. Boş bir klasör oluşturun: `C:\inetpub\mutabakat`. İçine **sadece** `C:\cari-mutabakat\iis\web.config` dosyasını kopyalayın.
4. **Siteler → Web Sitesi Ekle**: Ad `Mutabakat`, fiziksel yol `C:\inetpub\mutabakat`, ana bilgisayar adı `mutabakat.firmaniz.com`, bağlama http/80.
5. **HTTPS sertifikası:** Ücretsiz Let's Encrypt sertifikası için **win-acme** (https://www.win-acme.com) programını indirip çalıştırın.
   Menüden IIS sitesini seçin; sertifikayı alır, 443 bağlamasını ekler ve süresi dolmadan kendisi yeniler.
   Firmanızın kendi SSL sertifikası varsa onu da kullanabilirsiniz.
6. Tarayıcıda `https://mutabakat.firmaniz.com` adresini açın, şifrenizle girin → **Ayarlar → Test maili gönder**.

### Güncelleme ve kontrol
- **Yeni sürüm:** Dosyaları `C:\cari-mutabakat` üzerine kopyalayın (`.env` ve `veri` klasörü korunur), sonra `.\iis\guncelle.ps1` çalıştırın.
- **Çalışıyor mu?** Görev Zamanlayıcı'da `CariMutabakat` görevinin durumu "Çalışıyor" olmalı.
- **Yedek:** Tüm veriler `C:\cari-mutabakat\veri\mutabakat.db` dosyasında. Bu klasörü sunucu yedeğinize ekleyin.
- **Saat dilimi:** Otomatik işler Türkiye saatiyle sabah 09:00'da çalışır; sunucunun saat diliminden etkilenmez.

---

## Adım 3 – İlk deneme (test modu)

`TEST_EMAIL` doluyken **tüm mailler firmalara değil size** gelir (konu satırında asıl alıcı yazar).

1. Panelde **Örnek Excel şablonu**'nu indirin, 2-3 satır doldurun.
2. **Liste Yükle → Hemen gönder**.
3. Gelen maillerdeki butona tıklayıp bir firmayı onaylayın, birine itiraz edin.
4. Panelde cevapları görün, **Excel olarak indir** ile raporu kontrol edin.

Her şey yolundaysa Render'da `TEST_EMAIL` değerini **silin** → sistem gerçek firmalara göndermeye hazır.

---

## Her ay yapacağınız tek iş

Muhasebe programınızdan cari listesini Excel olarak alın → panelde **Liste Yükle**:
- **Önce kontrol edeyim:** liste kaydedilir, kontrol edip "Gönder"e basarsınız.
- **Hemen gönder:** mailler hemen gider.
- **Belirli bir günde gönder:** seçtiğiniz gün sabah 09:00'da otomatik gider.

Gerisini sistem yapar: hatırlatmalar, bildirimler, ay sonu raporu.

### Excel biçimi

| Firma | Mail | Bakiye | Borç/Alacak | Tarih |
|---|---|---|---|---|
| Örnek Tekstil Ltd. | muhasebe@ornek.com | 125.000,50 | Borç | 30.11.2026 |
| Deneme Lojistik | a@deneme.com; b@deneme.com | 48.250,00 | Alacak | 30.11.2026 |

- **Bakiye / Borç/Alacak** sizin kayıtlarınıza göredir: *Borç* = firma size borçlu, *Alacak* = firmanın sizden alacağı var. `B` / `A` da olur.
- Bir firmaya birden çok adres yazmak için `;` ile ayırın.
- Başlıkların üstünde başka satırlar olabilir; sistem başlık satırını kendisi bulur.
- Maili boş ya da hatalı satırlar atlanır ve yükleme sonrası uyarı olarak listelenir.
- İsteğe bağlı ek sütunlar: `Vergi No`, `Döviz` (boşsa TL). Ayrı `Borç` ve `Alacak` tutar sütunları da tanınır.

---

## Bilgisayarda denemek isterseniz (Windows)

1. https://www.python.org adresinden Python'u kurun (kurulumda **"Add python.exe to PATH"** kutusunu işaretleyin).
2. Bu klasörde `baslat.bat`'a çift tıklayın. İlk seferde `.env` dosyası açılır; bilgileri doldurup kaydedin, tekrar çalıştırın.
3. Tarayıcıda http://localhost:5000 açılır.

Bilgisayarda çalışırken linkler sadece sizin bilgisayarınızda açılır; firmalar dışarıdan giremez.
Bu yüzden bilgisayarda yalnızca test modunda deneyin.

---

## Sık sorulanlar

**Firma linki kaybederse?** Panelde firmanın satırında **İşlem → Hatırlatma gönder**.
**Mail adresi yanlışsa?** **İşlem → Mail adresini düzelt**, sonra **Mail gönder**.
**Firma yanlış seçim yaptıysa?** **İşlem → Yanıtı sıfırla**; firma aynı linkten tekrar yanıt verir.
**Kanıt değeri:** Her yanıt; yanıtlayanın adı, unvanı, tarih/saat, IP adresi ve tarayıcı bilgisiyle saklanır ve Excel raporunda yer alır.
**Yedek:** Tüm veriler tek bir dosyadadır (`/data/mutabakat.db`). Render'da disk yedekleri otomatik alınır. Ayrıca aylık Excel raporları mailinizde arşiv olarak birikir.
**KVKK:** Sistem firma yetkililerinin ad-soyad ve IP bilgisini saklar. Mutabakat mailinin altına (`FIRMA_BILGI` alanına) aydınlatma metninizin linkini eklemeniz önerilir.
