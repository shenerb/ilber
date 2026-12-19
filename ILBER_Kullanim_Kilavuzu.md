# ILBERTech Platform v2.1 — Resmî Kullanım Kılavuzu (Araştırmacı ve Kullanıcı Rehberi)

**Sürüm:** v2.1 (MIC · DOC · GLOBE · FIELD)  
**Çalışma İlkesi:** %100 Çevrimdışı (Offline) Yerel Yapay Zekâ ve Kural Tabanlı Nitel Analiz

---

## 1. Giriş ve Genel Mimari

**ILBERTech Platform v2.1**, ses ve video kayıtlarını deşifre eden, belgeleri formatını bozmadan çeviren, videolara çok dilli altyazı üreten ve özellikle nitel araştırmacılar için uçtan uca **FIELD** çalışma ortamı sunan masaüstü bir yazılımdır.

### 1.1 Veri Gizliliği ve %100 Çevrimdışı Çalışma
* Tüm ses çözümleme (`faster-whisper`), konuşmacı ayrıştırma, nöral çeviri (`Opus-MT`, `M2M100`) ve yerel dil modeli (`Qwen2.5-3B-Instruct`) işlemleri doğrudan kullanıcının kendi bilgisayarında çalışır.
* Görüşme kayıtları, transkriptler, katılımcı profilleri ve etik anahtar (`.ilberkey`) dosyaları hiçbir dış sunucuya yüklenmez.
* Tüm proje ve çıktı dosyaları kullanıcının belgeler klasöründe saklanır:  
  `Belgeler\ILBER_Workspace\` (`Uploads`, `Transcripts`, `Subtitles`, `Reports`, `Projects`)

### 1.2 Arayüz Dilleri, Temalar ve Sol Menü
Sol kenar çubuğunda yer alan bölümler:
* **Ana Sayfa:** 4 ana modüle (`MIC`, `DOC`, `GLOBE`, `FIELD`) hızlı erişim kartları.
* **Projelerim:** `MIC`, `DOC`, `GLOBE` ve `FIELD` altındaki tüm proje klasörlerini arama, yeniden adlandırma, klasör açma ve `.zip` olarak FIELD projesi içe aktarma.
* **Geçmiş:** Oluşturulan projelerin ve dosyaların kronolojik zaman çizelgesi.
* **Ayarlar:** Altyazı tercihleri (Yazı boyutu, Ekran konumu, Stil: `Classic White` / `Yellow Outlined` / `Black Box`), varsayılan çeviri dili ve çalışma alanı veri yönetimi (`Çalışma Alanı Verilerini Temizle`).
* **Dil Seçimi:** Türkçe (`🇹🇷 Türkçe`), İngilizce (`🇬🇧 English`) ve Almanca (`🇩🇪 Deutsch`). Seçilen dil hem ekran arayüzünü hem de dışa aktarılan Word/Excel raporlarını belirler.
* **Tema Seçimi:** `1 · Executive Slate`, `3 · Swiss Minimal`, `4 · Nordic Emerald`, `5 · Royal Gold LEX`, `6 · Warm Sand`.
* **Tercih Kalıcılığı:** En son seçilen dil, tema ve ayarlar `Belgeler\ILBER_Workspace\user_ui_prefs.json` dosyasına otomatik kaydedilir; program yeniden açıldığında son tercihlerle başlar.

---

## 2. Ana Modüller (MIC · DOC · GLOBE)

### 2.1 MIC — Ses Kaydı & Canlı Mikrofon
* Bilgisayar mikrofonundan doğrudan ses kaydı alır, yerel Whisper motoru ile metne dönüştürür ve proje klasörüne kaydeder.

### 2.2 DOC — Format Koruyucu Belge Çevirisi
* **Desteklenen Formatlar:** `.docx`, `.pptx`, `.xlsx`, `.txt`.
* **Terim Sözlüğü (İsteğe Bağlı):** `.xlsx`, `.csv`, `.txt`, `.tsv` veya `.docx` biçimindeki terim sözlükleri eklenerek alan terimlerinin tutarlı çevrilmesi sağlanır.
* **Çeviri Motoru Yönlendirmesi:**
  * İngilizce ↔ Türkçe çiftlerinde özel çeviri modeli (**Opus-MT**) kullanılır.
  * Arapça (`ar`), Rusça (`ru`), Çince (`zh`), Japonca (`ja`) ve Korece (`ko`) gibi Latin dışı dillerde halüsinasyonu önlemek için doğrudan nöral çeviri modeli (**M2M100**) kullanılır.
  * Diğer dillerde bağlamsal çeviri ve ardından kullanıcı onaylı **Kontrol & Düzenleme Ekranı** sunulur.
* **Çıktı:** Proje klasörüne `<BelgeAdı>_EDU_Ceviri_<DIL>.<uzantı>` adıyla kaydedilir.

### 2.3 GLOBE — Video Deşifre ve Altyazı Stüdyosu
* **Desteklenen Formatlar:** `.mp3`, `.wav`, `.m4a`, `.ogg`, `.flac`, `.mp4`, `.mov`, `.mkv`, `.webm`.
* Videoları deşifre eder, hedef dile çevirir, `.srt` / `.vtt` ve Ayarlar'daki stile göre gömülü altyazılı çıktı üretir.

---

## 3. FIELD · Araştırmacı Araç Kutusu (Detaylı Rehber)

**FIELD**, nitel araştırma verilerinin toplanmasından tez/makale bulgularına kadar tüm süreci tek bir proje klasöründe yönetir.

### 3.1 Proje ve Analiz Türü Seçimi
Üst çubukta iki temel seçim bulunur:
1. **Proje:** Mevcut bir projeyi seçin veya `+ Yeni Proje` ile yeni bir proje klasörü oluşturun. Aynı proje seçiliyken yüklenen tüm görüşmeler aynı veri tabanında birleşir.
2. **Analiz Türü:**
   * **Betimsel (Dedüktif):** Araştırmacının önceden belirlediği **Ana Tema – Alt Tema** çerçevesine göre satırların etiketlendiği yapı.
   * **İçeriksel (Tümevarım):** Araştırmacının önce satırlara serbest **kodlar** verdiği, ardından **Kod Atölyesi**'nde kodlardan kategori ve temalar kurduğu tümevarımsal yapı (`Kod → Kategori → Tema`).
   * *Mod Değişikliği Kuralı:* Mod değiştirildiğinde mevcut etiketler silinmez; her iki mod kendi veri yapısını korur.

---

### 3.2 Sekme 1: `1. Görüşmeler & Kuyruk`

#### A) Ses / Video Görüşmesi Ekleme
1. **Dosya(lar) Seç** düğmesiyle bir veya birden fazla ses/video dosyası (`.mp3`, `.wav`, `.m4a`, `.ogg`, `.flac`, `.mp4`, `.mov`, `.mkv`, `.webm`) seçin.
2. Form alanlarını doldurun:
   * **Tarih**, **Yer**, **Katılımcı Kodu** (`K01`, `K02`…), **Görüşmeci**, **Konuşmacı Sayısı**, **Etik Onam** (`Onam Alındı`, `Sözlü Onam`, `Bekliyor`), **Bağlam / Gözlem Notu**.
   * **Model:** `Hassas (large-v3-turbo)` (önerilen) veya `Hızlı (medium)`.
   * **Duraksama (.):** Konuşma içi duraksamaları işaretler.
   * **Deşifreyi Başka Dile Çevir:** İsteğe bağlı çeviri (etik kurul onayı uyarısı çıkar).
   * **Kuyrukta Sıradaki Dosyaya Otomatik Geç:** Toplu dosyalarda otomatik veya dosya sonu onaylı ilerleme.
3. **İşlemi Başlat**'a basın. İşlem sonunda her görüşme için Birebir Word, Okunabilir Word ve proje kaydı oluşur.

#### B) Hazır Word / TXT Dökümü Ekleme
* **Proje Görüşmeleri** başlığının sağındaki **Hazır Word/TXT Döküm Ekle** (`Import Word/TXT`) düğmesiyle başka bir araçta yazılmış `.docx` veya `.txt` dökümleri projeye aktarabilirsiniz.
* İsteğe bağlı olarak ilgili ses/video dosyasını da bağlayabilir ve katılımcı kodunu (`K01` vb.) girebilirsiniz.
* Aktarılan dosya doğrudan `2. Deşifre Stüdyosu`'nda kodlamaya hazır hâle gelir.

#### C) Proje Görüşmeleri Listesi İşlemleri
Her görüşme satırında **Stüdyoda Aç**, **Word**, **Klasör** ve **Sil** düğmeleri yer alır.

---

### 3.3 Sekme 2: `2. Deşifre Stüdyosu`

#### A) Betimsel (Dedüktif) Modda Kodlama
* Sağ kutuda **Ana tema** (açılır liste) ve **Alt tema** (serbest yazım + öneri), **⭐ Quote** (doğrudan alıntı işareti) ve **Note** (satır saha notu) alanları bulunur.

#### B) İçeriksel (Tümevarım) Modda Kodlama
* Sağ kutuda yalnızca **Kodlar**, **⭐ Quote** ve **Note** alanları yer alır:
  * **Çoklu Kod Girişi:** Bir satıra birden fazla kod girilebilir. `Enter` veya virgül (`,`) ile etiket tamamlanır; her etiketin üzerindeki `×` ile silinir.
  * **Kural Tabanlı Otomatik Tamamlama:** Yazmaya başlandığında projedeki mevcut kodlar kullanım sayılarıyla listelenir (Türkçe karakterlere duyarlı, büyük/küçük harf duyarsız). Kod kitabında tanımı varsa ipucu olarak görünür. Mevcut bir koda çok benzeyen bir kod yazıldığında *"Bunu mu demek istediniz?"* uyarısı çıkar.
  * **Salt Okunur Kategori › Tema Etiketi:** Kod, Kod Atölyesi'nde bir kategori ve temaya bağlandığında kodun altında gri etiket olarak görünür; tıklandığında Kod Atölyesi'nde ilgili kod açılır.
* **Toplu Kodlama:** Satırların solundaki seçim kutularıyla (`Shift` ile aralık, `Ctrl/Cmd` ile tekli) birden fazla satır seçilip tek seferde kod eklenebilir veya silinebilir.
* **Ardışık Satır Birleştirme:** Aynı konuşmacıya ait ardışık satırlara aynı kod verildiğinde analiz ekranlarında tek bir alıntı/blok olarak birleştirilir ve ilk satırın zaman damgası kullanılır.
* **Konuşmacı Rolü:** Görüşmeci olarak işaretlenen konuşmacının satırları analiz sayımlarına varsayılan olarak katılmaz; kodlanırsa ayrı işaretlenir.

#### C) Ortak Stüdyo Kontrolleri
* **▶ Zaman Düğmesi:** İlgili ses dilimini doğrudan çalar/duraklatır.
* **Dosya Genel Saha Notu:** Görüşmenin bütününe ait saha gözlemleri.
* **Kaydet & Word Güncelle** ve **Kontrol Edildi Onayla:** Değişiklikleri proje dosyasına ve Word çıktısına yansıtır.

---

### 3.4 Sekmeler 3–6 (Alıntılar, Katılımcı Profilleri, Arama & Raporlar, Etik Anahtar)
* **3. Alıntılar:** Tüm projede `Quote` işaretlenmiş satırların tema/kod ve katılımcıya göre listelenmesi ve `Alintilar_Quotes.docx` dışa aktarımı.
* **4. Katılımcı Profilleri:** `K01`, `K02`… katılımcıları için dinamik profil alanları (`Yaş`, `Cinsiyet`, `Eğitim`, `Manuel Profil Notu` vb.) ekleme/düzenleme. **Not:** `Manuel Profil Notu` alanı **Matris › Vaka Özeti (Sütun Özeti)** ile çift yönlü senkronizedir.
* **5. Arama & Raporlar:** Tüm görüşmelerde anahtar kelime arama, **Yöntem Özeti** (`Yontem_Ozeti.docx`) ve toplu rapor üretimi.
* **6. Etik Anahtar:** Kişi/kurum adlarını kodlarla değiştirerek anonimleştirme ve şifreli `.ilberkey` eşleştirme anahtarı saklama.

---

## 4. Sekme 7: `7. AI Nitel Analiz (AQDA)`

### 4.1 Betimsel (Dedüktif) Mod Alt Sekmeleri
1. **1- Betimsel Özet (`_Descriptive_Summary.docx`):** Özet satırı (kodlanan katılımcı, ana tema, alt tema, toplam alıntı) + önce katılımcı, sonra blok sayısına göre sıralı tablo.
2. **2- Tutarlılık Denetimi (`_Consistency_Audit.docx`):** Ana/alt temalarda yazım farkları, farklı ana temalarda aynı alt tema uyarısı ve bilgi notları.
3. **3- Tema Hiyerarşisi (`_Theme_Hierarchy.docx`):** Alıntısız tema ağacı, alıntı ön izleme ve açılır listeden Taşı/Birleştir.
4. **4- Alt Tema Matrisi (`_Subtheme_Matrix.docx` / `_Ozet_Matrisi.docx`):** Katılımcı × alt tema matrisi ve **Matris Özet Alanları** (Bkz. Bölüm 4.3).
5. **5- Bulgular İskeleti (`_Findings_Skeleton.docx`):** Tema ve alt tema başlıkları, satır özetleri ve alıntılar.

---

### 4.2 İçeriksel (Tümevarım) Mod Alt Sekmeleri
İçeriksel analizde **yapay zekâ hiçbir karar vermez**; tüm yapı araştırmacının Studio'daki kodlamasından kural tabanlı olarak kurulur.

1. **1- Kod Atölyesi (`_Kod_Atolyesi.docx`):**
   * Tüm kodları kullanım ve katılımcı sayılarıyla listeler.
   * **Sürükle-Bırak & Birleştirme:** Kodları kategorilere sürükleyip bırakabilir, birden fazla kodu seçip birleştirebilirsiniz.
   * **Silme (`×`):** Kullanılmayan veya yanlış oluşturulan kod, kategori ve temalar `×` düğmesiyle silinebilir (kategori silinince kodlar `Gruplanmamış Kodlar`a, tema silinince kategoriler `Temasız Kategoriler`e taşınır).
   * **AI Önerileri Paneli (İsteğe Bağlı):** `Öneri al` düğmesine basılmadıkça çalışmaz; hiçbir öneri araştırmacı onayı olmadan uygulanmaz.

2. **2- Kod Kitabı (`_Codebook.docx`):**
   * Her kod için **Tanım (zorunlu)**, **Dahil Etme Kuralı**, **Hariç Tutma Kuralı**, **Not** ve kodun kendi satırlarından en fazla **2 Örnek Alıntı** seçilir.
   * **Taslak Öner (`Suggest Draft`):** Yalnızca o kodun kendi satırlarını kullanır. Satır toplamı 15 kelimenin altındaysa veya tamamı soru cümlesiyse öneri üretmez. Satırlarda olmayan dış bilgi/kavram saptanırsa ya da dahil etme/hariç tutma kuralları çelişirse öneri reddedilir. Araştırmacı `Kaydet`e basmadan hiçbir öneri işlenmez.

3. **3- Consistency Audit (`_Consistency_Audit.docx`):**
   * Tamamen kural tabanlı 6 bölüm: (1) Benzer yazımlar, (2) Aynı ad farklı seviyede, (3) Şüpheli kodlar, (4) Eksik alanlar ve kullanılmayan kodlar (bilgi notu), (5) Kod kitabı eksikleri, (6) Tek katılımcıya dayanan kodlar.

4. **4- Kodlayıcı Uyumu (`_Kodlayici_Uyumu.docx` — İsteğe Bağlı):**
   * Üst çubuktaki **Intercoder Agreement** onay kutusu işaretlendiğinde aktif olur.
   * Görüşmeleri ikinci kodlayıcı için Excel şablonu olarak dışa aktarır (1. sayfa: satırlar, 2. sayfa: Kod Kitabı; görüşmeci satırları hariç tutulur).
   * İkinci kodlayıcının doldurduğu Excel geri yüklendiğinde satır bazlı uyum yüzdesi (`birlik ÷ (birlik + ayrılık) × 100`), kod bazlı tablo ve uyuşmayan satırlar için `Satıra git` düğmesi gösterilir. Ana kodlama otomatik değiştirilmez.

5. **Tema Hiyerarşisi (`_Theme_Hierarchy.docx`):**
   * Tema → Kategori → Kod ağacını verilerden doğrudan ve sayılarıyla kurar.
   * **Çift Sayım Önleme Kuralı:** Aynı satırda aynı kategoriden birden fazla kod varsa, kod düzeyinde ayrı ayrı sayılırken kategori ve tema düzeyinde **bir kez** sayılır. Sağ panelde alıntılar katılımcıya göre gruplanır ve zaman sırasına göre dizilir.
   * Alt çubuktan **Birleştir**, **Taşı**, **Yeniden adlandır** (hedef açılır listeden seçilir) ve **Geri Al** yapılabilir.

6. **Matris ve Frekans Tablosu (`_Matrix.docx`, `_Ozet_Matrisi.docx`, `_Frekans_Tablosu.docx`):**
   * Üstteki **Görünüm** seçicisi ile **Matris** ve **Frekans Tablosu** arasında geçiş yapılır:
     * **Matris:** Satırlarda tema/kategori/kod, sütunlarda katılımcılar (veya `Grupla (Profil)` seçiliyse profil grupları), son sütunlarda `Toplam`, `Katılım` ve `Özet` yer alır. İlk satır ve ilk sütun kaydırmada sabit kalır; ısı haritası açılıp kapatılabilir.
     * **Frekans Tablosu:** Türkiye'deki tez standartlarına uygun APA biçimli `Tema | Kategori | Kod | f | % | Katılımcılar` tablosu. `f` değeri **Katılımcı sayısı** (varsayılan) veya **Blok sayısı** olarak seçilebilir; `Profile göre ayır` ve `Her tema için ayrı tablo / Tek tablo` seçenekleri bulunur. Kullanılmayan (`f = 0`) kodlar tabloya alınmaz.

7. **Bulgular İskeleti (`_Findings_Skeleton.docx`):**
   * Yapay zekâ kullanılmaz ve program yorum uydurmaz; her tema/kategori altında `[Araştırmacı yorumu]` alanı bırakılır.
   * **Alıntı Seçim Kuralı:** Her kod için önce Kod Kitabı'ndaki örnek alıntılar ve `Quote` işaretli satırlar alınır; toplam sayı **Kod Başına Alıntı** ayarına (varsayılan 3) ulaşana kadar kalan bloklardan katılımcılar arası dengeli ve zaman sıralı ekleme yapılır.
   * **Ön İzleme Ayarları:** `Başlangıç Bölüm No` (varsayılan 4), `Kod Başına Alıntı`, `Kod satırlarını göster`, `Ek 1 & Ek 2`, `Her temanın başına frekans tablosunu ekle`, `Profil Alanları`.
   * Word çıktısı otomatik İçindekiler Tablosu için Word'ün gerçek başlık stillerini (`Heading 1/2`) kullanır.

### 4.3 Matris Özet Alanları (Betimsel ve İçeriksel Ortak Özellik)
Her iki analiz modunda da Matris üzerinde üç düzeyde özet tutulabilir:
1. **Hücre Özeti (Zorunlu Alan):** Bir hücreye tıklandığında sağdaki **Hücre Alıntıları** panelinin üstünde açılır ve otomatik kaydedilir. Özet girilmiş hücreler sayı modunda `📝` işaretiyle gösterilir.
2. **Satır Özeti (Tema/Kategori Özeti):** Satırın sonundaki **Özet** sütununa tıklandığında tüm katılımcıları karşılaştıran tek bir özet yazılır. Bu özet, **Bulgular İskeleti**'nde ilgili başlığın altına alıntılardan önce otomatik olarak eklenir.
3. **Sütun Özeti (Vaka Özeti):** Katılımcı sütun başlığına (`K01`, `K02`…) tıklandığında açılır. Doğrudan `4. Katılımcı Profilleri › Manuel Profil Notu` ile aynı veriyi paylaşır.
4. **Hücrede Göster (Sayı | Özet) ve Dışa Aktarım:** Matris araç çubuğunda **Özet** seçildiğinde hücrelerde özet metinleri gösterilir; **Word (.docx)** ve **Excel (.xlsx)** düğmeleri `_Ozet_Matrisi.docx` / `_Ozet_Matrisi.xlsx` dosyasını üretir.

---

## 5. Dışa Aktarım Formatları ve Dosya Adları
`7. AI Nitel Analiz (AQDA)` bölümündeki **Word (.docx)**, **Excel (.xlsx)** ve **REFI-QDA (.qdpx)** düğmeleri **o an ekranda açık olan alt sekmeyi** kendi dosya adıyla kaydeder:
* `<ProjeAdı>_Kod_Atolyesi.docx`
* `<ProjeAdı>_Codebook.docx` / `.xlsx`
* `<ProjeAdı>_Consistency_Audit.docx` / `.xlsx`
* `<ProjeAdı>_Kodlayici_Uyumu.docx` / `.xlsx`
* `<ProjeAdı>_Theme_Hierarchy.docx` / `.xlsx`
* `<ProjeAdı>_Matrix.docx` / `<ProjeAdı>_Subtheme_Matrix.docx` / `<ProjeAdı>_Ozet_Matrisi.docx`
* `<ProjeAdı>_Frekans_Tablosu.docx` / `.xlsx`
* `<ProjeAdı>_Findings_Skeleton.docx`
* `<ProjeAdı>_REFI_QDA.qdpx` (NVivo, MAXQDA, ATLAS.ti uyumlu standart değişim paketi)

---

## 6. Sık Sorulan Sorular ve İpuçları
* **Deşifre Stüdyosu'nda kod silinmiyor mu?** İçeriksel modda kod etiketinin üzerindeki `×` simgesine tıklayarak veya `1- Kod Atölyesi` içindeki kod/kategori/tema satırlarının sağındaki `×` düğmesiyle kalıcı olarak silebilirsiniz.
* **Türkçe dosya adlarında karakter bozulması:** Dosya adları NFC Unicode normalizasyonu ile işlendiği için macOS ve Windows'ta Türkçe harfler korunur.
* **Yöntem bölümü raporu:** Yapay zekâ önerilerinin kabul/red kayıtları ve konuşmacı rolü kararları `Yontem_Ozeti.docx` raporuna aktarılır.

---

## 7. Tüm Ekranlar ve Düğmeler Sözlüğü (Tam Referans)

Aşağıdaki tablolarda programın her ekranında yer alan tüm düğmelerin adı, bulunduğu yer ve işlevi eksiksiz olarak açıklanmıştır.

### 7.1 Giriş, Sol Menü, Projelerim, Geçmiş ve Ayarlar

| Ekran / Bölüm | Düğme | İşlevi |
| :--- | :--- | :--- |
| **Giriş Ekranı** | **Giriş Yap** | E-posta ve şifre ile mevcut hesaba giriş yapar. |
| **Giriş Ekranı** | **Yeni Hesap Oluştur & 5 Ücretsiz Deneme Başlat** | Yeni kullanıcı kaydı açar ve 5 işlem haklı deneme oturumunu başlatır. |
| **Giriş Ekranı** | **Hızlı Test Girişi** | Kayıt doldurmadan tek tıkla 5 haklı deneme oturumu açar. |
| **Sol Menü** | **Ana Sayfa / Projelerim / Geçmiş / Ayarlar** | İlgili ana sayfalar arasında geçiş yapar. |
| **Sol Menü** | **Paketler & Yükselt** | Lisans paketlerini gösterir ve paket yükseltme/satın alma penceresini açar. |
| **Sol Menü** | **Oturumu Kapat** | Aktif kullanıcı oturumunu kapatıp giriş ekranına döner. |
| **Sol Menü (Alt)** | **Dil Açılır Listesi** | Arayüz ve rapor dilini (`Türkçe`, `English`, `Deutsch`) değiştirir ve kaydeder. |
| **Sol Menü (Alt)** | **Tema Açılır Listesi** | 5 temadan birini seçer ve sonraki açılışlar için kaydeder. |
| **Projelerim** | **Dosya Yükle** | Seçili modül için dosya yükleme penceresini açar. |
| **Projelerim** | **FIELD Proje (.zip) İçe Aktar** | Dışa aktarılmış/arşivlenmiş bir FIELD `.zip` projesini çalışma alanına yükler. |
| **Projelerim** | **Tüm Bölümleri Göster** | Bölüm filtresini sıfırlayıp tüm projeleri listeler. |
| **Projelerim / Geçmiş** | **Adlandır / Klasörü Aç / Klasör** | Projeyi yeniden adlandırır veya proje klasörünü dosya yöneticisinde açar. |
| **Ayarlar** | **Classic White / Yellow Outlined / Black Box** | Video altyazı görünüm stilini seçer ve kaydeder. |
| **Ayarlar** | **Çalışma Alanı Verilerini Temizle** | Onay sonrası `Uploads`, `Transcripts`, `Subtitles`, `Reports` ve `Projects` klasörlerindeki tüm verileri kalıcı olarak siler. |
| **Modül Üstü** | **← Geri Dön** | Açık modülden Ana Sayfa'ya döner. |

### 7.2 MIC · DOC · GLOBE Modül Düğmeleri

| Modül | Düğme | İşlevi |
| :--- | :--- | :--- |
| **MIC** | **Kayda Başla / Kaydı Durdur** | Bilgisayar mikrofonundan canlı ses kaydını başlatır veya sonlandırır. |
| **DOC / GLOBE** | **Dosya(lar) Seç** | İşlenecek belge veya video dosyalarını tekli ya da toplu seçer. |
| **DOC** | **Sözlük Yükle (.xlsx/.csv/.txt/.docx)** | Çeviride birebir uygulanacak özel terim sözlüğünü yükler. |
| **DOC** | **Temizle** | Yüklenmiş terim sözlüğü seçimini kaldırır. |
| **DOC (Düzenleme)** | **✓ Kaydet ve Dışa Aktar** | Çeviri Kontrol & Düzenleme ekranında yapılan düzeltmeleri onaylayıp nihai belgeyi oluşturur. |
| **MIC / DOC / GLOBE** | **İşlemi Başlat** | Seçilen dosya ve ayarlarla işlemi başlatır. |
| **MIC / DOC / GLOBE** | **⏹ İşlemi Durdur / Durdur** | Devam eden deşifre veya çeviri işlemini güvenli biçimde durdurur. |

### 7.3 FIELD — Üst Çubuk ve Sekme 1 (`1. Görüşmeler & Kuyruk`)

| Konum | Düğme | İşlevi |
| :--- | :--- | :--- |
| **Üst Çubuk** | **+ Yeni Proje** | İsim sorarak `Projects\FIELD\` altında yeni bir araştırma projesi klasörü açar. |
| **Sekme 1** | **📄 Dosya(lar) Seç** | Ses veya video görüşme kayıtlarını seçip kuyruğa ve Proje Görüşmeleri listesine ekler. |
| **Sekme 1** | **İşlemi Başlat** | Kuyruktaki ses/video dosyalarını sırayla deşifre eder ve konuşmacılara ayırır. |
| **Sekme 1** | **⏹ İşlemi Durdur** | Devam eden deşifre kuyruğunu durdurur. |
| **Proje Görüşmeleri** | **📥 Hazır Word/TXT Döküm Ekle** | Başka yerde yazılmış `.docx` / `.txt` dökümleri (isteğe bağlı ses kaydıyla) projeye aktarır. |
| **Proje Görüşmeleri** | **🎙️ Stüdyoda Aç** | Seçili görüşmeyi doğrudan `2. Deşifre Stüdyosu` sekmesinde açar. |
| **Proje Görüşmeleri** | **📘 Word** | Görüşmeye ait üretilmiş Word deşifresini açar. |
| **Proje Görüşmeleri** | **📂 Klasör** | Görüşmenin diskteki klasörünü açar. |
| **Proje Görüşmeleri** | **🗑️ Sil** | Görüşmeyi ve klasöründeki tüm dosyaları onay sonrası projeden siler. |

### 7.4 FIELD — Sekme 2 (`2. Deşifre Stüdyosu`)

| Konum | Düğme | İşlevi |
| :--- | :--- | :--- |
| **Üst Araç Çubuğu** | **🕵️ Anonimleştirme Öner** | Metindeki kişi/kurum adlarını tarayıp Etik Anahtar için anonimleştirme önerisi sunar. |
| **Üst Araç Çubuğu** | **💾 Kaydet & Word Güncelle** | Stüdyoda yapılan metin, kod, alıntı ve not değişikliklerini kaydedip Word dosyasını günceller. |
| **Üst Araç Çubuğu** | **✅ Kontrol Edildi Onayla** | Görüşmeyi kaydeder ve durumunu `Kontrol Edildi` olarak işaretler. |
| **Toplu Kodlama Çubuğu** | **+ Seçililere Kod Ekle** | `☐/☑` ile işaretlenen tüm satırlara tek seferde girilen kodu ekler (İçeriksel mod). |
| **Toplu Kodlama Çubuğu** | **− Seçililerden Sil** | Seçili satırlardan belirtilen kodu topluca kaldırır (İçeriksel mod). |
| **Toplu Kodlama Çubuğu** | **Seçimi Temizle** | İşaretli tüm satır seçimlerini temizler. |
| **Sayfalama Çubuğu** | **◀ Önceki / Sonraki ▶** | Uzun görüşmelerde sayfalar arasında gezinir (geçişte değişiklikleri otomatik korur). |
| **Satır Solu** | **☐ / ☑** | Satırı toplu kodlama için seçer (`Shift`: aralık, `Ctrl/Cmd`: tekli seçim). |
| **Satır Solu** | **▶ 00:00:00** | Satıra ait ses dilimini çalar veya duraklatır. |
| **Satır Sağı** | **× (Kod Etiketi Üzerinde)** | O satırdaki ilgili kod etiketini siler (İçeriksel mod). |
| **Satır Sağı** | **Kategori › Tema (Gri Etiket)** | Tıklandığında `Kod Atölyesi`'nde ilgili kodu açar (İçeriksel mod). |

### 7.5 FIELD — Sekmeler 3–6 (`Alıntılar`, `Profiller`, `Arama & Raporlar`, `Etik Anahtar`)

| Sekme | Düğme | İşlevi |
| :--- | :--- | :--- |
| **3. Alıntılar** | **📘 Alıntılar Word (.docx) Oluştur & Aç** | Tüm projede `Quote` işaretli alıntıları tema/kod gruplu Word raporu olarak üretir ve açar. |
| **3. Alıntılar** | **▶ Zaman Düğmesi** | Alıntının ait olduğu ses kaydındaki ilgili saniyeyi çalar. |
| **4. Katılımcı Profilleri** | **+ Katılımcı Ekle** | Projeye yeni bir katılımcı kodu (`K01`, `K02`…) ekler. |
| **4. Katılımcı Profilleri** | **+ Alan (Sütun) Ekle** | Tabloya yeni demografik/profil sütunu (`Yaş`, `Meslek`, `Şehir` vb.) ekler. |
| **4. Katılımcı Profilleri** | **− Alan Sil** | Seçili özel profil sütununu tablodan kaldırır. |
| **4. Katılımcı Profilleri** | **💾 Profilleri Kaydet** | Tablodaki tüm profil değerlerini ve `Manuel Profil Notu`nu diske kaydeder. |
| **4. Katılımcı Profilleri** | **📊 Excel (.xlsx) Çıkar / 📘 Word (.docx) Çıkar** | Katılımcı profilleri tablosunu Excel veya Word dosyası olarak dışa aktarır. |
| **4. Katılımcı Profilleri** | **🗑** | İlgili katılımcı satırını profil tablosundan siler. |
| **5. Arama & Raporlar** | **🔍 Ara** | Girilen kelimeyi tüm görüşme metinlerinde ve notlarda arar. |
| **5. Arama & Raporlar** | **📘 Yöntem Özeti (.docx)** | Konuşmacı rolleri, AI öneri kabul/red kayıtları ve veri özetiyle yöntem bölümü taslağı üretir. |
| **5. Arama & Raporlar** | **📊 NVivo / MAXQDA (.txt)** | Standart Nitel Analiz yazılımlarına uygun metin paketi oluşturur. |
| **5. Arama & Raporlar** | **📦 REFI-QDA (.qdpx)** | Projeyi uluslararası REFI-QDA (`.qdpx`) formatında dışa aktarır. |
| **5. Arama & Raporlar** | **📕 Seçili PDF Rapor / 📘 Seçili Word Rapor** | Arama sonucunda seçilen görüşme için kapsamlı PDF veya Word raporu üretir. |
| **6. Etik Anahtar** | **🔓 Kilidi Aç / Oluştur** | Şifreli `.ilberkey` dosyasını açar veya yeni parola ile oluşturur. |
| **6. Etik Anahtar** | **🔒 Kilitle** | Etik anahtar ekranını gizleyip parolalı kilit durumuna alır. |
| **6. Etik Anahtar** | **💾 Şifreli Kaydet** | Gerçek ad – katılımcı kodu eşleşmelerini şifreli `.ilberkey` dosyasına kaydeder. |

### 7.6 FIELD — Sekme 7 (`7. AI Nitel Analiz (AQDA)`) — Ortak ve İçeriksel / Betimsel Düğmeler

| Alt Sekme / Konum | Düğme | İşlevi |
| :--- | :--- | :--- |
| **AQDA Üst Çubuk** | **☑ Intercoder Agreement** | İçeriksel modda `4- Kodlayıcı Uyumu` sekmesini görünür yapar veya gizler. |
| **AQDA Üst Çubuk** | **📘 Word (.docx) / 📗 Excel (.xlsx) / 📦 REFI-QDA (.qdpx)** | O an ekranda açık olan alt sekmeyi kendi dosya adıyla dışa aktarır. |
| **Betimsel Çerçeve** | **Çerçeveyi Kaydet** | Betimsel modda tanımlanan ana tema ve alt tema çerçevesini kaydeder. |
| **Betimsel Audit / Hiyerarşi** | **Birleştir / Taşı/Birleştir** | Benzer veya seçili alt temaları açılır listeden seçilen hedefe birleştirir/taşır. |
| **1- Kod Atölyesi** | **× (Kod / Kategori / Tema Satırında)** | İlgili kodu, kategoriyi veya temayı siler (içerik varsa onay ister). |
| **1- Kod Atölyesi** | **🔀 Seçili Kodları Birleştir** | İşaretli birden fazla kodu tek bir hedef kod adında birleştirir. |
| **1- Kod Atölyesi** | **Kategoriye Ata** | Seçili kodları açılır listeden seçilen kategoriye topluca atar. |
| **1- Kod Atölyesi** | **+ Tema / + Kategori** | Yeni tema veya kategori oluşturur. |
| **1- Kod Atölyesi** | **🤖 AI Öneri Paneli** | Sağ taraftaki isteğe bağlı yapay zekâ öneri panelini açar veya kapatır. |
| **AI Öneri Paneli** | **✨ Öneri al / ✓ Uygula / ✕ Reddet / Satıra git** | Onaylı kod/birleştirme/gruplama önerisi üretir; uygular, reddeder veya Stüdyo'da satıra gider. |
| **2- Kod Kitabı** | **✨ Taslak öner** | Yalnızca kodun kendi satırlarına bakarak kural tabanlı doğrulanmış tanım/dahil/hariç taslağı önerir. |
| **2- Kod Kitabı** | **💾 Kodu Kaydet** | Kod Kitabı kartındaki tanım, kurallar, not ve en fazla 2 örnek alıntıyı kaydeder. |
| **3- Consistency Audit** | **Birleştir / Farklı, yoksay / Satıra git** | Benzer yazımları birleştirir, farklı olduğunu işaretler veya Studio'daki satıra gider. |
| **4- Kodlayıcı Uyumu** | **📤 İkinci kodlayıcı için dışa aktar** | Seçili görüşmeleri ve Kod Kitabı'nı ikinci kodlayıcıya özel Excel şablonu olarak çıkarır. |
| **4- Kodlayıcı Uyumu** | **📥 Kodlamayı yükle** | İkinci kodlayıcının doldurduğu Excel'i içe aktarıp satır bazlı uyumu hesaplar. |
| **4- Kodlayıcı Uyumu** | **🔄 Yeniden hesapla / Satıra git** | Studio'da yapılan düzeltmelerden sonra uyumu günceller veya uyuşmayan satıra gider. |
| **Tema Hiyerarşisi** | **Taşı / Birleştir · Yeniden Adlandır · ↩ Geri Al** | Seçili tema, kategori veya kodu açılır listedeki hedefe taşır/birleştirir, adlandırır veya işlemi geri alır. |
| **Matris** | **Görünüm: Matris / Frekans Tablosu** | Katılımcı × tema matrisi ile APA biçimli Frekans Tablosu görünümü arasında geçiş yapar. |
| **Matris** | **Hücrede göster: Sayı / Özet** | Hücrelerde blok sayısını veya girilen hücre özetini gösterir; Word/Excel çıktısını buna göre üretir. |
| **Matris** | **Hücre / Katılımcı Başlığı / Satır Sonu `+`** | Hücreye tıklayınca Hücre Özeti + alıntıları; katılımcı koduna tıklayınca Vaka Özeti'ni; `+` / `📝`'a tıklayınca Satır Özeti'ni açar. |
| **Bulgular İskeleti** | **↻ Ön İzlemeyi Güncelle** | Bölüm no, alıntı sayısı, frekans tablosu ve profil alanı ayarlarına göre ön izlemeyi yeniler. |
