# BOA: Better Office Accessibility

BOA, Microsoft Office için yapay zeka destekli geliştirmenin bir ürünü olan ve NVDA kullanıcıları için ekran okuyucu deneyimini büyük ölçüde iyileştirmek üzere tasarlanmış güçlü bir erişilebilirlik iyileştirmeleri paketidir. Kod tabanının tamamı Anti Gravity 2.0 kullanılarak oluşturulmuştur. Erişilemeyen kullanıcı arayüzü (UI) bileşenlerini doğrudan yamalar ve Excel, Word ile PowerPoint için hızlı gezinme araçları sunar.

---

## ⌨️ Kısayol Tuşu Başvurusu (Hotkey Reference)
* Ön ek (Prefix), varsayılan olarak NVDA artı E tuşlarını ifade eder; bunu girdi hareketleri (input gestures) altından değiştirebilirsiniz.

| Özellik | Tuş Kombinasyonu | Bağlam / Notlar |
| :--- | :--- | :--- |
| **Komut Moduna Gir** | `[Prefix]` (Varsayılan: `NVDA+E`) | Komut Ön Eki Modunu etkinleştirir (tiz bir bip sesi çıkarır) |
| **Komut Modunu İptal Et** | `Escape` | Komut Ön Eki Modundan çıkar |
| **EXCEL İYİLEŞTİRMELERİ** | | |
| **Sayfa Düzenini Analiz Et** | `[Prefix]`, ardından `L` | Veri blokları arasında gezinmeden önce Excel içinde çalıştırın |
| **En Yakın Veri Bloğuna Atla** | `[Prefix]`, ardından `J` | Önce Düzen Analizi yapılmasını gerektirir |
| **Toplu Sayfa Düzenleyiciyi Aç** | `[Prefix]`, ardından `X` | Erişilebilir sayfa yeniden sıralama iletişim kutusunu açar |
| **Ham Formül Seslendirici** | `[Prefix]`, ardından `F2` | Ham formül dizesini duymak için tek dokunun |
| **Gelişmiş Formül Düzenleyici** | `[Prefix]`, ardından iki kez `F2` | Erişilebilir çok satırlı formül düzenleyiciyi açmak için çift dokunun |
| **Etkileyenleri İzle (Trace Precedents)** | `[Prefix]`, ardından `Shift+P` | Etkileyenleri İzle özelliğinin aynısını erişilebilir bir şekilde sunar. |
| **Etkilenenleri İzle (Trace Dependents)** | `[Prefix]`, ardından `Shift+D` | Etkilenenleri İzle özelliğinin aynısını erişilebilir bir şekilde sunar; bir hücre üzerinde Enter tuşuna basmak sizi doğrudan oraya ışınlar. |
| **Ayrıntılı Koşullu Biçimlendirme**| `[Prefix]`, ardından `F` | Odaklanılan hücrenin tüm biçimlendirme ayrıntılarını seslendirir |
| **Etkin Sayfayı Sola Taşı** | `NVDA+Shift+LeftArrow` | Etkin sayfayı bir konum yukarı kaydırır |
| **Etkin Sayfayı Sağa Taşı** | `NVDA+Shift+RightArrow` | Etkin çalışma sayfasını bir konum aşağı kaydırır |
| **Sayfayı Başa/Sona Taşı** | `NVDA+Shift+Home` / `End` | Çalışma sayfasını en baştaki veya en sondaki sınırlara gönderir |
| **Satırı Gizle / Göster** | `Ctrl+9` / `Ctrl+Shift+9` | Yerel kısayol; BOA görünürlük değişikliğini açıkça seslendirir |
| **Sütunu Gizle / Göster** | `Ctrl+0` / `Ctrl+Shift+0` | Yerel kısayol; BOA görünürlük değişikliğini açıkça seslendirir |
| **Sütunu Göster (Yedek)** | `NVDA+Ctrl+Shift+0` | Windows giriş dili kısayol tuşu çakışmalarını atlar |
| **Hücreyi Bellek Yuvasına Eşle** | `[Prefix]`, ardından `Shift+1` ile `Shift+9` arası | Geçerli hücreyi bir arka plan izleme yuvasına atar |
| **İzlenen Hücre Yuvasını Oku** | `[Prefix]`, ardından `1` ile `9` arası | Atanan yuvanın değerini geri çağırır ve okur |
| **Doğrudan Yuvaya Atla** | `Alt` + `1` ile `9` arası | İmlecinizi anında izlenen bir yuvaya atlatır |
| **Önceki Hücreye Geri Dön** | `[Prefix]`, ardından `\` | Bir yuvayı kontrol ettikten sonra sizi anında geri ışınlar |
| **Yuva Yöneticisi İletişim Kutusu** | `[Prefix]`, ardından `Alt+M` | Tüm etkin izleyicileri görüntülemek ve yönetmek için bir iletişim kutusu açar |
| **Arka Plan İzlemeyi Aç/Kapat** | `[Prefix]`, ardından `M` | Arka plan hesaplama takibini manuel olarak açar veya kapatır |
| **Tüm Bellek Yuvalarını Temizle** | `[Prefix]`, ardından `Backspace` | Kaydedilmiş tüm arka plan hücre izleyicilerini temizler |
| **POWERPOINT İYİLEŞTİRMELERİ** | | |
| **Slayt Düzeni Analizörü** | `[Prefix]`, ardından `L` | Geçerli slaydın uzamsal düzenini analiz eder ve seslendirir |
| **Belge Analizörü** | `[Prefix]`, ardından `D` | Kapsamlı bir İçindekiler Tablosu ve sağlık raporu oluşturur |
| **Toplu Slayt Düzenleyici** | `[Prefix]`, ardından `X` | Birden çok slaydın sırasını değiştirmek için erişilebilir iletişim kutusunu açar |
| **WORD İYİLEŞTİRMELERİ** | | |
| **Biçimlendirme Denetçisi** | `[Prefix]`, ardından `F` | Geçerli belgeyi biçimlendirme tutarsızlıkları açısından denetler |
| **Belge Analizörü** | `[Prefix]`, ardından `D` | Geçerli Word belgesinin düzenini ve yapısını analiz eder |
| **Belge Öğeleri Ayrıştırıcı (Elements Dissector)** | `[Prefix]`, ardından `E` | 20 Word belge öğesi türünü incelemek, gezinmek ve düzenlemek için Öğeler Ayrıştırıcı iletişim kutusunu açar |
| **İmleçteki Dipnotu (Footnote) Oku** | `[Prefix]`, ardından `N` | Tek dokunuş imleçteki dipnotu biçimlendirmesi ve gömülü nesneleriyle birlikte okur |
| **Dipnot Görüntüleyici / Düzenleyici** | `[Prefix]`, ardından iki kez `N` | Hızlı çift dokunuş biçimlendirilmiş Zengin Not Tarayıcısını (karmaşık notlar için) veya Not Düzenleyiciyi açar |
| **İmleçteki Sonnotu (Endnote) Oku** | `[Prefix]`, ardından `Shift+N` | Tek dokunuş imleçteki sonnotu biçimlendirmesi ve gömülü nesneleriyle birlikte okur |
| **Sonnot Görüntüleyici / Düzenleyici** | `[Prefix]`, ardından iki kez `Shift+N` | Hızlı çift dokunuş biçimlendirilmiş Zengin Not Tarayıcısını (karmaşık notlar için) veya Not Düzenleyiciyi açar |
| **Açıklamayı (Comment) ve Yanıtları Oku** | `[Prefix]`, ardından `C` | Tek dokunuş imleçteki açıklamayı, yazarını, çözümlenme durumunu, yanıt sayısını ve en son yanıtı seslendirir |
| **Açıklama Düzenleyici ve Yanıtlar** | `[Prefix]`, ardından iki kez `C` | Hızlı çift dokunuş Açıklama Düzenleyiciyi ve Konu Yanıtları Görüntüleyiciyi açar |
| **Not Bölmesinden Geri Atla** | `[Prefix]`, ardından `\` | Word'ün dipnot veya sonnot bölmesinde düzenleme yaptıktan sonra imlecinizi ana belgedeki kayıtlı konumuna geri yükler |

*(Tüm bu komutlara NVDA'nın Girdi Hareketleri iletişim kutusunda `BOA (Better Office Accessibility)` altında doğrudan bağımsız kısayollar da atanabilir.)*

---

## 🚀 Özellikler

### Excel İyileştirmeleri

#### 1. Sayfa Düzeni Analizörü ve Önbelleğe Alma (Sheet Layout Analyzer & Caching)
Yapısını, gizli öğelerini ve veri bloklarını anlamak için herhangi bir Excel çalışma sayfasını anında tarayın.

* **Nasıl çalışır:** BOA sayfayı hızla tarar ve etkin veri bloklarını seslendirir. Ayrıca **Gizli Çalışma Sayfası Sekmeleri**, etkin **Filtreler**, **Korumalı Modlar** ve **Gizli Dış Sınırlar** hakkında sizi uyarır (örneğin, sayfanın sağ kenarına yakın sütunlar gizlenmişse ekran dışındaki verileri kaçırmanızı önler).
* **Veri Gezinmesi:** Taramadan sonra, binlerce boş hücreyi zahmetsizce atlayarak keşfedilen veri blokları arasında imlecinizi anında ışınlamak için veri bloğu atlama kısayol tuşlarını kullanabilirsiniz.

#### 2. Toplu Sayfa Düzenleyici (Bulk Sheet Organizer)
Tamamen erişilebilir bir iletişim kutusu kullanarak birden çok sayfanın sırasını ve düzenini tek seferde anında değiştirin.

* **Nasıl çalışır:** Bir sayfa seçebileceğiniz ve onu yeni bir konuma eşleyebileceğiniz bir iletişim kutusu açar. Planlanan taşımalar bir veri tablosunda listelenir (bir hatayı kaldırmak için `Del` tuşuna basın). `OK` düğmesine tıkladığınızda çalışma kitabınız anında yeniden düzenlenir.

#### 3. Hızlı Sayfa Taşıyıcı (Quick Sheet Mover)
Klavye kısayollarınızı kullanarak etkin sayfayı anında sola, sağa, en başa veya en sona taşıyın.

#### 4. Erişilebilir Sayfa Yeniden Adlandırma (Accessible Sheet Renaming)
* Bir sayfayı yeniden adlandırırken NVDA yerel olarak yazdığınız karakterleri okumakta zorlanır.
* BOA, `SafeRichEdit` motorunu kullanan özel bir `ExcelSheetRenameEdit` sınıfı enjekte eder; bu da yeniden adlandırma sırasında karakter, sözcük veya satır bazında hassas bir şekilde okuma yapabileceğiniz anlamına gelir. Bu, mevcut varsayılan yeniden adlandırma davranışına bir iyileştirme olarak hizmet eder.

#### 5. Gizli Satır/Sütun İzleyici (Hidden Row/Column Tracker)
* Gizli veya filtrelenmiş verileri kaçırmamanızı önlemek için ızgara üzerindeki hareketlerinizi proaktif olarak izler.
* **Geçilen Parçalı Hücreler:** Izgaranın yoğun şekilde parçalanmış veya gizli bir bölümünün üzerinden atlarsanız (örneğin, 4–9. satırlar gizli olduğu için 3. satırdan 10. satıra geçmek), BOA açıkça "Rows 4 through 9 hidden" duyurusunu yapar. Bu, yapıda verilerin ne zaman atlandığını her zaman bilmenizi sağlar.

#### 6. Koşullu Biçimlendirme Seslendirici (Conditional Formatting Announcer)
* Excel'in Koşullu Biçimlendirme (Conditional Formatting) kuralları tarafından dinamik olarak değiştirilen hücrelerin rengini, yazı tipi stilini ve arka plan gölgesini otomatik olarak okur.
* Yalnızca ham temel değer yerine size hücrenin gerçek görsel durumunu verir. Başlangıçta, hücreye odaklanıldığında "has conditional formatting, and some other minor details" duyurusunu yapar. Kapsamlı bilgi için NVDA E ve F olan ayrıntılı kısayol tuşu yapılandırmasını kullanın.

#### 7. Daha iyi seçim duyurusu
Hücre veya aralığın seçilip seçilmediğini okur.

#### 8 Hücre izleyicisi:
* **Hücre İzleyicisi:** Belirli hücreleri bellek yuvalarına eşlemek için komut yollarını kullanın. Atanan sayısal yuvayı kullanarak istediğiniz zaman geri dönebilir ve bunları okuyabilirsiniz.
* **Sürekli İzleme:** Yuvalara atanan hücreler arka planda otomatik olarak izlenir. Excel yeniden hesaplama veya hücre düzenlemesi tetiklerse BOA yeni değeri anında seslendirir. Komut yuvaları aracılığıyla manuel olarak açıp kapatın veya tümünü temizleyin.
* **Excel: Hücre İzleyicisi Pro Yükseltmeleri:** 
    - **Yuva Yöneticisi İletişim Kutusu (`NVDA+E`, ardından `Alt+M`):** Etkin olarak izlenen tüm hücrelerinizi listeleyen bir iletişim kutusu açar. Birine anında atlamak için `Enter` tuşuna basın.
    - **Geri Dön (`NVDA+E`, ardından `\`):** Bir yuvayı kontrol ettikten sonra sizi anında önceki çalışma hücrenize geri ışınlar.
    - **Doğrudan Yuvaya Atla (`Prefix + Alt` + `Slot Number`):** Atanan bir hücre yuvasına anında atlar.

#### 9 Gelişmiş düzenleyici
* **Excel: Gelişmiş Düzenleyici (Erişilebilir Formül Düzenleyici):** Devasa formülleri değiştirmek için tam anlamıyla ezber bozan bir araç.
    - **Tek Dokunuş `NVDA+E`, ardından `F2`:** Etkin hücrenin ham formül dizesini anında seslendirir (veya "No formula" duyurusunu yapar).
    - **Çift Dokunuş `NVDA+E`, ardından `F2`:** Devasa, iç içe geçmiş formülleri güvenle değiştirmek için tamamen erişilebilir, çok satırlı bir düzenleyici açar. Yerel `Enter` tuşu kolay okuma için satır sonları ekler ve `Ctrl+Enter` formülü Excel'e geri kaydeder.
    - *Güvenlik Kontrolleri:* Sayfanızı bozmadan önce sözdizimi hatalarını güvenle yakalar ve bir formül bozulursa sizi anında uyarmak için hesaplama sonrası hataları (`#NAME?` veya `#DIV/0!` gibi) algılar.

#### 10 Formül denetimi ve değerlendirme iyileştirmeleri:
* **Excel: Formül Denetimi ve Değerlendirme:** Etkileyenleri (Precedents) ve Etkilenenleri (Dependents) güvenilir bir şekilde izlemek için özel kısayollar (`NVDA+E`, ardından `Shift+P` ve `NVDA+E`, ardından `Shift+D`) eklendi. Dahası, Excel'in yerel "Formülü Değerlendir" (Evaluate Formula) iletişim kutusu artık tamamen erişilebilir durumda; hesaplama adımlarında ilerledikçe NVDA değerlendirilen sonuçları otomatik olarak okur!

### PowerPoint İyileştirmeleri

#### 1. Erişilebilir Renk Seçiciler (Accessible Color Pickers)
* PowerPoint'teki Özel Renk (Custom Color) iletişim kutusunun kilidini açar.
* "Red", "Green" ve "Blue" düzenleme kutularını doğru şekilde tanımlar ve açıkça okur (`PowerPointRGBEdit` sınıfını geçersiz kılarak).
* NVDA'nın tam Hex renk değerini net bir şekilde okuyabilmesi için daha önce görünmez olan Hex giriş alanını eşler.

#### 2. Standart Renk Izgarası Desteği
* PowerPoint "Standard" renk altıgen ızgarasında gezinmek normalde "Grafik" olarak okunur veya sessiz kalır.
* BOA altıgen üzerindeki ok tuşlarınızı izler, gizli renk değerini sessizce alır ve gerçek zamanlı olarak size seslendirir (örneğin, "Color #FF0000").

#### 3 Toplu Slayt Düzenleyici:
* **PowerPoint: Toplu Slayt Düzenleyici (Deneysel) (`NVDA+E`, ardından `X`):** Excel özelliğine benzer şekilde, artık tamamen erişilebilir bir iletişim kutusu kullanarak birden çok PowerPoint slaydını tek seferde anında yeniden sıralayabilir, taşıyabilir ve düzenleyebilirsiniz.

#### 4 Slayt düzeni analizörü
* **PowerPoint: Slayt Düzeni Analizörü (Deneysel) (`NVDA+E`, ardından `L`):** Tamamen sorunsuz ve duyarlı bir ekran okuyucu deneyimi sağlamak amacıyla uzamsal düzenini ve erişilebilirlik kısıtlamalarını anlamak için o anda etkin olan slaydınızı anında tarar. Yani burada, Excel'in sayfa düzeni analizörüne benzer şekilde geçerli slayt hakkında ayrıntılar alırsınız.

#### 5 Tam Belge [PPT] analizörü
* **PowerPoint: Tam Belge Analizörü (Deneysel) (`NVDA+E`, ardından `D`):** NVDA'nın konuşma motorunu dondurmadan tüm sunumu haritalayan son derece gelişmiş, arka planda işlenen bir erişilebilirlik aracıdır. Derinlemesine gezilebilir bir Sanal İçindekiler Tablosu sağlar, Okuma Sırası Uyuşmazlıklarını (Görsel Sıra ile Z-Sırası karşılaştırması) algılar, "Metin Duvarı" (Wall of Text) slaytlarını işaretler ve SmartArt ile Veri Tabloları gibi karmaşık nesneleri haritalar.

#### 6 şekil hareketi [ayarlama] iyileştirmeleri:
* **PowerPoint: Şekil Hareketi Ses Modu (Deneysel):** PowerPoint tuvaline 3B Uzamsal Ses ipuçları getirir. Bir nesneyi hareket ettirirken yönünü ve sınır limitlerini belirten işitsel geri bildirim sağlayarak uzamsal farkındalığı büyük ölçüde artırır.

### Word İyileştirmeleri:
#### 1. Paul'ün word access eklentisinden ilham alan ve türetilen Belge Analizörü:
* **Word: Belge Analizörü (`NVDA+E`, ardından `D`):** Word belgenizin yapısal genel görünümünü anında açın. *(Paul'e özel bir takdir ve teşekkür notu: Bu özellik doğrudan onun harika "Word Access" eklentisinden ilham almıştır. Bu alandaki temel çalışmaları için kendisine derinden minnettarız!)*

#### 2. Biçimlendirme Denetçisi
* **Word: Biçimlendirme Denetçisi (`NVDA+E`, ardından `F`):** Görsel standartları sağlamak için Word belgenizi biçimlendirme tutarsızlıklarına karşı tarar.

#### 3. Dipnotlar, Sonnotlar ve Açıklamalar Motoru (Footnotes, Endnotes & Comments Engine)
Hem modern Microsoft 365 (UIA) hem de klasik Word genelinde Word açıklamaları için birleşik bir okuma, göz atma ve düzenleme sistemi.

* **Karakter ve Sözcük Gezinme Modu:** BOA Ayarlarında **Dipnotları**, **Sonnotları** ve **Açıklamaları** bağımsız olarak yapılandırın (`Default NVDA behavior`, `Announce content (speech only)` veya `Announce content with acoustic earcons (beeps)`). Dipnotlar varsayılan olarak satır içi okunur; isteğe bağlı hafif tonlar (**600 Hz** açılış / **400 Hz** kapanış) ek açıklama içeriğini ana metinden ayırır ve açıklama eklenmiş bir ifade içinde hareket etmek tekrarlayan duyuruları önler.
* **Sürekli Okuma ve Tümünü Oku (Say All) Modu:** **Tümünü Oku (Say All)**, satır, paragraf ve bölüm okuma sırasında isteğe bağlı olarak dipnotları, sonnotları ve açıklamaları satır içi seslendirin (varsayılan olarak `Off` veya dipnotlar, sonnotlar, etkin açıklamalar ve çözümlenmiş açıklamaları yoksayma için ayrı onay kutularıyla `Speech only` ya da `Speech with acoustic earcons` seçeneğine geçin). Zengin notlar iç içe geçmiş listeleri, köprüleri, tabloları, resimleri, grafikleri, gömülü nesneleri ve denklemleri sırayla sorunsuz bir şekilde okur.
* **İsteğe Bağlı İnceleme ve Akıllı Yönlendirme (`NVDA+E`, ardından `N`, `Shift+N`, `C`):**
    - **Tek Dokunuş:** İmlecinizdeki dipnotu (`N`), sonnotu (`Shift+N`) veya açıklamayı (`C`) seslendirir—açıklamalar için yazar, çözümlenme durumu, yanıt sayısı ve en son yanıt dahil.
    - **Çift Dokunuş (`< 0.5 s`):**
        * **Düz Metin Notlar:** 4 sütunlu genel bakış (`Mark / Index`, `Contents`, `Page`, `Preview`) veya **`Page X` Klasör Ağacı Görünümü** (`Alt+V`) ile **Not Düzenleyiciyi** açar ve düz metni düzenleyip kaydetmenize (`Alt+S` / `Ctrl+S`) olanak tanır.
        * **Karmaşık Notlar (Zengin Not Tarayıcısı):** Tablolar, resimler, grafikler, denklemler, listeler, bağlantılar veya alanlar içeren notlar, tıklanabilir bağlantıları ve yapılandırılmış tabloları koruyarak gezilebilir bir **Tarama Modu görüntüleyicisinde** (NVDA 2026.3+ sürümünde; eski sürümlerde sorunsuz bir şekilde Not Düzenleyiciye geri döner) açılır. **`Alt+W`** (*Edit in Word*), **`Alt+P` / `Alt+N`** (*Previous / Next Note*, 2+ not olduğunda), **`Alt+L`** (*All Notes List*), **`Alt+E`** (*Edit Plain Text*, yalnızca düz notlar için), **`Alt+C`** (*Copy*) veya **`Escape`** (*Close*) tuşlarını kullanın.
        * **Açıklamalar:** 3 sütunlu bir liste (`Author`, `Status`, `Comment Preview`) veya **Açıklama ve Yanıtlar Ağacı Görünümü** (`Alt+V`), düzenlenebilir açıklama kutusu (`Alt+S` / `Ctrl+S`) ve salt okunur yanıtlar paneli ile **Açıklama Düzenleyici ve Konu Görüntüleyiciyi** açar.
* **Sayfa ve Taşma Raporlaması + Güvenlik Koruması:** Hem ana metin başvuru sayfasını hem de bir dipnotun başka bir sayfaya taşıp taşmadığını veya bir sonnot gövdesinin nerede göründüğünü gösterir. Gömülü tabloların, resimlerin, bağlantıların veya denklemlerin yanlışlıkla silinmesini önlemek için zengin notlarda düz metin düzenleme güvenli bir şekilde engellenmiştir—bunun yerine sizi **Edit in Word (`Alt+W`)** seçeneğine yönlendirir.
* **Word'de Düzenle ve Dönüş Çapası (`NVDA+E`, ardından `\`):** Not Tarayıcısında veya Not Düzenleyicide **Edit in Word (`Alt+W`)** seçeneğini belirlemek doğrudan Word'ün dipnot/sonnot bölmesine atlar ve satırı net bir şekilde okur. Düzenleme bittiğinde, ana belgedeki tam kayıtlı yerinize doğrudan dönmek ve geri yüklenen satırı duymak için **`NVDA+E`, ardından `\`** tuşlarına basın.
* **İletişim Kutusu Klavye Kısayolları:** Not ve Açıklama Düzenleyicilerinin içinde, Sunum Görünümüne (`List view` / `Tree view`) atlamak için **`Alt+V`**, Notlar/Açıklamalar listesi veya ağacı ile metin düzenleyici arasında geçiş yapmak için **`Ctrl+Tab` veya `F6`**, Biçimlendirilmiş Göz Atmayı (Browse Formatted) açmak için **`Alt+B`**, kaydetmek için **`Alt+S` veya `Ctrl+S`** ve iptal etmek/kapatmak için **`Escape`** tuşuna basın.
* **Özelleştirilebilir Hareketler:** Tüm isteğe bağlı komut dosyaları NVDA'nın Girdi Hareketleri iletişim kutusunda `BOA (Better Office Accessibility)` altında doğrudan atanabilir.

#### 4. Belge Öğeleri Ayrıştırıcı (`NVDA+E`, ardından `E`)
NVDA'yı dondurmadan belge öğelerini taramak, keşfetmek, gezinmek ve değiştirmek için engellemesiz bir Word çalışma istasyonu.

* **20 Öğe Türü (`Alt+E`):** **Açıklamalar**, **Düzeltmeler (Değişiklikleri İzle)**, **Dipnotlar**, **Sonnotlar**, **Yer İşaretleri**, **Başlıklar / Üst Başlıklar**, **Tablolar**, **Köprüler**, **Alanlar**, **Form Alanları**, **İçerik Denetimleri**, **Çizim Şekilleri (Kayan)**, **Satır İçi Şekiller (Metin Katmanı)**, **Çerçeveler**, **Bölümler**, **Yazım Hataları**, **Dilbilgisi Hataları**, **Matematik Denklemleri**, **Alıntılar ve Kaynakça** ile **Resim Yazıları (Şekiller ve Tablolar)** öğelerini inceleyin.
* **5 Arama Kapsamı (`Alt+S`) ve Artımlı Yükleme:** **Seçim / İmleç Alanı** (veya çevreleyen paragraf), **Tüm Belge**, **Geçerli Sayfa**, **İmleçten Belgenin Sonuna** veya **Belgenin Başından İmlece** kapsamlarını tarayın. Büyük belgeler duyarlı gruplar halinde taranır ve isteğe bağlı olarak ek öğeleri getirmek için **Load More (`Alt+L`)** düğmesi sunar.
* **Liste Görünümü ve Akıllı Ağaç Görünümü (`Alt+V`):** Word'ü yeniden taramadan düz **List view** ve türe duyarlı **Tree view** arasında anında geçiş yapın—Başlıklar için iç içe H1–H9 anahat düzeyleri, Dipnotlar/Sonnotlar için taşma rozetli `Page X` çapa klasörleri, Açıklamalar için genişletilebilir yanıtlara sahip Etkin ve Çözümlenmiş klasörleri, Alıntılar için Doğrulanmış ve Çözümlenmemiş kaynakça durumu, Şekiller için Eksik Alternatif Metin ve Alternatif Metni Var / Metin Kutuları, Tablolar için Düzenli ve Düzensiz yapı ile Düzeltmeler, Köprüler, Yer İşaretleri, Resim Yazıları, Alanlar, İçerik Denetimleri ve Denklemler için gruplandırılmış kategoriler dahil.
* **Zengin Meta Veri Önizlemesi (`Alt+P`):** Öğeye özgü ayrıntıları bir bakışta okuyun—doğrusal Matematik Denklemleri ve çevreleyen bağlam, Alıntılar için kaynakça kaynağı doğrulaması ve cümle bağlamı, Resim Yazıları için bitişik şekil/tablo kontrolleri, Bölüm sayfa yapısı (cm cinsinden kenar boşlukları, kağıt boyutu, yönlendirme, kesme türü), Form Alanı durumu/yardım istemleri, İçerik Denetimi türleri ve işaretli durumları, Şekil/Çerçeve boyutları, yazım önerileri ve dilbilgisi hataları için Microsoft Düzenleyici inceleme rehberliği gibi.
* **Yerinde Eylemler ve Kısayollar:**
    - **Gezinme ve Okuma:** **`Enter`** veya **`Alt+G`** (Word'deki öğeye *Go To* veya Ağaç Görünümünde klasörü aç/kapat), **`Ctrl+Tab` / `F6`** (filtreler ve sonuçlar arasında geçiş yap), **`Space`** (tam metni/klasör durumunu seslendir), **`Ctrl+Space`** (en son açıklama yanıtını seslendir), **`Alt+C`** (*Copy All* özeti), **`Escape`** (*Close*).
    - **Düzenleme ve Eylemler:** **`Alt+O` / `Ctrl+O`** (*Open Link*), **`Alt+N` / `F2`** (*Rename Bookmark*), **`Alt+A`** (yazım düzeltmesini *Apply* veya düzeltmeyi *Accept*), **`Alt+J`** (düzeltmeyi *Reject*), **`Alt+T` / `Ctrl+T`** (şekillerde *Edit Alt Text*), **`Alt+R`** (açıklamaya *Reply*), **`Alt+M` / `Ctrl+M`** (açıklamalarda veya düz dipnotlarda/sonnotlarda *Modify Text*), **`Alt+U` / `Ctrl+U`** (açıklamalarda *Modify Author*) ve **`Alt+D` / `Delete`** (desteklenen öğeleri *Delete* veya düzeltmeler için reddetme onayı).

### Altyapı ve Teknik Mekanizmalar

#### Komut Ön Eki Modu (The Command Prefix Mode)
Diğer NVDA eklentileriyle tuş vuruşu çakışmalarını önlemek için BOA bir **Komut Ön Eki Modu** kullanır:

1. Komut Moduna girmek için etkinleştirme kısayol tuşuna basın. Tiz bir bip sesi duyacaksınız. Varsayılan NVDA artı E'dir.
2. Belirli bir özelliği tetiklemek için ikincil bir tuşa basın.
3. Geçersiz bir tuşa basarsanız bir hata bip sesi duyacaksınız.

#### Özelleştirme ve Ayarlar Paneli
* BOA özellikleri tamamen modülerdir ve istendiği zaman etkinleştirilebilir veya devre dışı bırakılabilir. Tek tek özellikleri açmak veya kapatmak için `NVDA Menu -> Preferences -> Settings -> BOA Office Enhancements` yoluna gidin.
* **Akıllı Hızlandırıcı Tuşlar:** Paneldeki her bir ayar, matematiksel olarak benzersiz bir `Alt+Key` hızlandırıcı kısayoluna sahiptir. Örneğin, Excel grubuna anında atlamak için `Alt+E`, PowerPoint için `Alt+P` ve Word için `Alt+W` tuşlarına basın.
* Ayarlar bağımsız bir JSON dosyasına (`boa_settings.json`) güvenli bir şekilde kaydedilir, böylece temel NVDA yapılandırmanızın asla bozulmaması sağlanır.
* Microsoft Office gelecekte bir erişilebilirlik hatasını resmi olarak düzeltirse, eklentinin geri kalan işlevselliğini kaybetmeden BOA'nın belirli geçersiz kılma kancasını güvenli bir şekilde devre dışı bırakabilirsiniz.
* **Girdi Hareketleri Özelleştirmesi:** Tüm Office uygulamalarındaki tüm özellikler yerel NVDA Girdi Hareketleri iletişim kutusunda açıkça kullanıma sunulmuştur ve her klavye kısayolunu özelleştirmeniz için size tam özgürlük tanır.

#### Güvenlik ve Entegrasyon Sınırları
* Pano enjeksiyonları, verilerin diğer uygulamalara sızmasını önlemek için pencere ön plan işlem kimliklerini (process IDs) sıkı bir şekilde doğrular.
* Excel, Word ve PowerPoint genelindeki özel kısayol tuşları, NVDA'nın Girdi Hareketleri iletişim kutusunda `"BOA (Better Office Accessibility)"` kategorisi altında sunulur.

---

## 📋 Gereksinimler

* **NVDA:** Sürüm 2026.1.0 veya üzeri (2026.3.1 sürümüne kadar test edilmiştir).
* **Uygulamalar:** Microsoft Excel, Microsoft Word ve Microsoft PowerPoint.

---

## 💾 Kurulum

1. En son `.nvda-addon` sürüm dosyasını indirin veya yerel NVDA Eklenti Mağazası içinde bulun.
2. Dosyadan kurulum yapıyorsanız dosyayı açın veya `NVDA's Add-on Store -> Install from external file` seçeneğini kullanın.
3. NVDA'yı yeniden başlatın.

---

## 🛠️ Değişiklik Günlüğü (Changelog)
### Sürüm 3.0.0
#### Yeni Özellikler
* **Word: Belge Öğeleri Ayrıştırıcı (`NVDA+E`, ardından `E`):** Açıklamalar, İzlenen Düzeltmeler, Dipnotlar, Sonnotlar, Yer İşaretleri, Başlıklar, Tablolar, Köprüler, Alanlar, Form Alanları, İçerik Denetimleri, Kayan ve Satır İçi Şekiller, Çerçeveler, Bölümler, Yazım Hataları, Dilbilgisi Hataları, Matematik Denklemleri, Alıntılar ve Kaynakça ile Resim Yazıları dahil olmak üzere **20 Word belge öğesi türünü** taramak, göz atmak ve düzenlemek için hızlı, duyarlı bir çalışma istasyonu. 5 arama kapsamı, toplu yükleme (**Load More**, `Alt+L`), zengin önizlemeler ve yerinde eylemler (öğeye atlama, bağlantıları açma, yer işaretlerini yeniden adlandırma, yazım düzeltmelerini uygulama, alternatif metni düzenleme, açıklamaları yanıtlama/düzenleme ve düzeltmeleri kabul etme/reddetme) içerir.
* **Word: Dipnotlar, Sonnotlar ve Açıklamalar Motoru (`NVDA+E`, ardından `N`, `Shift+N`, `C`, `\`):**
    - **Ayrı Karakter ve Sürekli Okuma:** Dipnotların, Sonnotların ve Açıklamaların karakter/sözcük gezinmesi sırasında mı, Tümünü Oku (Say All) / satır / paragraf okuma sırasında mı yoksa her ikisinde de mi okunacağını seçin—isteğe bağlı hafif çerçeveleme tonları (**600 Hz** başlangıç / **400 Hz** bitiş) ve çözümlenmiş açıklamaları yoksayma denetimleriyle birlikte.
    - **İsteğe Bağlı Okuma ve Akıllı Görüntüleyiciler:** İmlecinizdeki tüm ayrıntıları duymak için `N` (dipnot), `Shift+N` (sonnot) veya `C` (açıklama) tuşuna tek dokunun; düz notları düzenlemek, açıklama konularını yönetmek veya NVDA 2026.3+ sürümünde erişilebilir **Browse Mode** görüntüleyicisinde zengin notlara (tablolar, resimler, denklemler, listeler ve bağlantılar içeren) göz atmak için çift dokunun.
    - **Sayfa Taşması ve Güvenli Düzenleme:** Dipnotların ve sonnotların sayfalar arasında nerede durduğunu veya taştığını gösterir, karmaşık notları yanlışlıkla düz metin üzerine yazmalardan korur ve Word'e atlamanıza (**Edit in Word**, `Alt+W`) ve `NVDA+E`, ardından `\` ile doğrudan tam okuma noktanıza geri dönmenize olanak tanır.
    - **Özelleştirilebilir Hareketler:** Tüm komutlara NVDA'nın Girdi Hareketleri iletişim kutusunda `BOA (Better Office Accessibility)` altında özel kısayollar atanabilir.
* **Liste Görünümü ve Ağaç Görünümü Sunumları (`Alt+V`):** Öğeler Ayrıştırıcı, Not Düzenleyici (`Page X` klasörleri) ve Açıklama Düzenleyici (açıklama yanıt konuları) genelinde hatırlanan bir **List view / Tree view** geçişi eklendi; `Ctrl+Tab` / `F6` bölme geçişi ve görünümler güncellendiğinde sıfır odak atlaması ile birlikte.

#### UX/UI ve Uyumluluk İyileştirmeleri
* **Genişletilmiş Word Ayarlar Sekmesi:** Eski tek dipnot açılır menüsü; Öğeler Ayrıştırıcı, türe göre karakter/sözcük gezinmesi, Say All sürekli okuma, açıklama filtreleme ve isteğe bağlı kısayol tuşları için ayrı ayarlarla değiştirildi—önceki BOA ayarlarınızı otomatik olarak korur.
* **Geliştirilmiş Word 365 ve Klasik Word Güvenilirliği:** Özelliklerin hem Modern Microsoft 365 hem de Klasik Word'de tutarlı bir şekilde çalışması için **Belge Analizörü** ve açıklama okuma genelinde Word belge erişimi güçlendirildi.
* **NVDA 2026.3.1 Desteği:** NVDA 2026.3.1 için uyumluluk test edildi ve güncellendi.

### Sürüm 2.0.1
#### UX/UI İyileştirmeleri
* **Sekmeli Ayarlar İletişim Kutusu: [Vision Assistant Pro'dan ilham alınmıştır]** BOA Ayarlar Paneli, `wx.Notebook` kullanılarak erişilebilir sekmeler (&Excel, &Word ve &PowerPoint) halinde yeniden düzenlendi; bu da ekran okuyucu gezinmesini büyük ölçüde iyileştirdi ve uzun kaydırma listelerini ortadan kaldırdı.
* **NVDA 2026.2 Uyumluluğu:** NVDA 2026.2 için uyumluluk test edildi ve sağlandı.

### Sürüm 2.0.0
#### Yeni Özellikler
* **PowerPoint: Tam Belge Analizörü (Deneysel) (`NVDA+E`, ardından `D`):** NVDA'nın konuşma motorunu dondurmadan tüm sunumu haritalayan son derece gelişmiş, arka planda işlenen bir erişilebilirlik aracıdır. Derinlemesine gezilebilir bir Sanal İçindekiler Tablosu sağlar, Okuma Sırası Uyuşmazlıklarını (Görsel Sıra ile Z-Sırası karşılaştırması) algılar, "Metin Duvarı" (Wall of Text) slaytlarını işaretler ve SmartArt ile Veri Tabloları gibi karmaşık nesneleri haritalar.
* **PowerPoint: Slayt Düzeni Analizörü (Deneysel) (`NVDA+E`, ardından `L`):** Tamamen sorunsuz ve duyarlı bir ekran okuyucu deneyimi sağlamak amacıyla uzamsal düzenini ve erişilebilirlik kısıtlamalarını anlamak için o anda etkin olan slaydınızı anında tarar. Yani burada, Excel'in sayfa düzeni analizörüne benzer şekilde geçerli slayt hakkında ayrıntılar alırsınız.
* **PowerPoint: Toplu Slayt Düzenleyici (Deneysel) (`NVDA+E`, ardından `X`):** Excel özelliğine benzer şekilde, artık tamamen erişilebilir bir iletişim kutusu kullanarak birden çok PowerPoint slaydını tek seferde anında yeniden sıralayabilir, taşıyabilir ve düzenleyebilirsiniz.
* **PowerPoint: Şekil Hareketi Ses Modu (Deneysel):** PowerPoint tuvaline 3B Uzamsal Ses ipuçları getirir. Bir nesneyi hareket ettirirken yönünü ve sınır limitlerini belirten işitsel geri bildirim sağlayarak uzamsal farkındalığı büyük ölçüde artırır. Belirtildiği gibi bu deneyseldir ve iyileştirmek için geri bildirimler beklenmektedir.
* **Word: Biçimlendirme Denetçisi (`NVDA+E`, ardından `F`):** Görsel standartları sağlamak için Word belgenizi biçimlendirme tutarsızlıklarına karşı tarar.
* **Word: Belge Analizörü (`NVDA+E`, ardından `D`):** Word belgenizin yapısal genel görünümünü anında açın. *(Paul'e özel bir takdir ve teşekkür notu: Bu özellik doğrudan onun harika "Word Access" eklentisinden ilham almıştır. Bu alandaki temel çalışmaları için kendisine derinden minnettarız!)*
* **Word: Otomatik Dipnot Seslendirici:** Özel BOA ayarlarınıza bağlı olarak, siz okurken dipnotlar artık otomatik olarak satır içi seslendirilecektir. *(Not: Sonnotlar ve açıklamalar için destek gelecekteki bir sürümde planlanmaktadır).*
* **Excel: Gelişmiş Düzenleyici (Erişilebilir Formül Düzenleyici):** Devasa formülleri değiştirmek için tam anlamıyla ezber bozan bir araç.
    - **Tek Dokunuş `NVDA+E`, ardından `F2`:** Etkin hücrenin ham formül dizesini anında seslendirir (veya "No formula" duyurusunu yapar).
    - **Çift Dokunuş `NVDA+E`, ardından `F2`:** Devasa, iç içe geçmiş formülleri güvenle değiştirmek için tamamen erişilebilir, çok satırlı bir düzenleyici açar. Yerel `Enter` tuşu kolay okuma için satır sonları ekler ve `Ctrl+Enter` formülü Excel'e geri kaydeder.
    - *Güvenlik Kontrolleri:* Sayfanızı bozmadan önce sözdizimi hatalarını güvenle yakalar ve bir formül bozulursa sizi anında uyarmak için hesaplama sonrası hataları (`#NAME?` veya `#DIV/0!` gibi) algılar.
* **Excel: Formül Denetimi ve Değerlendirme:** Etkileyenleri (Precedents) ve Etkilenenleri (Dependents) güvenilir bir şekilde izlemek için özel kısayollar (`NVDA+E`, ardından `Shift+P` ve `NVDA+E`, ardından `Shift+D`) eklendi. Dahası, Excel'in yerel "Formülü Değerlendir" (Evaluate Formula) iletişim kutusu artık tamamen erişilebilir durumda; hesaplama adımlarında ilerledikçe NVDA değerlendirilen sonuçları otomatik olarak okur!
* **Excel: Hücre İzleyicisi Pro Yükseltmeleri:** 
    - **Yuva Yöneticisi İletişim Kutusu (`NVDA+E`, ardından `Alt+M`):** Etkin olarak izlenen tüm hücrelerinizi listeleyen bir iletişim kutusu açar. Birine anında atlamak için `Enter` tuşuna basın.
    - **Geri Dön (`NVDA+E`, ardından `\`):** Bir yuvayı kontrol ettikten sonra sizi anında önceki çalışma hücrenize geri ışınlar.
    - **Doğrudan Yuvaya Atla (`Alt` + `Slot Number`):** Ön eki tamamen atlayın ve atanan bir hücre yuvasına anında atlayın.
* **Girdi Hareketleri Özelleştirmesi:** Tüm Office uygulamalarındaki tüm özellikler yerel NVDA Girdi Hareketleri iletişim kutusunda açıkça kullanıma sunulmuştur ve her klavye kısayolunu özelleştirmeniz için size tam özgürlük tanır.

#### UX/UI İyileştirmeleri
* **Birleşik Göz Atılabilir Raporlar:** Eklenti genelinde birleşik bir HTML raporlama sistemi benimsedik. Excel Koşullu Biçimlendirme Seslendirici, Düzen Analizörleri ve Belge Analizörleri gibi özellikler artık yalnızca devasa metin bloklarını konuşmakla kalmıyor; sonuçları artık yerel, gezilebilir bir HTML penceresinde açılıyor ve verileri kendi hızınızda incelemenize olanak tanıyor.
* **Excel: Geliştirilmiş Etkilenenler/Etkileyenler İzleme:** Excel'in yerel formül izleme kısayolları (Doğrudan Etkileyenler için `Ctrl+[` ve Doğrudan Etkilenenler için `Ctrl+]`) için konuşma çıktısı büyük ölçüde iyileştirildi. NVDA artık tam olarak hangi hücrelerin seçildiğini açıkça seslendirecektir.
* **Excel: Birleştirilmiş Hücre Desteği:** Birleştirilmiş hücreler artık boşluk atlayan hücre izleyici tarafından doğru şekilde algılanıyor ve açıkça seslendiriliyor.

#### Hata Düzeltmeleri
* **Word: Liste Öğesi Çift Okuma:** NVDA'nın belirli Word görünümlerinde paragraf liste öğelerini çift okuması hatasını düzeltmek için geçici bir yama uygulandı.
* **Excel: Hücre İzleyicisi Yerelleştirme Hatası:** Son çeviri yerelleştirme güncellemelerinin neden olduğu temel izleme hataları çözüldü.

### v1.6.1 Sürümündeki Yenilikler
* **Derinlemesine Dosya Yerelleştirmesi**: %100 yerelleştirme kapsamı sağlamak için Excel iyileştirme modüllerinin (Sayfa Düzeni Analizörü ve Hızlı Sayfa Taşıyıcı gibi) derinliklerindeki eksik dize çevirileri düzeltildi.
* **Genişletilmiş Çeviri Desteği**: Sisteme 7 yeni dil eklendi (Türkçe, Lehçe, Korece, Ukraynaca, Çekçe, Urduca ve Pencapça). 
  *(Not: Bu çeviriler yapay zeka tarafından oluşturulmuştur, bu nedenle bazı küçük çeviri hataları veya yanlışlıklar bulunabilir.)*

### v1.6.0
* **Kapsamlı Çeviri Desteği**: Eklenti artık 17 küresel dil desteğiyle tamamen yerelleştirilmiştir. 
  *(Not: Bu çeviriler yapay zeka tarafından oluşturulmuştur, bu nedenle bazı küçük çeviri hataları veya yanlışlıklar bulunabilir.)*
* **Sıkı Kod Yönetişimi**: Kod tabanının tamamına GPL-2.0 telif hakkı üstbilgileri uygulandı.

### Sürüm 1.5.0 
#### Yeni Özellikler
##### Veri Sonu Radarı (End of Data Radar)
Büyük elektronik tablolarda gezinirken boş bir hücrenin bir listenin sonuna ulaştığınız anlamına mı geldiğini yoksa verilerde yalnızca bir boşluk mu olduğunu anlamak zor olabilir. **Veri Sonu Radarı**, boş alanda körü körüne ok tuşlarıyla gezinmekten sizi kurtarmak için akıllı bir çevre kontrolü görevi görür.
Boş bir hücreye her geçtiğinizde BOA, hareket yönünüzdeki kalan hücreleri anında tarar. Kesinlikle hiç veri kalmamışsa proaktif olarak şunu seslendirir:

* *"No more data below"*
* *"No more data above"*
* *"No more data to the right"*
* *"No more data to the left"*

**Yapılandırma Seçenekleri:**
Bu özelliği `NVDA Preferences -> Settings -> BOA Office Enhancements` aracılığıyla yapılandırabilirsiniz. Elektronik tablolar gizli karmaşıklıklar (görünmez formüller veya daraltılmış satırlar gibi) içerebileceğinden radar üç çalışma modu sunar:

1. **Off**: Radarı tamamen devre dışı bırakır.
2. **Strict Memory Check (CountA) [Default]**: En güvenli ve en hızlı yaklaşımdır. Elektronik tablonun ham belleğini kontrol eder. Altınızda *herhangi bir şey* algılarsa (gizli satırlar, metin, sayılar veya görünmez formüller dahil), yanlış alarmları önlemek için tamamen sessiz kalır. Yalnızca sayfanın geri kalanı matematiksel olarak %100 boş olduğunda "No more data" duyurusunu yapar.
3. **Visible Data Only (Math Engine)**: Karmaşık sayfalar için tasarlanmış son derece gelişmiş bir motordur. Gizli satırları ve görünmez formülleri (ör. `=""`) akıllıca filtreler. Yalnızca yolunuzda gerçek, görünür sayılar veya metinler kalmışsa sessiz kalır.

### Sürüm 1.4 - 2026-06-12
#### Yeni Özellikler
* **Hücre İzleyicisi:** Belirli hücreleri bellek yuvalarına eşlemek için komut yollarını kullanın. Atanan sayısal yuvayı kullanarak istediğiniz zaman geri dönebilir ve bunları okuyabilirsiniz.
* **Sürekli İzleme:** Yuvalara atanan hücreler arka planda otomatik olarak izlenir. Excel yeniden hesaplama veya hücre düzenlemesi tetiklerse BOA yeni değeri anında seslendirir. Komut yuvaları aracılığıyla manuel olarak açıp kapatın veya tümünü temizleyin.

#### Hata Düzeltmeleri

### Sürüm 1.3.0 — 2026-06-05
*Nihai sürüm.*

#### Yeni Özellikler
* **Sayfa Düzeni Analizörü:** Güçlü düzen tarama altyapısı eklendi. Keşfedilen veri bloklarını önbelleğe alırken Çalışma Sayfası Korumasını, etkin Sütun Filtrelerini, Gizli Çalışma Sayfası Sekmelerini ve gizli mutlak sınırları anında algılar.
* **Rehberli Veri Bloğu Gezinmesi:** Analiz sonrası gezinme, boş hücreleri sorunsuz bir şekilde atlayarak ana veri kümeleri arasında anında imleç ışınlamalarına olanak tanır.
* **Koşullu Biçimlendirme Seslendirici:** Excel'in Koşullu Biçimlendirme kuralları tarafından değiştirilen hücrelerin dinamik rengini, yazı tipi stilini ve arka plan gölgesini otomatik olarak algılar ve okur.
* **Açık Ayar Hızlandırıcıları:** NVDA mimarisine sıkı sıkıya uymak için BOA Ayarları GUI'si tamamen yenilendi. Artık her özellik onay kutusu küresel olarak benzersiz bir `Alt+Harf` kısayoluna sahiptir; bu da klavye döngüsünü önler ve ilk harfle gezinme hatalarını ortadan kaldırır.

#### Hata Düzeltmeleri
* **Mutlak Kenar Sınırı Algılama:** Etkin veri bloğunun çok uzağında olsalar bile gizli satırların/sütunların algılanmasını garanti etmek için yerel COM `UsedRange` kenar kontrolleri mutlak 1B matematiksel sınır kontrolleriyle (`Row 1048576` ve `Column 16384`) değiştirildi.
* **Tembel COM Özelliği Güvenli Çıkışları:** Milyonlarca bitişik gizli yapıyı değerlendirirken NVDA iş parçacığı donmalarını önlemek için COM özellik döngüleri sağlamlaştırıldı.

### Sürüm 1.2.0 — 2026-06-03
*Nihai sürüm.*

#### Yeni Özellikler
* **Uygulama Başlatma Önbelleğe Alma:** Büyük mimari yenileme. Çekirdek modüller artık tam olarak Office uygulamalarına odaklandığınızda gecikmeli yükleniyor (lazy-loaded); bu da önyükleme gecikmesini ortadan kaldırıyor, yeniden adlandırma iletişim kutularındaki 'unknown' nesne odaklanma aksaklığını tamamen çözüyor ve çok dosyalı kod tabanı yapısını koruyor.
* **Geliştirilmiş Hücre İzleyici (1B COM Matematiği):** Gizli hücre boşluğu algılama mantığı yalnızca tek boyutlu kesitleri (`current_col` veya `current_row`) değerlendirecek şekilde yeniden yazıldı. Bu, COM hesaplama yükünü 16 milyondan fazla hücre azaltarak gizli aralıkların üzerinden atlarken oluşan gezinme donmalarını anında ortadan kaldırır.
* **İşlem Belleği Silme:** Kullanıcının Excel'i kapatıp yeniden açtığını algılamak için Excel Pencere Tanıtıcısı (`Hwnd`) izleme uygulandı. Bu, eski genel durum belleğini etkin bir şekilde siler ve yeni bir "Book1" açarken oluşan yanlış "Sheet hidden" duyurusunu tamamen çözer.

#### Hata Düzeltmeleri
* **Çift Seçim Duyurusu:** Güvenilmez eşzamansız `winUser.getKeyState` işlevinden uzaklaşıldı ve Shift+Ok tuşlarını kullanırken çift duyuruları mükemmel şekilde bastırmak için `api.getLastInputGesture()` uygulandı.
* **Sınır Algılayıcı Devre Dışı Bırakma:** NVDA yerel gezinme kararlılığını korumak için Proaktif Sınır Algılayıcı devre dışı bırakıldı ve tamamen boşluk atlayan izleyiciye geri dönüldü.

### Sürüm 1.1.0 — 2026-05-30
*Nihai sürüm.*

#### Yeni Özellikler
* **Ayarlar GUI'si:** Özellikleri kolayca açıp kapatmak için `NVDA -> Preferences -> Settings` içine yerel bir BOA Office Enhancements paneli eklendi.
* **SafeRichEdit Kancası:** Office 2024'teki RichEdit denetimleriyle etkileşime girerken sessiz NVDA çökmelerini önler.
* **Özelleştirilebilir Kısayol Tuşları:** Tüm BOA kısayol tuşları artık "Better Office Accessibility" kategorisi altında NVDA'nın Girdi Hareketleri iletişim kutusunda tamamen kullanıma sunuldu.
* **Excel: Gizli Satır/Sütun Atlama Algılama:** Gizli satırların veya sütunların üzerinden geçerken proaktif olarak seslendirir, filtrelenmiş verileri asla kaçırmamanızı sağlar. Ayarlardan açılıp kapatılabilir.

#### Hata Düzeltmeleri
* **İş Parçacığı Güvenliği (Thread Safety):** Arka plan işlemleri sırasında ekran okuyucunun asla takılmamasını sağlamak için tüm engelleyici gecikmeler (`time.sleep`) kaldırıldı ve engellemesiz NVDA eşzamansız geri çağırmalarıyla değiştirildi.

### Sürüm 1.0.0 — 2026-05-24
*İlk genel sürüm.*

#### Yeni Özellikler
* **Excel: Toplu Sayfa Düzenleyici:** Tamamen erişilebilir bir iletişim kutusu kullanarak birden çok sayfanın sırasını tek seferde anında değiştirin.
* **Excel: Hızlı Sayfa Taşıyıcı:** Klavye komutları aracılığıyla etkin sayfayı sola, sağa, başa veya sona taşıyın.
* **Excel: Erişilebilir Sayfa Yeniden Adlandırma:** Erişilemeyen yerel yeniden adlandırma alanını yakalar ve güvenilir erişilebilir bir iletişim kutusuyla değiştirir.
* **Excel: Akıllı Seçim İzleme:** Çok hücreli aralık seçimlerini ve seçim kaldırmalarını doğru şekilde seslendirir.
* **PowerPoint: Erişilebilir Renk Seçiciler:** NVDA'nın Özel Renk iletişim kutusu içindeki RGB ve Hex değerlerini doğru şekilde okumasını sağlar.
* **PowerPoint: Standart Renk Izgarası Desteği:** Erişilemeyen renk altıgen ızgarasından gizli Hex kodlarını okumak için ok tuşu gezinmesini yakalar.

---

## 🙏 Emeği Geçenler ve Teşekkürler (Credits & Acknowledgments)

* **Paul (`paulber19`) — *Word Access* (`wordAccessEnhancement`, GPL-2.0):** BOA'nın **Word Belge Analizörü** ve **Word Belge Öğeleri Ayrıştırıcı** özelliklerine ilham veren temel Word nesne özelliği ve numaralandırma kavramları için özel teşekkürler.
* **Vision Assistant Pro:** BOA'nın Ayarlar panelindeki (`&Excel`, `&Word`, `&PowerPoint`) erişilebilir sekmeli Not Defteri düzenine ilham verdiği için teşekkür ederiz.
* **Test Kullanıcıları ve Geri Bildirim Katkıda Bulunanlar:** Gerçek dünya geri bildirimleri, hata raporları ve önerileriyle BOA'yı şekillendirmeye ve geliştirmeye yardımcı olan NVDA kullanıcılarına ve topluluk test uzmanlarına içten teşekkürler.