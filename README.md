[README.md](https://github.com/user-attachments/files/36041561/README.md)
# PPTX Sayacı

Ders çekimlerine hazırlanırken her öğretmenin klasöründe kaç sununun çekim beklediğini takip etmem gerekiyordu. PPTX Sayacı’nı bu kontrolü otomatikleştirmek için geliştirdim. Uygulama, bilgisayardaki veya yerel ağdaki klasörleri tarar ve her klasörün güncel sunu sayısını Google E-Tablolar’da seçilen hücreye yazar.

**Windows:** PowerShell ve Windows Forms · **macOS:** Swift, AppKit ve WebKit · **Tablo entegrasyonu:** Google Apps Script

## Bir dakikada örnek

Bir öğretmenin `Matematik` klasörünü, `Slayt Takip` sayfasındaki `B2` hücresiyle eşleştirdiğimizi düşünelim. Her uygun sunu dosyası, içindeki slayt sayısından bağımsız olarak **bir** sayılır.

| Matematik klasöründeki dosya | Sayıma katkısı | Gerekçe |
| --- | ---: | --- |
| `Denklemler.pptx` | 1 | Çekim bekleyen sunu |
| `Geometri/Üçgenler.pptx` | 1 | Alt klasördeki sunu |
| `~$Denklemler.pptx` | 0 | PowerPoint’in geçici dosyası |
| `Çekildi/Oran.pptx` | 0 | Tamamlanan çekimlerin klasörü |
| `Soru Bankası/Açılar.pptx` | 0 | Adında “soru” geçen alt klasör |

**Beklenen sonuç:** Tarama sonunda `Slayt Takip!B2` hücresine **2** yazılır. `Denklemler.pptx` dosyasını `Çekildi` klasörüne taşıyıp yeniden taradığınızda aynı hücre **1** olarak güncellenir.

## Nasıl çalışır?

1. **Eşleştirme:** Her kayıt için bir etiket, taranacak klasör, hedef sayfa ve hücre seçilir. Böylece aynı tablodaki farklı hücreler ayrı öğretmenleri veya dersleri takip edebilir.
2. **Yerel tarama:** Uygulama alt klasörleri dolaşır ve `.pptx` dosyalarını sayar. `~$` ile başlayan dosyaları, adı `çekildi` olan alt klasörleri ve adında `soru` geçen alt klasörleri atlar.
3. **Tabloya aktarım:** Masaüstü uygulaması Apps Script’e hedef sayfa, hücre, dosya sayısı ve doğrulama anahtarını gönderir. Sunular bilgisayarda veya ağ paylaşımında kalır. Apps Script, anahtarı ve gönderilen değerleri kontrol edip sayıyı hedef hücreye yazar.

Tarama elle veya belirlenen aralıklarla çalıştırılabilir. Bir sonuç beklediğinizden farklıysa tarama günlüğünden hangi dosyaların sayıldığını ve hangi klasörlerin atlandığını görebilirsiniz. Klasör ve hücre eşleştirmeleri JSON olarak dışa ve içe aktarılabilir.

## Kurulum ve ilk tarama

1. Depoyu indirin ve dosyaları aynı klasöre çıkarın.
2. **Windows’ta** [Baslat.bat](Baslat.bat) dosyasını çalıştırın. **macOS’ta** Xcode Command Line Tools gerekir. Kurulu değilse Terminal’de `xcode-select --install` komutunu çalıştırın. Kurulum tamamlandığında proje klasöründe `bash Baslat_Mac.command` komutuyla uygulamayı açın. Başlatıcı, ilk açılışta Swift uygulamasını derler.
3. Kendi Google E-Tablonuzda **Uzantılar → Apps Script** menüsünü açın. [GoogleAppsScript.gs](GoogleAppsScript.gs) içeriğini betik düzenleyicisine kopyalayıp kaydedin. Betiği **web uygulaması** olarak dağıtın. Dağıtım, hedef tabloya yazabilmeli ve masaüstü istemcisinden gelen istekleri kabul edebilmelidir.
4. Dağıtımın `/exec` ile biten adresini masaüstü uygulamasının bağlantı ayarlarına girin. E-tabloyu yenileyin ve **PPTX Sayacı → API anahtarını ayarla** menüsünden uygulamadaki anahtarı kaydedin. İki tarafta aynı, en az 32 karakterlik anahtar kullanılmalıdır.
5. İlk deneme için tabloda `Slayt Takip` adlı bir sayfa oluşturun. Uygulamaya bir örnek klasör ekleyin, hedef olarak bu sayfadaki boş `B2` hücresini seçin ve taramayı başlatın. Yukarıdaki örnekle hem klasör filtrelerini hem de tabloya yazmayı kontrol edebilirsiniz.

## Kaynak kodda nereden başlamalı?

| Bileşen | İncelenecek dosya | Sorumluluğu |
| --- | --- | --- |
| Windows istemcisi | [PPTX_Sayaci.ps1](PPTX_Sayaci.ps1) | Windows Forms arayüzü, klasör taraması ve sonuçların gönderimi |
| macOS istemcisi | [PPTX_Sayaci_Mac.swift](PPTX_Sayaci_Mac.swift) | Dosya sistemi erişimi, tarama ve web arayüzüyle iletişim |
| macOS arayüzü | [PPTX_Sayaci_UI.html](PPTX_Sayaci_UI.html) | Eşleştirme yönetimi, tarama sonuçları ve günlük görünümü |
| Google E-Tablolar bağlantısı | [GoogleAppsScript.gs](GoogleAppsScript.gs) | Gelen isteğin doğrulanması ve hedef hücrenin güncellenmesi |

**Lisans:** [The Unlicense](LICENSE)

<img width="1916" height="913" alt="Ekran Resmi 2026-12-08 17 21 43" src="https://github.com/user-attachments/assets/2f6e82dd-f695-4c7e-b784-bffd2bc404a4" />
<img width="693" height="759" alt="Ekran Resmi 2026-12-08 17 22 10" src="https://github.com/user-attachments/assets/6308dfa9-4902-47e3-a24b-8317cd63f2ed" />
