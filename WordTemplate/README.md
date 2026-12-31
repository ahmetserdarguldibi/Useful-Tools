# Word için Denklem Önizleme

**[Windows için indir · 1.1.0 · MSI · 64 bit](https://github.com/ahmetserdarguldibi/Useful-Tools/releases/download/word-equation-v1.1.0/Denklem-Onizleme-x64.msi)**

İmlecin bulunduğu sayfadaki matematik ifadelerini Word denklemi olarak önizleyin. Dönüştürmek istediklerinizi seçip tek seferde uygulayın.

![Dört örnek ifade ve iki seçili denklemle önizleme tablosu](preview.png)

## Kurulum

1. Açık belgelerinizi kaydedip Word'ü kapatın.
2. Yukarıdaki bağlantıdan **Denklem-Onizleme-x64.msi** dosyasını indirip açın. Windows onay isterse dosyanın kaynağını kontrol edin.
3. Word'ü açın. **Giriş (Home) → Denklemler → Denklem Önizleme** düğmesini kullanın.

64 bit Windows, 64 bit masaüstü Word ve .NET Framework 4.8 gerekir. Kurulum mevcut Windows kullanıcısı içindir. Rust, PowerShell komutu veya makro izni gerekmez. Web, Mac ve 32 bit Word desteklenmez. Paket dijital imzasızdır. Windows yayıncı uyarısı gösterebilir. Kurumsal cihazlarda eklenti yükleme ilkeleri geçerlidir.

**Kaldırma** için Word'ü kapatın. Windows Ayarlar → Uygulamalar → Yüklü uygulamalar bölümünde **Denklem Önizleme - Word** öğesinden **Kaldır** seçeneğini kullanın.

**1.0.0 sürümünden güncellemek için** Word’ü kapatıp yeni MSI dosyasını açın. Eski sürümü önceden kaldırmanız gerekmez.

## 1.1.0 ile gelenler

- **Tabloları da tara** başlangıçta açıktır. Kapatınca hücrelerdeki denklemler listeden çıkar. Tekrar açınca önceki seçimleriniz korunur.
- Önizleme açıkken Word’de kaydırabilirsiniz. Önizleme penceresine döndüğünüzde ilgili ifade yeniden görünür. Sarı işaretler belgenin biçimini değiştirmeden ekrandaki denklemleri takip eder.
- **Sayfayı takip et** başlangıçta kapalıdır. Açarsanız kaydırmayı bıraktığınızda görünen sayfa taranır. **Tamam** yalnızca o anda listelenen sayfadaki işaretli ifadeleri dönüştürür.
- Dönüşümden sonra üç saniyelik bir bildirim görünür. Ayrıca onay vermeniz gerekmez.

## Kullanım

- Word'de metninize uygun LaTeX veya UnicodeMath giriş biçimini seçin. Metin seçmeden sayfanın gövdesine tıklayın.
- Düğmeye bastığınızda seçili adaylar ekranda sarıyla işaretlenir. Bir satıra tıklayarak metindeki yerini görün.
- Eklenti, önizlemeyi Word'ün kendi denklem motoruyla geçici bir belgede oluşturur. Önizlemesi oluşturulamayan satırlar atlanır. Kaynak belgeniz bir sunucuya gönderilmez.
- Normal metinler de aday olarak algılanabilir. İstemediğiniz satırların işaretini kaldırın. **Tamam** seçilenleri dönüştürür. **İptal** veya Esc belgeyi değiştirmez. **Ctrl+Z** ile dönüşümü topluca geri alın.

Örneğin ayrı bir satıra **x^2 + y^2 = r^2** yazıp deneyin. Satır içi ifadelerde $...$, $$...$$, \(...\) ve \[...\] ayraçları desteklenir. Alanlar, bağlantılar veya izlenen değişiklikler içeren metinler atlanabilir. Mevcut Normal.dotm şablonu ve makrolarınız korunur.

## English

[Download the Windows x64 installer](https://github.com/ahmetserdarguldibi/Useful-Tools/releases/download/word-equation-v1.1.0/Denklem-Onizleme-x64.msi). Save your documents, close Word, open the MSI, then restart Word. Select **Home → Denklemler → Denklem Önizleme**. The interface is in Turkish. Uncheck expressions to skip, choose **Tamam** to convert or **İptal** to cancel. Ctrl+Z undoes the conversion.

To upgrade from 1.0.0, close Word and run the new MSI. **Tabloları da tara** includes table cells by default. Enable **Sayfayı takip et** to refresh the list after scrolling pauses. Only checked expressions on the listed page are converted. A three-second notification confirms completion.

Requires 64-bit desktop Word on Windows and .NET Framework 4.8. The per-user installer is unsigned. Windows may display a publisher warning. No development tools are required. Remove **Denklem Önizleme - Word** in Windows Settings → Apps → Installed apps.

## Geliştiriciler

Kaynak koddan derlemek için 64 bit Windows PowerShell, Rust MSVC x64, Visual Studio C++ derleme araçları, .NET Framework 4.8, Office birlikte çalışma bileşenleri ve MSI üretimi için WiX Toolset 3.14.1 kullanılır. WiX bin klasörü için gerekirse package.ps1 dosyasına -WixBin parametresi verin.

~~~powershell
.\test.ps1
$testMsi = .\package.ps1 -Smoke | Select-Object -Last 1
.\test-package.ps1 -Package $testMsi
.\package.ps1
~~~

Deneme paketi ayrı COM kimlikleri kullanır. Kurulum, dosya bütünlüğü, simge yükleme ve kaldırma denetlenir. install.ps1 yalnızca kaynak koddan yerel geliştirme içindir. MSI ile aynı Word kaydını kullandığı için iki kurulumu birlikte kullanmayın.
