# AutomaticFormatting

Excel'de hücreleri yazdığınız metne göre boyutlandıran ve tabloları tek tuşla biçimleyen eklenti.

## Gereksinimler

- Windows
- 64 bit Excel. Kontrol etmek için: **Dosya > Hesap > Excel Hakkında**. Microsoft 365 ile denendi.

## Kurulum

1. [Releases](https://github.com/fidanci/AutomaticFormattingExcel/releases/latest) sayfasından `AutomaticFormatting64.xll` dosyasını indirin.
2. Dosyayı kalıcı bir klasöre koyun, örneğin `C:\Users\<adınız>\AutomaticFormatting`. Excel dosyayı her açılışta buradan yükler.
3. Dosyaya sağ tıklayıp **Özellikler**'i açın. Altta **Engellemeyi Kaldır** kutusu varsa işaretleyip **Tamam**'a basın. Excel, internetten indirilen ve engeli kaldırılmamış eklentileri açmaz.
4. Excel'de **Dosya > Seçenekler > Eklentiler**'i açın. Alttaki **Yönet** listesinde **Excel Eklentileri** seçiliyken **Git**'e basın.
5. **Gözat** ile dosyayı seçip **Tamam**'a basın.

Üst menüde **Otomatik Biçim** sekmesi görünür.

**Güncelleme:** **Otomatik Biçim > Güncelle**'ye basın. Yeni sürüm varsa sorar, indirir ve kurar. Sonra bütün Excel pencerelerini kapatıp yeniden açın. 0.1.0 sürümünde bu düğme yoktur: Excel'i kapatın, eski dosyanın üzerine yenisini koyun, 3. adımı yineleyin.

**Kaldırma:** 4. adımdaki pencerede eklentinin işaretini kaldırın. Excel'i kapattıktan sonra dosyayı silebilirsiniz.

## Kullanım

**Hücre boyutu:** Hücreye yazıp `Enter`'a basın. Sütun ve satır metne göre büyür ya da küçülür, çok uzun metin alt satıra kayar. Yapıştırılan bloklar boyutlandırılmaz.

**Tablo görünümü:** Tablonun içinde bir hücreye tıklayıp **Tabloyu Biçimle**'ye ya da `Ctrl+Shift+B`'ye basın. Başlık, kenarlık, hizalama ve boyutlar düzenlenir. Değerler ve sayı biçimleri değişmez.

| Ayar | Ne yapar | Başta |
| --- | --- | --- |
| Başlık Rengi | Tablo başlığının rengini seçer. | |
| Başlığı dondur | Tablo ekrana sığmıyorsa başlık satırı kaydırırken yerinde kalır. | Açık |
| Yazdıkça boyutlandır | Hücreleri siz yazdıkça boyutlandırır. | Açık |
| Satırları renklendir | Biçimlerken satırları bir açık bir koyu yapar. Kendi boyadığınız hücrelere dokunmaz. | Açık |
| Filtre okları | Biçimlerken başlığa filtre okları koyar. Toplam satırı olan tablolara eklenmez. | Açık |
| Kendiliğinden biçimle | Tablo yazdığınızda ya da yapıştırdığınızda düğmeye basmadan biçimler. | Kapalı |

**Tüm Sayfaları Biçimle:** Açık dosyanın bütün sayfalarındaki tabloları tek seferde biçimler. Önce sorar. Gizli, korumalı ve filtresi açık sayfaları atlar.

## Araçlar

- **Yazdırmaya Hazırla:** Bütün sütunları sayfa genişliğine sığdırır, başlığı her sayfada tekrarlar, sayfa numarası koyar.
- **Tekrarları Göster:** Bulunduğunuz sütunda birden fazla geçen değerleri renklendirir. Yeniden basınca rengi kaldırır.
- **Metinleri Düzelt:** Metin olarak gelmiş sayıları sayıya çevirir, baştaki ve sondaki boşlukları siler. Önce ne yapacağını gösterip sorar. Bir sütunu ancak içindeki her değer sayıysa çevirir. `007` gibi kodlar, başlığında "kod", "barkod", "no" gibi sözcükler geçen sütunlar ve 11 haneden uzun sayılar metin kalır.

## Geri alma

`Ctrl+Z` hem yazdıklarınızı hem eklentinin yaptıklarını geri alır. Sınırları:

- **Tabloyu Biçimle** ya da başka bir düğme çalıştıktan sonra, daha önceki yapıştırma ve elle biçimleme gibi işlemler geri alınamaz. Dar bir sütuna çok uzun metin yazıldığında da aynısı olur.
- Eklentinin geri aldığı bir adım `Ctrl+Y` ile yinelenemez.

## Derleme

.NET SDK 8 gerekir.

```powershell
dotnet build -c Release
dotnet test -c Release
```

Kurulum dosyası `src\AutomaticFormatting\bin\Release\net48\publish\AutomaticFormatting64-packed.xll` olarak oluşur.

## Lisans

[MIT](LICENSE)
