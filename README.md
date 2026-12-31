# AutomaticFormatting

Excel'de hücreleri yazdığınız metne göre boyutlandıran ve tabloları tek tuşla biçimleyen eklenti.

## Gereksinimler

- Windows
- Excel. 64 bit Microsoft 365 ile denendi. 32 bit Excel için de dosya var, ancak henüz 32 bit bir Excel'de denenmedi.

## Kurulum

1. [Releases](https://github.com/fidanci/AutomaticFormattingExcel/releases/latest) sayfasından Excel'inize uygun dosyayı indirin: 64 bit için `AutomaticFormatting64.xll`, 32 bit için `AutomaticFormatting32.xll`. Hangisi olduğu **Dosya > Hesap > Excel Hakkında** penceresinin en üstünde yazar.
2. Dosyayı kalıcı bir klasöre koyun, örneğin `C:\Users\<adınız>\AutomaticFormatting`. Excel dosyayı her açılışta buradan yükler.
3. Dosyaya sağ tıklayıp **Özellikler**'i açın. Altta **Engellemeyi Kaldır** kutusu varsa işaretleyip **Tamam**'a basın. Excel, internetten indirilen ve engeli kaldırılmamış eklentileri açmaz.
4. Excel'de **Dosya > Seçenekler > Eklentiler**'i açın. Alttaki **Yönet** listesinde **Excel Eklentileri** seçiliyken **Git**'e basın.
5. **Gözat** ile dosyayı seçip **Tamam**'a basın.

Üst menüde **Otomatik Biçim** sekmesi görünür.

**Güncelleme:** **Otomatik Biçim > Güncelle**'ye basın. Yeni sürüm varsa sorar, indirir ve kurar. Sonra bütün Excel pencerelerini kapatıp yeniden açın. 0.1.0 sürümünde bu düğme yoktur: Excel'i kapatın, eski dosyanın üzerine yenisini koyun, 3. adımı yineleyin.

**Kaldırma:** 4. adımdaki pencerede eklentinin işaretini kaldırın. Excel'i kapattıktan sonra dosyayı silebilirsiniz.

## Kullanım

**Hücre boyutu:** Hücreye yazıp `Enter`'a basın. Sütun ve satır metne göre büyür ya da küçülür, çok uzun metin alt satıra kayar. Yapıştırdığınız metinler sığmazsa sütunlar genişler. Excel'in içinden kopyaladıysanız çok uzun metin alt satıra kaydırılmaz, çünkü bu kopyalamayı bitirir ve aynı şeyi yeniden yapıştıramazsınız.

**Tablo görünümü:** Tablonun içinde bir hücreye tıklayıp **Tabloyu Biçimle**'ye ya da `Ctrl+Shift+B`'ye basın. Başlık, kenarlık, hizalama ve boyutlar düzenlenir. Değerler ve sayı biçimleri değişmez.

| Ayar | Ne yapar | Başta |
| --- | --- | --- |
| Başlık Rengi | Tablo başlığının rengini seçer. **Başka renk** ile kendi renginizi verebilirsiniz. | |
| Başlığı dondur | Tablo ekrana sığmıyorsa başlık satırı kaydırırken yerinde kalır. | Açık |
| Yazdıkça boyutlandır | Hücreleri siz yazdıkça ve yapıştırdıkça boyutlandırır. | Açık |
| Satırları renklendir | Biçimlerken satırları bir açık bir koyu yapar. Kendi boyadığınız hücrelere dokunmaz. | Açık |
| Filtre okları | Biçimlerken başlığa filtre okları koyar. Elle yazılmış toplam satırı olan tablolara eklenmez. | Açık |
| Kendiliğinden biçimle | Tablo yazdığınızda ya da yapıştırdığınızda düğmeye basmadan biçimler. | Kapalı |

**Tüm Sayfaları Biçimle:** Açık dosyanın bütün sayfalarındaki tabloları tek seferde biçimler. Önce sorar. Gizli, korumalı ve filtresi açık sayfaları atlar.

**Toplam Satırı Ekle:** Tablonun altına toplam satırı ekler. Filtre kullanınca toplam yalnızca görünen satırları sayar. Kod, birim fiyat, oran ve tarih sütunları toplanmaz.

## Araçlar

- **Tekrarları Göster:** Bulunduğunuz sütunda birden fazla geçen değerleri renklendirir. Yeniden basınca rengi kaldırır.
- **Tekrarları Sil:** Bulunduğunuz sütunda değeri tekrar eden satırları siler, her değerin ilk satırı kalır. Önce kaç satır silineceğini söyler. Silinecek satırlarda farklı bilgi varsa uyarır.
- **Boş Hücreleri Göster:** Tablodaki boş hücreleri renklendirir ve hangi sütunda kaç tane olduğunu söyler. Yeniden basınca rengi kaldırır.
- **İki Listeyi Karşılaştır:** Yeni listenin içindeyken basın. Eski liste başka bir sayfada ya da açık olan başka bir dosyada olmalı. Satırlar kod sütununa göre eşleştirilir. Eklenen, silinen ve değişen satırlar yeni bir **Karşılaştırma** sayfasında renkli gösterilir. Listelerinize dokunulmaz.
- **Metinleri Düzelt:** Metin olarak gelmiş sayıları sayıya çevirir, baştaki ve sondaki boşlukları siler. Önce ne yapacağını gösterip sorar. Bir sütunu ancak içindeki her değer sayıysa çevirir. `007` gibi kodlar, başlığında "kod", "barkod", "no" gibi sözcükler geçen sütunlar ve 11 haneden uzun sayılar metin kalır.
- **Tarihleri Düzelt:** `1.5.26`, `01/05/2026` ve `1 Mayıs 2026` gibi metin kalmış tarihleri tarihe çevirir, hepsini `gg.aa.yyyy` biçiminde gösterir. Gün ile ay karışabiliyorsa sorar. Sırası karışık olan sütuna dokunmaz.
- **Yazdırmaya Hazırla:** Bütün sütunları sayfa genişliğine sığdırır, başlığı her sayfada tekrarlar, sayfa numarası koyar.
- **PDF Kaydet:** Sayfayı yazdırmaya hazırlar ve PDF dosyası olarak kaydeder.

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

Kurulum dosyaları `src\AutomaticFormatting\bin\Release\net48\publish` klasöründe oluşur: 64 bit için `AutomaticFormatting64-packed.xll`, 32 bit için `AutomaticFormatting-packed.xll`.

## Lisans

[MIT](LICENSE)
