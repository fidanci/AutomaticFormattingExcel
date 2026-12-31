using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;

namespace AutomaticFormatting
{
    /// <summary>The "Otomatik Biçim" ribbon tab.</summary>
    [ComVisible(true)]
    public sealed class Ribbon : ExcelRibbon
    {
        private static IRibbonUI _ui;

        public override string GetCustomUI(string ribbonId) => @"
<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui' onLoad='OnLoad'>
  <ribbon>
    <tabs>
      <tab id='AutomaticFormattingTab' label='Otomatik Biçim'>
        <group id='TableGroup' label='Tablo'>
          <button id='FormatButton' size='large' label='Tabloyu Biçimle' imageMso='FormatAsTableGallery'
                  screentip='Tabloyu Biçimle (Ctrl+Shift+B)'
                  supertip='Bulunduğunuz tablonun başlığını, kenarlıklarını, hizalamasını ve hücre boyutlarını düzenler. Değerler ve sayı biçimleri değişmez. Ctrl+Z ile geri alınır.'
                  onAction='OnFormat' />
          <button id='FormatAllButton' size='large' label='Tüm Sayfaları Biçimle' imageMso='TableStyleNew'
                  screentip='Tüm Sayfaları Biçimle'
                  supertip='Açık dosyanın bütün sayfalarındaki tabloları tek seferde biçimler. Önce sorar. Ctrl+Z ile hepsi birden geri alınır.'
                  onAction='OnFormatAll' />
          <button id='TotalButton' size='large' label='Toplam Satırı Ekle' imageMso='AutoSum' screentip='Toplam Satırı Ekle'
                  supertip='Tablonun altına toplam satırı ekler. Filtre kullanınca toplam yalnızca görünen satırları sayar. Kod, birim fiyat, oran ve tarih sütunlarını toplamaz.'
                  onAction='OnTotal' />
          <gallery id='ColorGallery' size='large' label='Başlık Rengi' columns='3' itemWidth='16' itemHeight='16'
                   getImage='GetImage' getItemCount='GetItemCount' getItemID='GetItemId' getItemLabel='GetItemLabel'
                   getItemImage='GetItemImage' getSelectedItemIndex='GetSelectedIndex' onAction='OnColor'>
            <button id='CustomColorButton' label='Başka renk…' imageMso='ColorMenu' onAction='OnCustomColor' />
          </gallery>
          <checkBox id='FreezeCheck' label='Başlığı dondur' screentip='Başlığı dondur'
                    supertip='Tablo ekrana sığmıyorsa başlık satırı kaydırırken yerinde kalır.'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='ResizeCheck' label='Yazdıkça boyutlandır' screentip='Yazdıkça boyutlandır'
                    supertip='Hücreye yazdığınız metne göre sütunu ve satırı büyütür ya da küçültür. Yapıştırdığınız metinler sığmazsa sütunu genişletir. Çok uzun metni alt satıra kaydırır.'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='AutoCheck' label='Kendiliğinden biçimle' screentip='Kendiliğinden biçimle'
                    supertip='Tablo yazdığınızda ya da yapıştırdığınızda kendiliğinden çalışır. Çalıştığında Geri Al yazdıklarınızı geri alır, ancak yapıştırma ve elle biçimleme gibi daha önceki işlemleri geri alamaz.'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='StripesCheck' label='Satırları renklendir' screentip='Satırları renklendir'
                    supertip='Tabloyu biçimlerken satırları bir açık bir koyu yapar. Kendi boyadığınız hücrelere dokunmaz.'
                    getPressed='GetPressed' onAction='OnToggle' />
          <checkBox id='FilterCheck' label='Filtre okları' screentip='Filtre okları'
                    supertip='Tabloyu biçimlerken başlığa filtre okları koyar. Elle yazılmış toplam satırı olan tablolara ve kendiliğinden biçimlemede eklenmez.'
                    getPressed='GetPressed' onAction='OnToggle' />
        </group>
        <group id='CheckGroup' label='Kontrol'>
          <button id='DuplicatesButton' size='large' label='Tekrarları Göster' imageMso='ConditionalFormattingMenu' screentip='Tekrarları Göster'
                  supertip='Bulunduğunuz sütunda birden fazla geçen değerleri renklendirir. Yeniden basınca rengi kaldırır.'
                  onAction='OnDuplicates' />
          <button id='DeleteDuplicatesButton' size='large' label='Tekrarları Sil' imageMso='RemoveDuplicates' screentip='Tekrarları Sil'
                  supertip='Bulunduğunuz sütunda değeri tekrar eden satırları siler, her değerin ilk satırı kalır. Önce kaç satır silineceğini söyleyip sorar.'
                  onAction='OnDeleteDuplicates' />
          <button id='BlanksButton' size='large' label='Boş Hücreleri Göster' imageMso='ConditionalFormattingHighlightCellsMenu' screentip='Boş Hücreleri Göster'
                  supertip='Tablodaki boş hücreleri renklendirir ve hangi sütunda kaç tane olduğunu söyler. Yeniden basınca rengi kaldırır.'
                  onAction='OnBlanks' />
          <button id='CompareButton' size='large' label='İki Listeyi Karşılaştır' imageMso='ReviewCompareMenu' screentip='İki Listeyi Karşılaştır'
                  supertip='Bulunduğunuz listeyi eski bir listeyle koda göre karşılaştırır. Eklenen, silinen ve değişen satırları yeni bir sayfada gösterir. Listelere dokunmaz.'
                  onAction='OnCompare' />
        </group>
        <group id='FixGroup' label='Düzeltme'>
          <button id='FixButton' size='large' label='Metinleri Düzelt' imageMso='SpellingMenu' screentip='Metinleri Düzelt'
                  supertip='Metin olarak gelmiş sayıları sayıya çevirir, baştaki ve sondaki boşlukları siler. Kod sütunlarını sayıya çevirmez. Önce ne yapacağını gösterip sorar.'
                  onAction='OnFixTexts' />
          <button id='DatesButton' size='large' label='Tarihleri Düzelt' imageMso='CalendarInsert' screentip='Tarihleri Düzelt'
                  supertip='Metin olarak gelmiş tarihleri tarihe çevirir ve hepsini gg.aa.yyyy biçiminde gösterir. Gün ile ay karışabiliyorsa sorar.'
                  onAction='OnFixDates' />
        </group>
        <group id='OutputGroup' label='Çıktı'>
          <button id='PrintButton' size='large' label='Yazdırmaya Hazırla' imageMso='FilePrintPreview' screentip='Yazdırmaya Hazırla'
                  supertip='Bütün sütunları sayfa genişliğine sığdırır, başlığı her sayfada tekrarlar, sayfa numarası koyar.'
                  onAction='OnPrint' />
          <button id='PdfButton' size='large' label='PDF Kaydet' imageMso='FileSaveAsPdfOrXps' screentip='PDF Kaydet'
                  supertip='Sayfayı yazdırmaya hazırlar ve PDF dosyası olarak kaydeder.'
                  onAction='OnPdf' />
        </group>
        <group id='AddInGroup' label='Eklenti'>
          <button id='UpdateButton' size='large' label='Güncelle' imageMso='Refresh' screentip='Güncelle'
                  getSupertip='GetUpdateTip' onAction='OnUpdate' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

        public void OnLoad(IRibbonUI ui) => _ui = ui;

        // Excel does not call AutoClose on exit; held-open event connections would keep it running.
        public override void OnBeginShutdown(ref Array custom)
        {
            _ui = null;
            AddIn.Stop();
            base.OnBeginShutdown(ref custom);
        }

        public void OnFormat(IRibbonControl control) => ExcelAsyncUtil.QueueAsMacro(AddIn.Format);

        public void OnFormatAll(IRibbonControl control) => ExcelAsyncUtil.QueueAsMacro(AddIn.FormatAll);
        public void OnPrint(IRibbonControl control) => ExcelAsyncUtil.QueueAsMacro(AddIn.PreparePrint);
        public void OnDuplicates(IRibbonControl control) => ExcelAsyncUtil.QueueAsMacro(AddIn.ShowDuplicates);
        public void OnFixTexts(IRibbonControl control) => ExcelAsyncUtil.QueueAsMacro(AddIn.FixTexts);
        public void OnTotal(IRibbonControl control) => ExcelAsyncUtil.QueueAsMacro(AddIn.AddTotal);
        public void OnDeleteDuplicates(IRibbonControl control) => ExcelAsyncUtil.QueueAsMacro(AddIn.DeleteDuplicates);
        public void OnBlanks(IRibbonControl control) => ExcelAsyncUtil.QueueAsMacro(AddIn.ShowBlanks);
        public void OnCompare(IRibbonControl control) => ExcelAsyncUtil.QueueAsMacro(AddIn.Compare);
        public void OnFixDates(IRibbonControl control) => ExcelAsyncUtil.QueueAsMacro(AddIn.FixDates);
        public void OnPdf(IRibbonControl control) => ExcelAsyncUtil.QueueAsMacro(AddIn.SavePdf);
        public void OnUpdate(IRibbonControl control) => AddIn.Update();

        public string GetUpdateTip(IRibbonControl control) =>
            $"Yeni sürüm varsa GitHub'dan indirip kurar. Kurulu sürüm: {Updater.Installed}";

        public bool GetPressed(IRibbonControl control) =>
            control.Id == "AutoCheck" ? Settings.Auto :
            control.Id == "ResizeCheck" ? Settings.Resize :
            control.Id == "StripesCheck" ? Settings.Stripes :
            control.Id == "FilterCheck" ? Settings.Filter : Settings.FreezeHeader;

        public void OnToggle(IRibbonControl control, bool pressed)
        {
            if (control.Id == "AutoCheck") Settings.SetAuto(pressed);
            else if (control.Id == "ResizeCheck") AddIn.SetResize(pressed);
            else if (control.Id == "StripesCheck") Settings.SetStripes(pressed);
            else if (control.Id == "FilterCheck") Settings.SetFilter(pressed);
            else Settings.SetFreezeHeader(pressed);
        }

        public object GetImage(IRibbonControl control) => Swatch(Settings.Color, 32);
        public int GetItemCount(IRibbonControl control) => Settings.ColorCount;
        public string GetItemId(IRibbonControl control, int index) => "Color" + index;
        public string GetItemLabel(IRibbonControl control, int index) =>
            index < Settings.Colors.Length ? Settings.ColorNames[index] : "Kendi renginiz";
        public object GetItemImage(IRibbonControl control, int index) => Swatch(index < Settings.Colors.Length ? Settings.Colors[index] : Settings.CustomColor, 16);
        public int GetSelectedIndex(IRibbonControl control) => Settings.ColorIndex;

        public void OnColor(IRibbonControl control, string id, int index)
        {
            Settings.SetColorIndex(index);
            _ui?.InvalidateControl("ColorGallery");
        }

        public void OnCustomColor(IRibbonControl control)
        {
            using (var dialog = new ColorDialog { FullOpen = true, Color = Color.FromArgb(255, Color.FromArgb(Settings.Color)) })
            {
                if (dialog.ShowDialog(AddIn.Window) != DialogResult.OK) return;
                Settings.SetCustomColor(dialog.Color.ToArgb() & 0xFFFFFF);
            }
            _ui?.InvalidateControl("ColorGallery");
        }

        private static object Swatch(int rgb, int size)
        {
            using (var bitmap = new Bitmap(size, size))
            using (var g = Graphics.FromImage(bitmap))
            {
                g.Clear(Color.FromArgb(255, Color.FromArgb(rgb)));
                return Picture.From(bitmap);
            }
        }

        /// <summary>Ribbon callbacks take IPictureDisp; AxHost exposes the converter.</summary>
        private sealed class Picture : AxHost
        {
            private Picture() : base(string.Empty) { }
            public static object From(System.Drawing.Image image) => GetIPictureDispFromPicture(image);
        }
    }
}
