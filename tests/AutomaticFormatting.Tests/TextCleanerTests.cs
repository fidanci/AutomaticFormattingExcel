using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AutomaticFormatting.Tests
{
    [TestClass]
    public class TextCleanerTests
    {
        private static readonly TextCleaner Turkish = new TextCleaner(",", ".");

        [DataTestMethod]
        [DataRow("1.234,50", 1234.5)]
        [DataRow(" 12 ", 12.0)]
        [DataRow("-0,5", -0.5)]
        [DataRow("3.125.000", 3125000.0)]
        [DataRow("0", 0.0)]
        public void ReadsNumbers(string text, double number) => Assert.AreEqual(number, Turkish.Number(text));

        [DataTestMethod]
        [DataRow("007")]
        [DataRow("3125.50")]
        [DataRow("12.34")]
        [DataRow("1,234.50")]
        [DataRow("12 kg")]
        [DataRow("8690001234567")]
        [DataRow("1-2")]
        [DataRow("")]
        public void LeavesOtherTexts(string text) => Assert.IsNull(Turkish.Number(text));

        [TestMethod]
        public void AColumnIsOnlyNumbersWhenEveryCellIs()
        {
            Assert.IsTrue(Turkish.IsNumbers("Alış Fiyat", new object[] { "1.050,00", 575.0, null, "12" }));
            Assert.IsFalse(Turkish.IsNumbers("Alış Fiyat", new object[] { "12", "007" }));
            Assert.IsFalse(Turkish.IsNumbers("Alış Fiyat", new object[] { 12.0, 13.0 }));
        }

        [DataTestMethod]
        [DataRow("Stok Kodu")]
        [DataRow("STOK KODU")]
        [DataRow("Barkod")]
        [DataRow("Fatura No")]
        [DataRow("Telefon")]
        public void CodeColumnsStayText(string heading) =>
            Assert.IsFalse(Turkish.IsNumbers(heading, new object[] { "12", "13" }));

        [TestMethod]
        public void CountsRepeatedValues() =>
            Assert.AreEqual(4, Duplicates.Count(new object[,] { { "a" }, { "A" }, { 5.0 }, { 5.0 }, { null }, { null }, { "b" } }));

        [TestMethod]
        public void NamesColumns()
        {
            Assert.AreEqual("A", Stripes.Letters(1));
            Assert.AreEqual("Z", Stripes.Letters(26));
            Assert.AreEqual("AA", Stripes.Letters(27));
            Assert.AreEqual("XFD", Stripes.Letters(16384));
        }
    }
}
