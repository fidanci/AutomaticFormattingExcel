using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AutomaticFormatting.Tests
{
    [TestClass]
    public class TableLayoutTests
    {
        private static object[,] Cells(params object[][] rows)
        {
            var values = (object[,])Array.CreateInstance(typeof(object), new[] { rows.Length, rows[0].Length }, new[] { 1, 1 });
            for (int r = 0; r < rows.Length; r++)
                for (int c = 0; c < rows[r].Length; c++)
                    values[r + 1, c + 1] = rows[r][c];
            return values;
        }

        private static object[] Row(params object[] cells) => cells;
        private static int Header(params object[][] rows) => TableLayout.Read(Cells(rows)).HeaderRow;

        [TestMethod]
        public void TextRowOverDataIsTheHeader() =>
            Assert.AreEqual(1, Header(Row("Ürün", "Adet"), Row("Kalem", 5.0)));

        [TestMethod]
        public void TitleAboveTheHeaderIsSkipped() =>
            Assert.AreEqual(2, Header(Row("2024 Satışları", null, null), Row("Ürün", "Adet", "Tutar"), Row("Kalem", 5.0, 10.0)));

        [TestMethod]
        public void DataWithoutHeaderHasNone() =>
            Assert.AreEqual(0, Header(Row("Kalem", 5.0), Row("Defter", 7.0)));

        [TestMethod]
        public void ConsecutiveYearsBelongToTheHeader() =>
            Assert.AreEqual(1, Header(Row("Ürün", 2022.0, 2023.0, 2024.0), Row("Kalem", 5.0, 6.0, 7.0)));

        [TestMethod]
        public void NumbersThatLookLikeYearsAreNotAHeader() =>
            Assert.AreEqual(0, Header(Row("Ali", 1990.0, 2015.0), Row("Veli", 1985.0, 2010.0)));

        [TestMethod]
        public void HeaderWithoutDataIsNotAHeader() =>
            Assert.AreEqual(0, Header(Row("Ürün", "Adet")));

        [TestMethod]
        public void SingleTextColumnIsAList()
        {
            Assert.AreEqual(0, Header(Row("Elma"), Row("Armut")));
            Assert.AreEqual(1, Header(Row("Tutar"), Row(5.0)));
        }

        [TestMethod]
        public void ColumnKindsIgnoreErrorsAndBlanks()
        {
            var layout = TableLayout.Read(Cells(
                Row("Ad", "Tutar", "Ödendi", "Not"),
                Row("Ali", 5.0, true, null),
                Row("Veli", -2146826246, false, ""),
                Row("Can", 7.0, true, null)));
            CollectionAssert.AreEqual(
                new[] { ColumnKind.Text, ColumnKind.Number, ColumnKind.Logical, ColumnKind.Text }, layout.Columns);
        }

        [TestMethod]
        [DataRow("Toplam", true)]
        [DataRow("GENEL TOPLAM:", true)]
        [DataRow("Total", true)]
        [DataRow("Toplama işlemi", false)]
        [DataRow("Genel gider", false)]
        public void TotalRowIsRecognized(string text, bool expected) =>
            Assert.AreEqual(expected, TableLayout.IsTotalRow(Cells(Row(null, text, 5.0))));
    }
}
