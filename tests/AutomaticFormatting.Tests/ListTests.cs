using System;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AutomaticFormatting.Tests
{
    [TestClass]
    public class ListTests
    {
        /// <summary>As Range.Value2 returns cells: 1-based.</summary>
        private static object[,] Cells(params object[][] rows)
        {
            var cells = (object[,])Array.CreateInstance(typeof(object), new[] { rows.Length, rows[0].Length }, new[] { 1, 1 });
            for (int r = 0; r < rows.Length; r++)
                for (int c = 0; c < rows[r].Length; c++) cells[r + 1, c + 1] = rows[r][c];
            return cells;
        }

        [TestMethod]
        public void ComparesByTheCodeColumnWhereverItIs()
        {
            var result = ListComparer.Compare(
                Cells(new object[] { "Ad", "Kod", "Fiyat" }, new object[] { "Kalem", "007", 5.0 }, new object[] { "Defter", "8", 6.0 }, new object[] { "Aynı", 9.0, 0.3 }),
                Cells(new object[] { "Kod", "FİYAT", "Ad" }, new object[] { "007", 5.5, "Kalem" }, new object[] { "9", 0.1 + 0.2, "Aynı " }, new object[] { "10", 1.0, "Yeni" }));
            Assert.AreEqual("Kod", result.Key);
            CollectionAssert.AreEqual(new[] { "Eski", "Yeni", "Eklendi", "Silindi" }, result.Rows.Select(r => r.State).ToArray());
            Assert.AreEqual(1, result.Rows[0].Changed.Count(x => x));
            Assert.AreEqual("1 1 1", $"{result.AddedCount} {result.DeletedCount} {result.ChangedCount}");
        }

        [TestMethod]
        public void CountsRowsItCannotMatch()
        {
            var old = Cells(new object[] { "Kod", "Adet" }, new object[] { "a", 1.0 }, new object[] { "a", 2.0 }, new object[] { null, 3.0 });
            var fresh = Cells(new object[] { "Kod", "Adet" }, new object[] { "A", 1.0 });
            var result = ListComparer.Compare(old, fresh);
            Assert.AreEqual(2, result.Unmatched);
            Assert.AreEqual(0, result.Rows.Count);
            Assert.IsNull(ListComparer.Compare(old, Cells(new object[] { "Başka" }, new object[] { "a" })));
        }

        [TestMethod]
        public void FindsRepeatedRowsAndKeepsEmptyOnes()
        {
            var rows = DuplicateRows.Repeated(Cells(new object[] { "a", 1.0 }, new object[] { null, 1.0 }, new object[] { "A", 1.0 }, new object[] { null, 1.0 }, new object[] { "a", 2.0 }), 1, out int different);
            CollectionAssert.AreEqual(new[] { 3, 5 }, rows);
            Assert.AreEqual(1, different);
            CollectionAssert.AreEqual(new[] { (1, 2), (4, 4) }, DuplicateRows.Runs(new System.Collections.Generic.List<int> { 1, 2, 4 }));
        }

        [DataTestMethod]
        [DataRow("Tutar", true)]
        [DataRow("Adet", true)]
        [DataRow("Vergi Tutarı", true)]
        [DataRow("BİRİM FİYAT", false)]
        [DataRow("KDV ORANI", false)]
        [DataRow("Stok Kodu", false)]
        [DataRow("Yıl", false)]
        public void KnowsWhatToSum(string heading, bool sum) => Assert.AreEqual(sum, TotalRow.CanSum(heading));

        [TestMethod]
        public void PicksReadableTextOnAHeaderColor()
        {
            Assert.IsFalse(Settings.Colors.Any(Settings.IsLight));
            Assert.IsTrue(Settings.IsLight(0xFFE000));
        }
    }
}
