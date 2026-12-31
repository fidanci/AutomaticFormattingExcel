using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AutomaticFormatting.Tests
{
    [TestClass]
    public class DateCleanerTests
    {
        private static readonly DateCleaner Cleaner = new DateCleaner(2026);

        [DataTestMethod]
        [DataRow("1.5.26")]
        [DataRow(" 01/05/2026 ")]
        [DataRow("2026-05-01")]
        [DataRow("1 Mayıs 2026")]
        [DataRow("1 MAYIS 2026")]
        [DataRow("1-May-26")]
        public void ReadsDates(string text) => Assert.AreEqual(new DateTime(2026, 5, 1), Cleaner.Read(text));

        [DataTestMethod]
        [DataRow("31.02.2026")]
        [DataRow("1.2")]
        [DataRow("1.2.3.4")]
        [DataRow("1/5-2026")]
        [DataRow("1.234.567")]
        [DataRow("1 kg 2026")]
        [DataRow("192.168.1")]
        public void LeavesOtherTexts(string text) => Assert.IsNull(Cleaner.Read(text));

        [TestMethod]
        public void GuessesTheCentury()
        {
            Assert.AreEqual(2046, Cleaner.Read("1.1.46").Value.Year);
            Assert.AreEqual(1947, Cleaner.Read("1.1.47").Value.Year);
        }

        [TestMethod]
        public void FindsOutWhichPartIsTheDay()
        {
            Assert.AreEqual(DateOrder.DayFirst, DateCleaner.OrderOf(new[] { "01/05/2026", "13/05/2026" }));
            Assert.AreEqual(DateOrder.MonthFirst, DateCleaner.OrderOf(new[] { "01/05/2026", "05/13/2026" }));
            Assert.AreEqual(DateOrder.Mixed, DateCleaner.OrderOf(new[] { "13/05/2026", "05/13/2026" }));
            Assert.AreEqual(DateOrder.Unknown, DateCleaner.OrderOf(new[] { "01/05/2026" }));
            Assert.AreEqual(DateOrder.DayFirst, DateCleaner.OrderOf(new[] { "1.5.2026", "05/05/2026" }));
        }
    }
}
