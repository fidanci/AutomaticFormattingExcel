using System.Drawing;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AutomaticFormatting.Tests
{
    [TestClass]
    public class TextRulerTests
    {
        [TestMethod]
        public void CountsTheLinesOfAWrappedText()
        {
            using (var ruler = new TextRuler())
            using (var font = new Font("Tahoma", 8))
            {
                const string text = "HOK EM.9000 ESCORT MERKEZI ÇELIK KAPI KİLİDİ (KARSILIKLI)";
                Assert.AreEqual(1, ruler.Lines("HOK PB.2000 PANİK BAR", font, 155));
                Assert.AreEqual(2, ruler.Lines(text, font, 155));
                Assert.AreEqual(1, ruler.Lines(text, font, 400));
                Assert.AreEqual(3, ruler.Lines("A\nB\nC", font, 155));
            }
        }
    }
}
