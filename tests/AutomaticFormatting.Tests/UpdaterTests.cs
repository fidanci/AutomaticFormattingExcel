using System;
using System.IO;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AutomaticFormatting.Tests
{
    [TestClass]
    public class UpdaterTests
    {
        [TestMethod]
        public void ReadsTheVersionFromTheReleaseAddress() =>
            Assert.AreEqual(new Version(1, 10, 2), Updater.VersionIn("https://github.com/a/b/releases/tag/v1.10.2"));

        [TestMethod]
        public void RefusesAnAddressWithoutAVersion()
        {
            Assert.ThrowsException<InvalidDataException>(() => Updater.VersionIn("https://github.com/a/b/releases"));
            Assert.ThrowsException<InvalidDataException>(() => Updater.VersionIn(null));
        }

        [TestMethod]
        public void CleanUpDeletesOnlyWhatUpdatesLeft()
        {
            string dir = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName());
            Directory.CreateDirectory(dir);
            try
            {
                string installed = Path.Combine(dir, "Add.xll");
                foreach (string name in new[] { "Add.xll", "Add.xll.old", "Add.xll.5.old", "Add.xll.new", "Add.xll.txt", "Other.old" })
                    File.WriteAllText(Path.Combine(dir, name), "x");
                Updater.CleanUp(installed);
                var left = Array.ConvertAll(Directory.GetFiles(dir), Path.GetFileName);
                CollectionAssert.AreEquivalent(new[] { "Add.xll", "Add.xll.txt", "Other.old" }, left);
            }
            finally { Directory.Delete(dir, true); }
        }
    }
}
