using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AlphaFS.UnitTest
{
   public partial class PathTest
   {
      [TestMethod]
      public void AlphaFS_Path_GetFinalPathNameByHandle_LongerThanMaxPath_ReturnsWholePath()
      {
         using var tempRoot = new TemporaryDirectory();
         var directory = System.IO.Path.Combine(tempRoot.Directory.FullName, new string('d', 150), new string('e', 150));
         System.IO.Directory.CreateDirectory(directory);
         var file = System.IO.Path.Combine(directory, "long.txt");

         using var stream = System.IO.File.Create(file);

         Assert.AreEqual(Alphaleonis.Win32.Filesystem.Path.LongPathPrefix + file,
            Alphaleonis.Win32.Filesystem.Path.GetFinalPathNameByHandle(stream.SafeFileHandle));
      }
   }
}
