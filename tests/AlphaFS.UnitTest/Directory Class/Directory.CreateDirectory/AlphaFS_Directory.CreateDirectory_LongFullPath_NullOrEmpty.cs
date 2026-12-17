using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AlphaFS.UnitTest
{
   [TestClass]
   public class AlphaFS_Directory_CreateDirectory_NullOrEmptyPathTest
   {
      [TestMethod]
      [DataRow(Alphaleonis.Win32.Filesystem.PathFormat.RelativePath)]
      [DataRow(Alphaleonis.Win32.Filesystem.PathFormat.FullPath)]
      [DataRow(Alphaleonis.Win32.Filesystem.PathFormat.LongFullPath)]
      public void AlphaFS_Directory_CreateDirectory_NullOrEmptyPath_ThrowsArgumentException_Local_Success(Alphaleonis.Win32.Filesystem.PathFormat pathFormat)
      {
         var nullException = Assert.ThrowsExactly<ArgumentNullException>(() => Alphaleonis.Win32.Filesystem.Directory.CreateDirectory((string) null, pathFormat));
         Assert.AreEqual("path", nullException.ParamName);

         var emptyException = Assert.ThrowsExactly<ArgumentException>(() => Alphaleonis.Win32.Filesystem.Directory.CreateDirectory(string.Empty, pathFormat));
         Assert.AreEqual("path", emptyException.ParamName);
      }
   }
}
