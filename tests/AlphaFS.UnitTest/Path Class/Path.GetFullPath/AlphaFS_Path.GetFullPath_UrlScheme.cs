using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;

namespace AlphaFS.UnitTest
{
   public partial class PathTest
   {
      [TestMethod]
      [DataRow(@"\\?\http:foo")]
      [DataRow(@"\\?\HTTP:foo")]
      [DataRow(@"\\?\file:foo")]
      [DataRow(@"\\?\File:foo")]
      public void AlphaFS_Path_GetFullPathCore_UrlScheme_ThrowsArgumentException(string path)
      {
         var exception = Assert.ThrowsExactly<ArgumentException>(() =>
            Alphaleonis.Win32.Filesystem.Path.GetFullPathCore(null, false, path, Alphaleonis.Win32.Filesystem.GetFullPathOptions.CheckAdditional));

         Assert.AreEqual("path", exception.ParamName);
      }


      [TestMethod]
      public void AlphaFS_Path_GetFullPathCore_SimilarToUrlScheme_IsAccepted()
      {
         Assert.AreEqual("httpx:foo",
            Alphaleonis.Win32.Filesystem.Path.GetFullPathCore(null, false, @"\\?\httpx:foo", Alphaleonis.Win32.Filesystem.GetFullPathOptions.CheckAdditional));
      }
   }
}
