using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Text;

namespace AlphaFS.UnitTest
{
   public partial class PathTest
   {
      [TestMethod]
      [DataRow(258)]
      [DataRow(259)]
      [DataRow(260)]
      [DataRow(261)]
      [DataRow(262)]
      [DataRow(5000)]
      public void AlphaFS_Path_GetFullPath_AroundInitialBufferSize_ReturnsWholePath(int length)
      {
         // 要素を短く区切り、長さがちょうど length のフルパスを作る。
         var builder = new StringBuilder(@"C:\");
         while (builder.Length < length)
         {
            builder.Append(builder.Length % 41 == 0 && builder.Length < length - 1 ? '\\' : 'q');
         }

         var path = builder.ToString();

         Assert.AreEqual(path, Alphaleonis.Win32.Filesystem.Path.GetFullPath(path));


         UnitTestConstants.RequireTransactionalNtfs(System.IO.Path.GetTempPath());

         using var transaction = new Alphaleonis.Win32.Filesystem.KernelTransaction();

         Assert.AreEqual(path, Alphaleonis.Win32.Filesystem.Path.GetFullPathTransacted(transaction, path));
      }
   }
}
