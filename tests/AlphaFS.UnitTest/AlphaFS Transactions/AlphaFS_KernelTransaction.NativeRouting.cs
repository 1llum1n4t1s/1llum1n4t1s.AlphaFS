using Alphaleonis.Win32.Filesystem;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AlphaFS.UnitTest
{
   public partial class AlphaFS_KernelTransactionTest
   {
      [TestMethod]
      public void AlphaFS_KernelTransaction_File_CreateHardlinkAndSetAttributes_AreIsolatedInTransaction_Success()
      {
         using (var tempRoot = new TemporaryDirectory())
         {
            UnitTestConstants.RequireTransactionalNtfs(tempRoot.Directory.FullName);

            var source = tempRoot.RandomTxtFileFullPath;
            var link = source + ".link";
            System.IO.File.WriteAllText(source, "AlphaFS TxF hard link.");


            using (var transaction = new KernelTransaction())
            {
               File.CreateHardLinkTransacted(transaction, link, source);
               File.SetAttributesTransacted(transaction, source, System.IO.FileAttributes.Hidden);

               Assert.IsTrue(File.ExistsTransacted(transaction, link));
               Assert.IsFalse(System.IO.File.Exists(link));

               Assert.AreNotEqual((System.IO.FileAttributes) 0, File.GetAttributesTransacted(transaction, source) & System.IO.FileAttributes.Hidden);
               Assert.AreEqual((System.IO.FileAttributes) 0, System.IO.File.GetAttributes(source) & System.IO.FileAttributes.Hidden);

               transaction.Rollback();
            }


            Assert.IsFalse(System.IO.File.Exists(link));
         }
      }


      [TestMethod]
      public void AlphaFS_KernelTransaction_File_QueriesUncommittedFile_Success()
      {
         using (var tempRoot = new TemporaryDirectory())
         {
            UnitTestConstants.RequireTransactionalNtfs(tempRoot.Directory.FullName);

            var file = tempRoot.RandomTxtFileFullPath;


            using (var transaction = new KernelTransaction())
            {
               File.WriteAllTextTransacted(transaction, file, "AlphaFS TxF query.");

               // 未コミットのファイルはトランザクション外に存在しないため、非トランザクション版の API に渡ると失敗する。
               Assert.IsFalse(System.IO.File.Exists(file));

               Assert.IsTrue(File.GetCompressedSizeTransacted(transaction, file) >= 0);
               Assert.AreEqual(file, Path.GetLongFrom83ShortPathTransacted(transaction, file), true);

               transaction.Rollback();
            }
         }
      }
   }
}
