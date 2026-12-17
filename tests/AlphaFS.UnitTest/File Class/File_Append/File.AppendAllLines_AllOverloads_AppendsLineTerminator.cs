using System;
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AlphaFS.UnitTest
{
   public partial class File_AppendTest
   {
      [TestMethod]
      [DataRow("encoding")]
      [DataRow("pathFormat")]
      [DataRow("encoding,pathFormat")]
      [DataRow("transacted")]
      [DataRow("transacted,encoding")]
      [DataRow("transacted,pathFormat")]
      [DataRow("transacted,encoding,pathFormat")]
      public void File_AppendAllLines_Overload_AppendsLineTerminator_Local_Success(string overload)
      {
         using (var tempRoot = new TemporaryDirectory())
         {
            var file = tempRoot.RandomTxtFileFullPath;
            var encoding = new UTF8Encoding(false);
            var format = Alphaleonis.Win32.Filesystem.PathFormat.FullPath;

            using (var transaction = new Alphaleonis.Win32.Filesystem.KernelTransaction())
            {
               // 2回追記し、呼び出しをまたいでも行が連結されないことを確かめる。
               foreach (var lines in new[] {new[] {"first", "second"}, new[] {"third"}})
               {
                  switch (overload)
                  {
                     case "encoding":
                        Alphaleonis.Win32.Filesystem.File.AppendAllLines(file, lines, encoding);
                        break;

                     case "pathFormat":
                        Alphaleonis.Win32.Filesystem.File.AppendAllLines(file, lines, format);
                        break;

                     case "encoding,pathFormat":
                        Alphaleonis.Win32.Filesystem.File.AppendAllLines(file, lines, encoding, format);
                        break;

                     case "transacted":
                        Alphaleonis.Win32.Filesystem.File.AppendAllLinesTransacted(transaction, file, lines);
                        break;

                     case "transacted,encoding":
                        Alphaleonis.Win32.Filesystem.File.AppendAllLinesTransacted(transaction, file, lines, encoding);
                        break;

                     case "transacted,pathFormat":
                        Alphaleonis.Win32.Filesystem.File.AppendAllLinesTransacted(transaction, file, lines, format);
                        break;

                     case "transacted,encoding,pathFormat":
                        Alphaleonis.Win32.Filesystem.File.AppendAllLinesTransacted(transaction, file, lines, encoding, format);
                        break;

                     default:
                        Assert.Fail("Unknown overload: " + overload);
                        break;
                  }
               }

               transaction.Commit();
            }

            var newLine = Environment.NewLine;

            Assert.AreEqual("first" + newLine + "second" + newLine + "third" + newLine, System.IO.File.ReadAllText(file));
         }
      }
   }
}
