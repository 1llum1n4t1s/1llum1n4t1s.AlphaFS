using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.Linq;

namespace AlphaFS.UnitTest
{
   partial class DirectoryTest
   {
      [TestMethod]
      [DataRow(false, false)]
      [DataRow(false, true)]
      [DataRow(true, false)]
      [DataRow(true, true)]
      public void AlphaFS_Directory_EnumerateLogicalDrives_MatchesSystemIO(bool fromEnvironment, bool isReady)
      {
         var expected = (fromEnvironment ? Environment.GetLogicalDrives() : System.IO.Directory.GetLogicalDrives())
            .Where(drive => !isReady || System.IO.Directory.Exists(drive))
            .ToArray();

         var actual = Alphaleonis.Win32.Filesystem.Directory.EnumerateLogicalDrives(fromEnvironment, isReady)
            .Select(drive => drive.Name)
            .ToArray();

         CollectionAssert.AreEqual(expected, actual);
      }
   }
}
