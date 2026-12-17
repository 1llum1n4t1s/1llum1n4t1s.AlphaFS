/*  Copyright (C) 2008-2018 Peter Palotas, Jeffrey Jangli, Alexandr Normuradov
 *  
 *  Permission is hereby granted, free of charge, to any person obtaining a copy 
 *  of this software and associated documentation files (the "Software"), to deal 
 *  in the Software without restriction, including without limitation the rights 
 *  to use, copy, modify, merge, publish, distribute, sublicense, and/or sell 
 *  copies of the Software, and to permit persons to whom the Software is 
 *  furnished to do so, subject to the following conditions:
 *  
 *  The above copyright notice and this permission notice shall be included in 
 *  all copies or substantial portions of the Software.
 *  
 *  THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR 
 *  IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, 
 *  FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE 
 *  AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER 
 *  LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, 
 *  OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN 
 *  THE SOFTWARE. 
 */

using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AlphaFS.UnitTest
{
   public partial class TimestampsTest
   {
      // Pattern: <class>_<function>_<scenario>_<expected result>


      [TestMethod]
      public void AlphaFS_Directory_GetChangeTime_LocalAndNetwork_Success()
      {
         AlphaFS_Directory_GetChangeTime(false);
         AlphaFS_Directory_GetChangeTime(true);
      }


      private void AlphaFS_Directory_GetChangeTime(bool isNetwork)
      {
         using (var tempRoot = new TemporaryDirectory(isNetwork))
         {
            var folder = isNetwork ? Alphaleonis.Win32.Filesystem.Path.LocalToUnc(Environment.SystemDirectory) : Environment.SystemDirectory;

            Console.WriteLine("Input Directory Path: [{0}]", folder);


            Assert.AreEqual(System.IO.Directory.GetCreationTime(folder), Alphaleonis.Win32.Filesystem.Directory.GetCreationTime(folder));
            Assert.AreEqual(System.IO.Directory.GetCreationTimeUtc(folder), Alphaleonis.Win32.Filesystem.Directory.GetCreationTimeUtc(folder));
            Assert.AreEqual(System.IO.Directory.GetLastAccessTime(folder), Alphaleonis.Win32.Filesystem.Directory.GetLastAccessTime(folder));
            Assert.AreEqual(System.IO.Directory.GetLastAccessTimeUtc(folder), Alphaleonis.Win32.Filesystem.Directory.GetLastAccessTimeUtc(folder));
            Assert.AreEqual(System.IO.Directory.GetLastWriteTime(folder), Alphaleonis.Win32.Filesystem.Directory.GetLastWriteTime(folder));
            Assert.AreEqual(System.IO.Directory.GetLastWriteTimeUtc(folder), Alphaleonis.Win32.Filesystem.Directory.GetLastWriteTimeUtc(folder));




            // We cannot compare ChangeTime against .NET because it does not exist.
            // Set the other timestamps far into the past: that metadata change sets ChangeTime to now,
            // so a value within this window cannot come from any of the other timestamps.


            // Allows for the coarse resolution of the file system clock.
            var tolerance = TimeSpan.FromSeconds(2);
            var past = new DateTime(2000, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            var before = DateTime.UtcNow - tolerance;

            folder = tempRoot.CreateDirectory().FullName;

            Console.WriteLine("Input Directory Path: [{0}]", folder);

            System.IO.Directory.SetCreationTimeUtc(folder, past);
            System.IO.Directory.SetLastAccessTimeUtc(folder, past);
            System.IO.Directory.SetLastWriteTimeUtc(folder, past);


            var changeTimeActual = Alphaleonis.Win32.Filesystem.Directory.GetChangeTime(folder);
            var changeTimeUtcActual = Alphaleonis.Win32.Filesystem.Directory.GetChangeTimeUtc(folder);
            var after = DateTime.UtcNow + tolerance;


            Assert.IsGreaterThanOrEqualTo(before, changeTimeUtcActual);
            Assert.IsLessThanOrEqualTo(after, changeTimeUtcActual);
            Assert.AreEqual(changeTimeUtcActual.ToLocalTime(), changeTimeActual);
         }

         Console.WriteLine();
      }
   }
}
