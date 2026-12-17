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
      public void AlphaFS_File_GetChangeTime_LocalAndNetwork_Success()
      {
         AlphaFS_File_GetChangeTime(false);
         AlphaFS_File_GetChangeTime(true);
      }


      private void AlphaFS_File_GetChangeTime(bool isNetwork)
      {
         using var tempRoot = new TemporaryDirectory(isNetwork);
         var notepadFile = System.IO.Path.Combine(Environment.SystemDirectory, "cmd.exe");

         Console.WriteLine("Input File Path: [{0}]", notepadFile);


         Assert.AreEqual(System.IO.File.GetCreationTime(notepadFile), Alphaleonis.Win32.Filesystem.File.GetCreationTime(notepadFile));
         Assert.AreEqual(System.IO.File.GetCreationTimeUtc(notepadFile), Alphaleonis.Win32.Filesystem.File.GetCreationTimeUtc(notepadFile));

         Assert.AreEqual(System.IO.File.GetLastAccessTime(notepadFile), Alphaleonis.Win32.Filesystem.File.GetLastAccessTime(notepadFile));
         Assert.AreEqual(System.IO.File.GetLastAccessTimeUtc(notepadFile), Alphaleonis.Win32.Filesystem.File.GetLastAccessTimeUtc(notepadFile));

         Assert.AreEqual(System.IO.File.GetLastWriteTime(notepadFile), Alphaleonis.Win32.Filesystem.File.GetLastWriteTime(notepadFile));
         Assert.AreEqual(System.IO.File.GetLastWriteTimeUtc(notepadFile), Alphaleonis.Win32.Filesystem.File.GetLastWriteTimeUtc(notepadFile));


         // We can not compare ChangeTime against .NET because it does not exist.
         // Set the other timestamps far into the past: that metadata change sets ChangeTime to now,
         // so a value within this window cannot come from any of the other timestamps.

         // Allows for the coarse resolution of the file system clock.
         var tolerance = TimeSpan.FromSeconds(2);
         var past = new DateTime(2000, 1, 1, 0, 0, 0, DateTimeKind.Utc);
         var before = DateTime.UtcNow - tolerance;

         var file = tempRoot.CreateFile();
         Console.WriteLine("Input File Path: [{0}]\n", file.FullName);

         System.IO.File.SetCreationTimeUtc(file.FullName, past);
         System.IO.File.SetLastAccessTimeUtc(file.FullName, past);
         System.IO.File.SetLastWriteTimeUtc(file.FullName, past);


         var changeTimeActual = Alphaleonis.Win32.Filesystem.File.GetChangeTime(file.FullName);
         var changeTimeUtcActual = Alphaleonis.Win32.Filesystem.File.GetChangeTimeUtc(file.FullName);
         var after = DateTime.UtcNow + tolerance;


         Assert.IsGreaterThanOrEqualTo(before, changeTimeUtcActual);
         Assert.IsLessThanOrEqualTo(after, changeTimeUtcActual);
         Assert.AreEqual(changeTimeUtcActual.ToLocalTime(), changeTimeActual);
      }
   }
}
