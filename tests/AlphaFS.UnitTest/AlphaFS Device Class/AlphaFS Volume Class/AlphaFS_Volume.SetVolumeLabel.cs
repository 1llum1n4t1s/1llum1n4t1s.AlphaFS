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

using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;

namespace AlphaFS.UnitTest
{
   public partial class AlphaFS_VolumeTest
   {
      // Pattern: <class>_<function>_<scenario>_<expected result>


      [TestMethod]
      public void AlphaFS_Volume_SetVolumeLabel_Local_Success()
      {
         UnitTestAssert.IsElevatedProcess();
         UnitTestConstants.PrintUnitTestHeader(false);
         
         const string newLabel = "ÂĽpĥæƑŞ ŠëtVőlümèĻāßƩl() Ťest";
         const string template = "System Drive: [{0}]\tCurrent Label: [{1}]\n";
         var drive = UnitTestConstants.SysDrive;


         #region Get Label

         var originalLabel = Alphaleonis.Win32.Filesystem.Volume.GetVolumeLabel(drive);
         Console.WriteLine(template, drive, originalLabel);

         // 元のラベルを取り違えると復元で壊すため、書き換える前に System.IO の値と一致することを確かめる。
         Assert.AreEqual(new System.IO.DriveInfo(drive).VolumeLabel, originalLabel);

         #endregion // Get Label


         try
         {
            #region Set Label

            Alphaleonis.Win32.Filesystem.Volume.SetVolumeLabel(drive, newLabel);

            Console.WriteLine(template, drive, newLabel);
            Console.WriteLine("Set label.");
            Assert.AreEqual(newLabel, new System.IO.DriveInfo(drive).VolumeLabel);
            Assert.AreEqual(newLabel, Alphaleonis.Win32.Filesystem.Volume.GetVolumeLabel(drive));

            #endregion // Set Label


            #region Remove Label

            Alphaleonis.Win32.Filesystem.Volume.DeleteVolumeLabel(drive);

            Console.WriteLine("Removed label.");
            Assert.AreEqual(string.Empty, new System.IO.DriveInfo(drive).VolumeLabel);
            Assert.AreEqual(string.Empty, Alphaleonis.Win32.Filesystem.Volume.GetVolumeLabel(drive));

            #endregion // Remove Label
         }
         finally
         {
            // 途中で失敗しても、必ず元のラベルへ戻す。
            Alphaleonis.Win32.Filesystem.Volume.SetVolumeLabel(drive, originalLabel);
            Console.WriteLine("Restored label.");
         }


         Assert.AreEqual(originalLabel, new System.IO.DriveInfo(drive).VolumeLabel);
      }
   }
}
