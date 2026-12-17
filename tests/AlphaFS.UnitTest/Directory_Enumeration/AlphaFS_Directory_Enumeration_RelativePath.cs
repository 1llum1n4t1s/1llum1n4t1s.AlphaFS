using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AlphaFS.UnitTest
{
   /// <summary>カレントディレクトリを変えるため、ほかのテストと並列に実行しない。</summary>
   [TestClass]
   [DoNotParallelize]
   public class AlphaFS_Directory_Enumeration_RelativePathTest
   {
      [TestMethod]
      public void AlphaFS_Directory_Enumeration_RelativePath_ReturnsSameFullPathsAsSystemIO_Local_Success()
      {
         // (カレントディレクトリ, 入力パス)
         var cases = new[]
         {
            ("", "sub"),
            ("", @".\sub"),
            ("", @"sub\"),
            ("", "sub/child"),
            ("sub", "."),
            (@"sub\child", ".."),
            ("", @"a\..\sub"),
            ("sub", "sub") // カレントディレクトリに入力と同じ名前が含まれる。
         };

         var previousDirectory = Environment.CurrentDirectory;

         using (var tempRoot = new TemporaryDirectory())
         {
            var root = tempRoot.Directory.FullName;

            System.IO.Directory.CreateDirectory(System.IO.Path.Combine(root, @"sub\child\deeper"));
            System.IO.Directory.CreateDirectory(System.IO.Path.Combine(root, @"sub\sub"));

            foreach (var file in new[] {@"sub\a.txt", @"sub\child\b.txt", @"sub\child\deeper\c.txt", @"sub\sub\d.txt"})
            {
               System.IO.File.WriteAllText(System.IO.Path.Combine(root, file), "x");
            }

            var failures = new List<string>();

            try
            {
               foreach (var (currentDirectory, input) in cases)
               {
                  Environment.CurrentDirectory = System.IO.Path.Combine(root, currentDirectory);

                  var expected = Join(System.IO.Directory.EnumerateFileSystemEntries(input, "*", SearchOption.AllDirectories));

                  Compare(failures, currentDirectory, input, "Enumerate", expected,
                     () => Join(Alphaleonis.Win32.Filesystem.Directory.EnumerateFileSystemEntries(input, "*", SearchOption.AllDirectories)));

                  Compare(failures, currentDirectory, input, "GetFileSystemEntryInfo", input,
                     () => Alphaleonis.Win32.Filesystem.Directory.GetFileSystemEntryInfo(input).FullPath);
               }
            }
            finally
            {
               Environment.CurrentDirectory = previousDirectory;
            }

            Assert.AreEqual(0, failures.Count, Environment.NewLine + string.Join(Environment.NewLine, failures));
         }
      }


      [TestMethod]
      public void AlphaFS_Directory_Enumeration_ThreadErrorModeIsUnchangedInCallerCode_Local_Success()
      {
         const uint noOpenFileErrorBox = 0x8000;

         using (var tempRoot = new TemporaryDirectory())
         {
            System.IO.File.WriteAllText(tempRoot.RandomTxtFileFullPath, "x");
            System.IO.File.WriteAllText(tempRoot.RandomTxtFileFullPath, "x");

            Assert.IsTrue(SetThreadErrorMode(noOpenFileErrorBox, out var previousMode));

            try
            {
               var seenModes = new List<uint>();

               foreach (var _ in Alphaleonis.Win32.Filesystem.Directory.EnumerateFiles(tempRoot.Directory.FullName))
               {
                  seenModes.Add(GetThreadErrorMode());
               }

               CollectionAssert.AreEqual(new[] {noOpenFileErrorBox, noOpenFileErrorBox}, seenModes);
               Assert.AreEqual(noOpenFileErrorBox, GetThreadErrorMode());
            }
            finally
            {
               SetThreadErrorMode(previousMode, out _);
            }
         }
      }


      private static string Join(IEnumerable<string> paths)
      {
         return string.Join(" | ", paths.OrderBy(path => path, StringComparer.Ordinal));
      }


      private static void Compare(ICollection<string> failures, string currentDirectory, string input, string api, string expected, Func<string> actual)
      {
         string result;

         try
         {
            result = actual();
         }
         catch (Exception ex)
         {
            result = ex.GetType().Name;
         }

         if (!string.Equals(expected, result, StringComparison.Ordinal))
         {
            failures.Add($"cwd=[{currentDirectory}] input=[{input}] {api}: expected=[{expected}] actual=[{result}]");
         }
      }


      [DllImport("kernel32.dll")]
      private static extern uint GetThreadErrorMode();


      [DllImport("kernel32.dll", SetLastError = true)]
      [return: MarshalAs(UnmanagedType.Bool)]
      private static extern bool SetThreadErrorMode(uint newMode, out uint oldMode);
   }
}
