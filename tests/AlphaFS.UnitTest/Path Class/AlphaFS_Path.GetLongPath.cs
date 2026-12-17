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
   public partial class PathTest
   {
      // Pattern: <class>_<function>_<scenario>_<expected result>


      [TestMethod]
      public void AlphaFS_Path_GetLongPath_LocalAndNetwork_Success()
      {
         UnitTestConstants.PrintUnitTestHeader();

         var pathCnt = 0;
         var errorCnt = 0;

         foreach (var path in UnitTestConstants.InputPaths)
         {
            Console.WriteLine("#{0:000}\tInput Path: [{1}]", ++pathCnt, path);

            string actual = null;


            // AlphaFS
            try
            {
               actual = Alphaleonis.Win32.Filesystem.Path.GetLongPath(path);

               if (Alphaleonis.Win32.Filesystem.Path.IsUncPath(path))
               {
                  Assert.StartsWith(Alphaleonis.Win32.Filesystem.Path.LongPathUncPrefix, actual, "Path should start with a long unc path prefix.");
               }

               // A drive path such as C:\ gets the long path prefix; a bare "C:" does not.
               else if (path.Length > 2 && char.IsAsciiLetter(path[0]) && path[1] == ':')
               {
                  Assert.AreEqual(Alphaleonis.Win32.Filesystem.Path.LongPathPrefix + path, actual, "Path should start with a long path prefix.");
               }

               // Relative, root-relative and already prefixed paths are returned as they are.
               else
               {
                  Assert.AreEqual(path, actual, "Path should be returned unchanged.");
               }
            }
            catch (Exception ex)
            {
               Console.WriteLine("\tCaught [AlphaFS] {0}: [{1}]", ex.GetType().FullName, ex.Message.Replace(Environment.NewLine, "  "));

               errorCnt++;
            }

            Console.WriteLine("\t    AlphaFS   : [{0}]", actual ?? "null");

            Console.WriteLine();
         }


         Assert.AreEqual(0, errorCnt, "No errors were expected.");
      }
   }
}
