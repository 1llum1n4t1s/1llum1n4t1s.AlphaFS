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

using System.Security;

namespace Alphaleonis.Win32.Filesystem
{
   public static partial class Path
   {
      /// <summary>指定された <paramref name="path"/> のルートを除いたディレクトリ情報を末尾に <see cref="DirectorySeparatorChar"/> 文字を付加して返します。</summary>
      /// <returns>
      ///   <para>指定された <paramref name="path"/> のルートを除き、末尾に <see cref="DirectorySeparatorChar"/> 文字を付加したディレクトリ情報。</para>
      ///   <para><paramref name="path"/> が <c>null</c> の場合は <c>null</c>。</para>
      /// </returns>
      /// <param name="transaction">トランザクション。</param>
      /// <param name="path">パス。</param>
      /// <param name="pathFormat">パスパラメータの形式を示します。</param>
      [SecurityCritical]
      private static string GetSuffixedDirectoryNameWithoutRootCore(KernelTransaction transaction, string path, PathFormat pathFormat)
      {
         var parentFolder = Directory.GetParentCore(transaction, path, pathFormat);

         if (null == parentFolder || null == parentFolder.Parent)
         {
            return null;
         }


         var tmpParent = parentFolder;

         string suffixedDirectoryNameWithoutRoot;
         
         do
         {
            suffixedDirectoryNameWithoutRoot = tmpParent.DisplayPath.Replace(parentFolder.Root.ToString(), string.Empty);

            if (null != tmpParent.Parent)
            {
               tmpParent = parentFolder.Parent.Parent;
            }

         } while (null != tmpParent && null != tmpParent.Root.Parent && null != tmpParent.Parent && !string.IsNullOrWhiteSpace(tmpParent.Parent.ToString()));


         return !string.IsNullOrWhiteSpace(suffixedDirectoryNameWithoutRoot)

            ? AddTrailingDirectorySeparator(suffixedDirectoryNameWithoutRoot.TrimStart(DirectorySeparatorChar), false)

            : null;
      }
   }
}
