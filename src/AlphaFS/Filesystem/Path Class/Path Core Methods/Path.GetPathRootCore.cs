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
using System.Security;

namespace Alphaleonis.Win32.Filesystem
{
   public static partial class Path
   {
      /// <summary>指定されたパスのルートディレクトリ情報を取得します。</summary>
      /// <returns>
      ///   "C:\" のような <paramref name="path"/> のルートディレクトリ。
      ///   <paramref name="path"/> が <c>null</c> の場合は <c>null</c>、
      ///   <paramref name="path"/> にルートディレクトリ情報が含まれていない場合は空文字列を返します。
      /// </returns>
      /// <exception cref="ArgumentException"/>
      /// <param name="path">ルートディレクトリ情報を取得するパス。</param>
      /// <param name="checkInvalidPathChars"><c>true</c> の場合、<paramref name="path"/> の無効なパス文字をチェックします。</param>
      [SecurityCritical]
      internal static string GetPathRootCore(string path, bool checkInvalidPathChars)
      {
         if (null == path)
         {
            return null;
         }

         if (string.IsNullOrWhiteSpace(path))
         {
            throw new ArgumentException(Resources.Path_Is_Zero_Length_Or_Only_White_Space, nameof(path));
         }


         var pathRp = GetRegularPathCore(path,checkInvalidPathChars ? GetFullPathOptions.CheckInvalidPathChars : GetFullPathOptions.None, false);

         var rootLengthPath = GetRootLength(path, false);

         var rootLengthPathRp = GetRootLength(pathRp, false);


         // pathRp が空文字列かどうかをチェックする。

         if (rootLengthPathRp == 0 && path.StartsWith(LongPathPrefix, StringComparison.Ordinal))

         {
            return GetLongPathCore(path.Substring(0, rootLengthPath), GetFullPathOptions.None);
         }


         return path.StartsWith(LongPathUncPrefix, StringComparison.OrdinalIgnoreCase) ? GetLongPathCore(pathRp.Substring(0, rootLengthPathRp), GetFullPathOptions.None) : path.Substring(0, rootLengthPath);
      }
   }
}
