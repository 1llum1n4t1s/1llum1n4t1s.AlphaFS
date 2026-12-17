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
using System.Security.AccessControl;
using System.Security.Principal;

namespace AlphaFS.UnitTest
{
   public partial class AccessControlTest
   {
      // Pattern: <class>_<function>_<scenario>_<expected result>


      [TestMethod]
      public void File_SetAccessControl_LocalAndNetwork_Success()
      {
         UnitTestAssert.IsElevatedProcess();

         File_SetAccessControl(false);
         File_SetAccessControl(true);
      }


      private void File_SetAccessControl(bool isNetwork)
      {
         using var tempRoot = new TemporaryDirectory(isNetwork);
         var file = tempRoot.CreateFile();

         Console.WriteLine("Input File Path: [{0}]", file.FullName);


         var sysIO = System.IO.FileSystemAclExtensions.GetAccessControl(new System.IO.FileInfo(file.FullName));
         var sysIOaccessRules = sysIO.GetAccessRules(true, true, typeof(NTAccount));


         var alphaFS = Alphaleonis.Win32.Filesystem.File.GetAccessControl(file.FullName);
         var alphaFSaccessRules = alphaFS.GetAccessRules(true, true, typeof(NTAccount));
            

         Console.WriteLine("\n\tSystem.IO rules found: [{0}]\n\tAlphaFS rules found  : [{1}]", sysIOaccessRules.Count, alphaFSaccessRules.Count);


         Assert.HasCount(sysIOaccessRules.Count, alphaFSaccessRules);


         // Sanity check.
         UnitTestConstants.TestAccessRules(sysIO, alphaFS);

         Assert.IsFalse(sysIO.AreAccessRulesProtected);
         var originalRules = UnitTestConstants.DescribeAccessRules(sysIO);
         var originalExplicitRules = UnitTestConstants.DescribeAccessRules(sysIO, false);


         // Remove inherited properties.
         // Passing true for first parameter protects the new permission from inheritance,
         // and second parameter removes the existing inherited permissions 
         Console.WriteLine("\n\tRemove inherited properties and persist it.");
         alphaFS.SetAccessRuleProtection(true, false);
         Alphaleonis.Win32.Filesystem.File.SetAccessControl(file.FullName, alphaFS, AccessControlSections.Access);


         sysIO = System.IO.FileSystemAclExtensions.GetAccessControl(new System.IO.FileInfo(file.FullName), AccessControlSections.Access);
         alphaFS = new Alphaleonis.Win32.Filesystem.FileInfo(file.FullName).GetAccessControl(AccessControlSections.Access);

         // Sanity check.
         UnitTestConstants.TestAccessRules(sysIO, alphaFS);

         Assert.IsTrue(sysIO.AreAccessRulesProtected);
         CollectionAssert.AreEquivalent(originalExplicitRules, UnitTestConstants.DescribeAccessRules(sysIO));


         // Restore inherited properties.
         Console.WriteLine("\n\tRestore inherited properties and persist it.");
         alphaFS.SetAccessRuleProtection(false, true);
         Alphaleonis.Win32.Filesystem.File.SetAccessControl(file.FullName, alphaFS, AccessControlSections.Access);


         sysIO = System.IO.FileSystemAclExtensions.GetAccessControl(new System.IO.FileInfo(file.FullName), AccessControlSections.Access);
         alphaFS = Alphaleonis.Win32.Filesystem.File.GetAccessControl(file.FullName, AccessControlSections.Access);

         // Sanity check.
         UnitTestConstants.TestAccessRules(sysIO, alphaFS);

         Assert.IsFalse(sysIO.AreAccessRulesProtected);
         CollectionAssert.AreEquivalent(originalRules, UnitTestConstants.DescribeAccessRules(sysIO));
      }
   }
}
