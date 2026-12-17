using System;
using System.IO;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Threading.Tasks;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace AlphaFS.UnitTest
{
   /// <summary>読み取り専用属性を外しても削除が拒否される場合に、再試行が終わることを確かめる。</summary>
   [TestClass]
   public class AlphaFS_Delete_ReadOnly_DeniedByAclTest
   {
      [TestMethod]
      [Timeout(60000)]
      public void AlphaFS_File_Delete_ReadOnlyAndDeniedByAcl_ThrowsUnauthorizedAccessException_Local_Success()
      {
         using (var tempRoot = new TemporaryDirectory())
         {
            var file = new FileInfo(System.IO.Path.Combine(tempRoot.Directory.FullName, "locked.txt"));
            System.IO.File.WriteAllText(file.FullName, "x");
            file.Attributes = FileAttributes.ReadOnly;

            AssertDeniedDeleteEnds(tempRoot.Directory, file, () => Alphaleonis.Win32.Filesystem.File.Delete(file.FullName, true));
         }
      }


      [TestMethod]
      [Timeout(60000)]
      public void AlphaFS_Directory_Delete_ReadOnlyAndDeniedByAcl_ThrowsUnauthorizedAccessException_Local_Success()
      {
         using (var tempRoot = new TemporaryDirectory())
         {
            var folder = tempRoot.Directory.CreateSubdirectory("locked");
            folder.Attributes |= FileAttributes.ReadOnly;

            AssertDeniedDeleteEnds(tempRoot.Directory, folder, () => Alphaleonis.Win32.Filesystem.Directory.Delete(folder.FullName, false, true));
         }
      }


      [TestMethod]
      [Timeout(60000)]
      public void AlphaFS_Directory_Delete_Recursive_ReadOnlyFileDeniedByAcl_ThrowsUnauthorizedAccessException_Local_Success()
      {
         using (var tempRoot = new TemporaryDirectory())
         {
            var folder = tempRoot.Directory.CreateSubdirectory("tree");
            var file = new FileInfo(System.IO.Path.Combine(folder.FullName, "locked.txt"));
            System.IO.File.WriteAllText(file.FullName, "x");
            file.Attributes = FileAttributes.ReadOnly;

            AssertDeniedDeleteEnds(folder, file, () => Alphaleonis.Win32.Filesystem.Directory.Delete(folder.FullName, true, true));
         }
      }


      private static void AssertDeniedDeleteEnds(DirectoryInfo parent, FileSystemInfo target, Action delete)
      {
         var user = WindowsIdentity.GetCurrent().User;

         // 対象の DELETE と、親の「子の削除」を両方拒否しないと削除できてしまう。
         var denyOnTarget = new FileSystemAccessRule(user, FileSystemRights.Delete, AccessControlType.Deny);
         var denyOnParent = new FileSystemAccessRule(user, FileSystemRights.DeleteSubdirectoriesAndFiles, AccessControlType.Deny);

         Task deletion = null;
         var completed = false;

         try
         {
            SetRule(target, denyOnTarget, true);
            SetRule(parent, denyOnParent, true);

            deletion = Task.Run(() => Assert.ThrowsExactly<UnauthorizedAccessException>(delete));

            completed = Task.WaitAny(new[] {deletion}, TimeSpan.FromSeconds(10)) == 0;
         }
         finally
         {
            // ACL を戻すと、再試行が終わらない実装でも削除が成功してスレッドが抜ける。
            SetRule(target, denyOnTarget, false);
            SetRule(parent, denyOnParent, false);

            if (null != deletion)
            {
               Task.WaitAny(new[] {deletion}, TimeSpan.FromSeconds(10));
            }
         }

         Assert.IsTrue(completed, "削除が終了しませんでした。");

         deletion.GetAwaiter().GetResult();
      }


      private static void SetRule(FileSystemInfo target, FileSystemAccessRule rule, bool add)
      {
         target.Refresh();

         if (!target.Exists)
         {
            return;
         }

         if (target is DirectoryInfo directory)
         {
            var security = directory.GetAccessControl();
            Change(security, rule, add);
            directory.SetAccessControl(security);
         }

         else
         {
            var file = (FileInfo) target;
            var security = file.GetAccessControl();
            Change(security, rule, add);
            file.SetAccessControl(security);
         }
      }


      private static void Change(FileSystemSecurity security, FileSystemAccessRule rule, bool add)
      {
         if (add)
         {
            security.AddAccessRule(rule);
         }

         else
         {
            security.RemoveAccessRule(rule);
         }
      }
   }
}
