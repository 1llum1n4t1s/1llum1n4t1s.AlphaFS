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

using Alphaleonis.Win32.Network;
using Microsoft.Win32.SafeHandles;
using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.AccessControl;
using System.Text;

namespace Alphaleonis.Win32.Filesystem
{
   /// <summary>ローカルまたはリモートホストからデバイスリソース情報を取得するための静的メソッドを提供します。</summary>
   public static class Device
   {
      #region デバイスの列挙

      /// <summary>[AlphaFS] ローカルホスト上の利用可能な全デバイスを列挙します。</summary>
      /// <returns>ローカルホストからの <see cref="DeviceGuid"/> 型の <see cref="IEnumerable{DeviceInfo}"/> インスタンス。</returns>
      /// <param name="deviceGuid"><see cref="DeviceGuid"/> デバイスのいずれか。</param>
      [SecurityCritical]
      public static IEnumerable<DeviceInfo> EnumerateDevices(DeviceGuid deviceGuid)
      {
         return EnumerateDevicesCore(null, deviceGuid, true);
      }


      /// <summary>[AlphaFS] ローカルまたはリモートホスト上の <see cref="DeviceGuid"/> 型の利用可能な全デバイスを列挙します。</summary>
      /// <returns>指定された <paramref name="hostName"/> に対する <see cref="DeviceGuid"/> 型の <see cref="IEnumerable{DeviceInfo}"/> インスタンス。</returns>
      /// <param name="hostName">デバイスが存在するローカルまたはリモートホストの名前。<c>null</c> はローカルホストを参照します。</param>
      /// <param name="deviceGuid"><see cref="DeviceGuid"/> デバイスのいずれか。</param>
      [SecurityCritical]
      public static IEnumerable<DeviceInfo> EnumerateDevices(string hostName, DeviceGuid deviceGuid)
      {
         return EnumerateDevicesCore(hostName, deviceGuid, true);
      }




      /// <summary>[AlphaFS] ローカルまたはリモートホスト上の利用可能な全デバイスを列挙します。</summary>
      [SecurityCritical]
      internal static IEnumerable<DeviceInfo> EnumerateDevicesCore(string hostName, DeviceGuid deviceGuid, bool getAllProperties)
      {
         if (string.IsNullOrWhiteSpace(hostName))
         {
            hostName = Environment.MachineName;
         }


         // CM_Connect_Machine()
         // MSDN注記: Windows 8 および Windows Server 2012 以降、リモートマシンへのアクセス機能は削除されました。
         // これらのバージョンの Windows では、リモートマシンにアクセスできません。
         // http://msdn.microsoft.com/en-us/library/windows/hardware/ff537948%28v=vs.85%29.aspx


         var lastError = NativeMethods.CM_Connect_Machine(Host.GetUncName(hostName), out var safeMachineHandle);

         NativeMethods.IsValidHandle(safeMachineHandle, lastError);


         var classGuid = new Guid(GetDeviceGuidString(deviceGuid));


         // 指定されたマシンのデバイスツリーの「ルート」から開始します。

         using (safeMachineHandle)
         using (var safeHandle = NativeMethods.SetupDiGetClassDevsEx(ref classGuid, IntPtr.Zero, IntPtr.Zero, NativeMethods.SetupDiGetClassDevsExFlags.Present | NativeMethods.SetupDiGetClassDevsExFlags.DeviceInterface, IntPtr.Zero, hostName, IntPtr.Zero))
         {
            NativeMethods.IsValidHandle(safeHandle, Marshal.GetLastWin32Error());

            uint memberInterfaceIndex = 0;
            var interfaceStructSize = (uint)Marshal.SizeOf<NativeMethods.SP_DEVICE_INTERFACE_DATA>();
            var dataStructSize = (uint)Marshal.SizeOf<NativeMethods.SP_DEVINFO_DATA>();


            // デバイスインターフェースの列挙を開始します。

            while (true)
            {
               var interfaceData = new NativeMethods.SP_DEVICE_INTERFACE_DATA { cbSize = interfaceStructSize };

               var success = NativeMethods.SetupDiEnumDeviceInterfaces(safeHandle, IntPtr.Zero, ref classGuid, memberInterfaceIndex++, ref interfaceData);

               lastError = Marshal.GetLastWin32Error();

               if (!success)
               {
                  if (lastError != Win32Errors.NO_ERROR && lastError != Win32Errors.ERROR_NO_MORE_ITEMS)
                  {
                     NativeError.ThrowException(lastError, hostName);
                  }

                  break;
               }


               // DeviceInfo インスタンスを作成します。

               var diData = new NativeMethods.SP_DEVINFO_DATA {cbSize = dataStructSize};

               var deviceInfo = new DeviceInfo(hostName) {DevicePath = GetDeviceInterfaceDetail(safeHandle, ref interfaceData, ref diData).DevicePath};


               if (getAllProperties)
               {
                  deviceInfo.InstanceId = GetDeviceInstanceId(safeMachineHandle, hostName, diData);

                  SetDeviceProperties(safeHandle, deviceInfo, diData);
               }

               else
               {
                  SetMinimalDeviceProperties(safeHandle, deviceInfo, diData);
               }


               yield return deviceInfo;
            }
         }
      }


      #region プライベートヘルパー

      /// <summary><see cref="DeviceGuid"/> のデバイスインターフェースクラス GUID を返す。値は各メンバーの Description 属性と一致させる。</summary>
      /// <remarks>未定義の値は数値の文字列を返し、呼び出し側の <see cref="Guid"/> への変換で <see cref="FormatException"/> になる。</remarks>
      private static string GetDeviceGuidString(DeviceGuid deviceGuid) => deviceGuid switch
      {
         DeviceGuid.Bus1394 => "6BDD1FC1-810F-11d0-BEC7-08002BE2092F",
         DeviceGuid.Guid61883 => "7EBEFBC0-3200-11d2-B4C2-00A0C9697D07",
         DeviceGuid.ApplicationLaunchButton => "629758EE-986E-4D9E-8E47-DE27F8AB054D",
         DeviceGuid.Battery => "72631E54-78A4-11D0-BCF7-00AA00B7B32A",
         DeviceGuid.Lid => "4AFA3D52-74A7-11d0-be5e-00A0C9062857",
         DeviceGuid.Memory => "3FD0F03D-92E0-45FB-B75C-5ED8FFB01021",
         DeviceGuid.MessageIndicator => "CD48A365-FA94-4CE2-A232-A1B764E5D8B4",
         DeviceGuid.Processor => "97FADB10-4E33-40AE-359C-8BEF029DBDD0",
         DeviceGuid.SysButton => "4AFA3D53-74A7-11d0-be5e-00A0C9062857",
         DeviceGuid.ThermalZone => "4AFA3D51-74A7-11d0-be5e-00A0C9062857",
         DeviceGuid.Bluetooth => "0850302A-B344-4fda-9BE9-90576B8D46F0",
         DeviceGuid.Brightness => "FDE5BBA4-B3F9-46FB-BDAA-0728CE3100B4",
         DeviceGuid.DisplayAdapter => "5B45201D-F2F2-4F3B-85BB-30FF1F953599",
         DeviceGuid.I2C => "2564AA4F-DDDB-4495-B497-6AD4A84163D7",
         DeviceGuid.StillImage => "6BDD1FC6-810F-11D0-BEC7-08002BE2092F",
         DeviceGuid.Monitor => "E6F07B5F-EE97-4a90-B076-33F57BF4EAA7",
         DeviceGuid.OutputProtectionManagement => "BF4672DE-6B4E-4BE4-A325-68A91EA49C09",
         DeviceGuid.VideoOutputArrival => "1AD9E4F0-F88D-4360-BAB9-4C2D55E564CD",
         DeviceGuid.DisplayDeviceArrival => "1CA05180-A699-450A-9A0C-DE4FBE3DDD89",
         DeviceGuid.Hid => "4D1E55B2-F16F-11CF-88CB-001111000030",
         DeviceGuid.Keyboard => "884B96C3-56EF-11D1-BC8C-00A0C91405DD",
         DeviceGuid.Mouse => "378DE44C-56EF-11D1-BC8C-00A0C91405DD",
         DeviceGuid.Modem => "2C7089AA-2E0E-11D1-B114-00C04FC2AAE4",
         DeviceGuid.Network => "CAC88484-7515-4C03-82E6-71A87ABAC361",
         DeviceGuid.ComPort => "86E0D1E0-8089-11D0-9CE4-08003E301F73",
         DeviceGuid.Parallel => "97F76EF0-F883-11D0-AF1F-0000F800845C",
         DeviceGuid.ParallelClass => "811FC6A5-F728-11D0-A537-0000F8753ED1",
         DeviceGuid.SerialEnumBusEnumerator => "4D36E978-E325-11CE-BFC1-08002BE10318",
         DeviceGuid.CdromChanger => "53F56312-B6BF-11D0-94F2-00A0C91EFB8B",
         DeviceGuid.Cdrom => "53F56308-B6BF-11D0-94F2-00A0C91EFB8B",
         DeviceGuid.Disk => "53F56307-B6BF-11D0-94F2-00A0C91EFB8B",
         DeviceGuid.Floppy => "53F56311-B6BF-11D0-94F2-00A0C91EFB8B",
         DeviceGuid.MediumChanger => "53F56310-B6BF-11D0-94F2-00A0C91EFB8B",
         DeviceGuid.Partition => "53F5630A-B6BF-11D0-94F2-00A0C91EFB8B",
         DeviceGuid.StoragePort => "2ACCFE60-C130-11D2-B082-00A0C91EFB8B",
         DeviceGuid.Tape => "53F5630B-B6BF-11D0-94F2-00A0C91EFB8B",
         DeviceGuid.Volume => "53F5630D-B6BF-11D0-94F2-00A0C91EFB8B",
         DeviceGuid.WriteOnceDisk => "53F5630C-B6BF-11D0-94F2-00A0C91EFB8B",
         DeviceGuid.UsbDevice => "A5DCBF10-6530-11D2-901F-00C04FB951ED",
         DeviceGuid.UsbHostController => "3ABF6F2D-71C4-462A-8A92-1E6861E6AF27",
         DeviceGuid.UsbHub => "F18A0E88-C30C-11D0-8815-00A0C906BED8",
         DeviceGuid.Wpd => "6AC27878-A6FA-4155-BA85-F98F491D4F33",
         DeviceGuid.WpdPrivate => "BA0C718F-4DED-49B7-BDD3-FABE28661211",
         _ => deviceGuid.ToString()
      };


      [SecurityCritical]
      private static string GetDeviceInstanceId(SafeCmConnectMachineHandle safeMachineHandle, string hostName, NativeMethods.SP_DEVINFO_DATA diData)
      {
         uint ptrPrevious;

         var lastError = NativeMethods.CM_Get_Parent_Ex(out ptrPrevious, diData.DevInst, 0, safeMachineHandle);

         if (lastError != Win32Errors.CR_SUCCESS)
         {
            NativeError.ThrowException(lastError, hostName);
         }


         using var safeBuffer = new SafeGlobalMemoryBufferHandle(NativeMethods.DefaultNativeQueryBufferSize / 8);
         lastError = NativeMethods.CM_Get_Device_ID_Ex(diData.DevInst, safeBuffer, (uint) safeBuffer.Capacity, 0, safeMachineHandle);

         if (lastError != Win32Errors.CR_SUCCESS)
         {
            NativeError.ThrowException(lastError, hostName);
         }


         // デバイス InstanceID。例: "USB\VID_8087&PID_0A2B\5&2EDA7E1E&0&7", "SCSI\DISK&VEN_SANDISK&PROD_X400\4&288ED25&0&000200" など

         return safeBuffer.PtrToStringUni();
      }


      /// <summary>デバイスインターフェース詳細データ構造体を構築します。</summary>
      /// <returns>初期化された NativeMethods.SP_DEVICE_INTERFACE_DETAIL_DATA インスタンス。</returns>
      [SecurityCritical]
      private static NativeMethods.SP_DEVICE_INTERFACE_DETAIL_DATA GetDeviceInterfaceDetail(SafeHandle safeHandle, ref NativeMethods.SP_DEVICE_INTERFACE_DATA interfaceData, ref NativeMethods.SP_DEVINFO_DATA infoData)
      {
         var didd = new NativeMethods.SP_DEVICE_INTERFACE_DETAIL_DATA {cbSize = (uint) (IntPtr.Size == 4 ? 6 : 8)};

         var success = NativeMethods.SetupDiGetDeviceInterfaceDetail(safeHandle, ref interfaceData, ref didd, (uint) Marshal.SizeOf(didd), IntPtr.Zero, ref infoData);

         var lastError = Marshal.GetLastWin32Error();

         if (!success)
         {
            NativeError.ThrowException(lastError);
         }

         return didd;
      }


      [SecurityCritical]
      private static string GetDeviceRegistryProperty(SafeHandle safeHandle, NativeMethods.SP_DEVINFO_DATA infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum property)
      {
         var bufferSize = NativeMethods.DefaultNativeQueryBufferSize / 8; // 512

         while (true)
         {
            using var safeBuffer = new SafeGlobalMemoryBufferHandle(bufferSize);
            var success = NativeMethods.SetupDiGetDeviceRegistryProperty(safeHandle, ref infoData, property, IntPtr.Zero, safeBuffer, (uint) safeBuffer.Capacity, IntPtr.Zero);

            var lastError = Marshal.GetLastWin32Error();

            if (success)
            {
               var value = safeBuffer.PtrToStringUni();

               return !string.IsNullOrWhiteSpace(value) ? value.Trim() : null;
            }


            // MSDN: SetupDiGetDeviceRegistryProperty は、要求されたプロパティがデバイスに存在しない場合、
            // またはプロパティデータが無効な場合に ERROR_INVALID_DATA エラーコードを返します。

            if (lastError == Win32Errors.ERROR_INVALID_DATA)
            {
               return null;
            }


            bufferSize = GetDoubledBufferSizeOrThrowException(lastError, safeBuffer, bufferSize, property.ToString());
         }
      }



      [SecurityCritical]
      private static void SetDeviceProperties(SafeHandle safeHandle, DeviceInfo deviceInfo, NativeMethods.SP_DEVINFO_DATA infoData)
      {
         SetMinimalDeviceProperties(safeHandle, deviceInfo, infoData);


         deviceInfo.CompatibleIds = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.CompatibleIds);

         deviceInfo.Driver = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.Driver);

         deviceInfo.EnumeratorName = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.EnumeratorName);

         deviceInfo.HardwareId = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.HardwareId);

         deviceInfo.LocationInformation = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.LocationInformation);

         deviceInfo.LocationPaths = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.LocationPaths);

         deviceInfo.Manufacturer = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.Manufacturer);

         deviceInfo.Service = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.Service);
      }


      [SecurityCritical]
      private static void SetMinimalDeviceProperties(SafeHandle safeHandle, DeviceInfo deviceInfo, NativeMethods.SP_DEVINFO_DATA infoData)
      {
         deviceInfo.BaseContainerId = new Guid(GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.BaseContainerId));

         deviceInfo.ClassGuid = new Guid(GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.ClassGuid));

         deviceInfo.DeviceClass = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.Class);

         deviceInfo.DeviceDescription = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.DeviceDescription);

         deviceInfo.FriendlyName = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.FriendlyName);

         deviceInfo.PhysicalDeviceObjectName = GetDeviceRegistryProperty(safeHandle, infoData, NativeMethods.SetupDiGetDeviceRegistryPropertyEnum.PhysicalDeviceObjectName);
      }


      [SecurityCritical]
      internal static int GetDoubledBufferSizeOrThrowException(int lastError, SafeHandle safeBuffer, int bufferSize, string pathForException)
      {
         if (null != safeBuffer && !safeBuffer.IsClosed)
         {
            safeBuffer.Close();
         }


         switch ((uint) lastError)
         {
            case Win32Errors.ERROR_MORE_DATA:
            case Win32Errors.ERROR_INSUFFICIENT_BUFFER:
               bufferSize *= 2;
               break;


            default:
               NativeMethods.IsValidHandle(safeBuffer, lastError, string.Format(CultureInfo.InvariantCulture, "Buffer size: {0}. Path: {1}", bufferSize.ToString(CultureInfo.InvariantCulture), pathForException));
               break;
         }


         return bufferSize;
      }
      

      /// <summary>十分なメモリが割り当てられるまで、指定された入力で InvokeIoControl を繰り返し呼び出します。</summary>
      [SecurityCritical]
      private static void InvokeIoControlUnknownSize<T>(SafeFileHandle handle, uint controlCode, T input, uint increment = 128) where T : struct
      {
         var inputSize = (uint)Marshal.SizeOf(input);
         var outputLength = increment;

         var pInput = Marshal.AllocHGlobal((int)inputSize);
         try
         {
            Marshal.StructureToPtr(input, pInput, false);

            do
            {
               var pOutput = Marshal.AllocHGlobal((int)outputLength);
               try
               {
                  var success = NativeMethods.DeviceIoControlUnknownSize(handle, controlCode, pInput, inputSize, pOutput, outputLength, out var bytesReturned, IntPtr.Zero);

                  var lastError = Marshal.GetLastWin32Error();
                  if (!success)
                  {
                     switch ((uint)lastError)
                     {
                        case Win32Errors.ERROR_MORE_DATA:
                        case Win32Errors.ERROR_INSUFFICIENT_BUFFER:
                           outputLength += increment;
                           break;
                        default:
                           if (lastError != Win32Errors.ERROR_SUCCESS)
                           {
                              NativeError.ThrowException(lastError);
                           }
                           break;
                     }
                  }
                  else
                  {
                     break;
                  }
               }
               finally
               {
                  Marshal.FreeHGlobal(pOutput);
               }
            } while (true);
         }
         finally
         {
            Marshal.FreeHGlobal(pInput);
         }
      }

      #endregion // プライベートヘルパー


      #endregion // デバイスの列挙


      #region 圧縮

      /// <summary>[AlphaFS] ファイル単位およびディレクトリ単位の圧縮をサポートするボリューム上のファイルまたはディレクトリの NTFS 圧縮状態を設定します。</summary>
      /// <param name="transaction">トランザクション。</param>
      /// <param name="isFolder"><paramref name="path"/> がファイルかディレクトリかを指定します。</param>
      /// <param name="path">圧縮または展開するフォルダーまたはファイルを記述するパス。</param>
      /// <param name="compress"><c>true</c> = 圧縮、<c>false</c> = 展開</param>
      /// <param name="pathFormat">パスパラメーターの形式を示します。</param>
      [SecurityCritical]
      internal static void ToggleCompressionCore(KernelTransaction transaction, bool isFolder, string path, bool compress, PathFormat pathFormat)
      {
         using var handle = File.CreateFileCore(transaction, isFolder, path, ExtendedFileAttributes.BackupSemantics, null, FileMode.Open, FileSystemRights.Modify, FileShare.None, true, false, pathFormat);
         InvokeIoControlUnknownSize(handle, NativeMethods.FSCTL_SET_COMPRESSION, compress ? 1 : 0);
      }

      #endregion // 圧縮


      #region リンク

      /// <summary>[AlphaFS] NTFS ディレクトリジャンクションを作成します（CMD コマンド "MKLINK /J" と同等）。</summary>
      internal static void CreateDirectoryJunction(SafeFileHandle safeHandle, string directoryPath)
      {
         var targetDirBytes = Encoding.Unicode.GetBytes(Path.NonInterpretedPathPrefix + Path.GetRegularPathCore(directoryPath, GetFullPathOptions.AddTrailingDirectorySeparator, false));

         var header = new NativeMethods.ReparseDataBufferHeader
         {
            ReparseTag = ReparsePointTag.MountPoint,
            ReparseDataLength = (ushort) (targetDirBytes.Length + 12)
         };

         var mountPoint = new NativeMethods.MountPointReparseBuffer
         {
            SubstituteNameOffset = 0,
            SubstituteNameLength = (ushort) targetDirBytes.Length,
            PrintNameOffset = (ushort) (targetDirBytes.Length + UnicodeEncoding.CharSize),
            PrintNameLength = 0
         };

         var reparseDataBuffer = new NativeMethods.REPARSE_DATA_BUFFER
         {
            ReparseTag = header.ReparseTag,
            ReparseDataLength = header.ReparseDataLength,

            SubstituteNameOffset = mountPoint.SubstituteNameOffset,
            SubstituteNameLength = mountPoint.SubstituteNameLength,
            PrintNameOffset = mountPoint.PrintNameOffset,
            PrintNameLength = mountPoint.PrintNameLength,

            PathBuffer = new byte[NativeMethods.MAXIMUM_REPARSE_DATA_BUFFER_SIZE - 16] // 16368
         };

         targetDirBytes.CopyTo(reparseDataBuffer.PathBuffer, 0);


         using var safeBuffer = new SafeGlobalMemoryBufferHandle(Marshal.SizeOf(reparseDataBuffer));
         safeBuffer.StructureToPtr(reparseDataBuffer, false);

         uint bytesReturned;
         var succes = NativeMethods.DeviceIoControl2(safeHandle, NativeMethods.FSCTL_SET_REPARSE_POINT, safeBuffer, (uint) (targetDirBytes.Length + 20), IntPtr.Zero, 0, out bytesReturned, IntPtr.Zero);

         var lastError = Marshal.GetLastWin32Error();
         if (!succes)
         {
            NativeError.ThrowException(lastError, directoryPath);
         }
      }


      /// <summary>[AlphaFS] NTFS ディレクトリジャンクションを削除します。</summary>
      internal static void DeleteDirectoryJunction(SafeFileHandle safeHandle)
      {
         var reparseDataBuffer = new NativeMethods.REPARSE_DATA_BUFFER
         {
            ReparseTag = ReparsePointTag.MountPoint,
            ReparseDataLength = 0,
            PathBuffer = new byte[NativeMethods.MAXIMUM_REPARSE_DATA_BUFFER_SIZE - 16] // 16368
         };


         using var safeBuffer = new SafeGlobalMemoryBufferHandle(Marshal.SizeOf(reparseDataBuffer));
         safeBuffer.StructureToPtr(reparseDataBuffer, false);

         uint bytesReturned;
         var success = NativeMethods.DeviceIoControl2(safeHandle, NativeMethods.FSCTL_DELETE_REPARSE_POINT, safeBuffer, NativeMethods.REPARSE_DATA_BUFFER_HEADER_SIZE, IntPtr.Zero, 0, out bytesReturned, IntPtr.Zero);

         var lastError = Marshal.GetLastWin32Error();
         if (!success)
         {
            NativeError.ThrowException(lastError);
         }
      }


      /// <summary>[AlphaFS] NTFS ファイルシステム上のマウントポイントまたはシンボリックリンクのターゲットに関する情報を取得します。</summary>
      /// <exception cref="NotAReparsePointException"/>
      /// <exception cref="UnrecognizedReparsePointException"/>
      [SecurityCritical]
      internal static LinkTargetInfo GetLinkTargetInfo(SafeFileHandle safeHandle, string reparsePath)
      {
         using var safeBuffer = GetLinkTargetData(safeHandle, reparsePath);
         var header = safeBuffer.PtrToStructure<NativeMethods.ReparseDataBufferHeader>(0);

         var marshalReparseBuffer = (int) Marshal.OffsetOf<NativeMethods.ReparseDataBufferHeader>("data");

         var dataOffset = (int) (marshalReparseBuffer + (header.ReparseTag == ReparsePointTag.MountPoint
            ? Marshal.OffsetOf<NativeMethods.MountPointReparseBuffer>("data")
            : Marshal.OffsetOf<NativeMethods.SymbolicLinkReparseBuffer>("data")).ToInt64());

         var dataBuffer = new byte[NativeMethods.MAXIMUM_REPARSE_DATA_BUFFER_SIZE - dataOffset];


         switch (header.ReparseTag)
         {
            // MountPoint はジャンクションまたはマウントされたドライブです（マウントされたドライブは "\??\Volume" で始まります）。

            case ReparsePointTag.MountPoint:
               var mountPoint = safeBuffer.PtrToStructure<NativeMethods.MountPointReparseBuffer>(marshalReparseBuffer);

               safeBuffer.CopyTo(dataOffset, dataBuffer);

               return new LinkTargetInfo(
                  Encoding.Unicode.GetString(dataBuffer, mountPoint.SubstituteNameOffset, mountPoint.SubstituteNameLength),
                  Encoding.Unicode.GetString(dataBuffer, mountPoint.PrintNameOffset, mountPoint.PrintNameLength));


            case ReparsePointTag.SymLink:
               var symLink = safeBuffer.PtrToStructure<NativeMethods.SymbolicLinkReparseBuffer>(marshalReparseBuffer);

               safeBuffer.CopyTo(dataOffset, dataBuffer);

               return new SymbolicLinkTargetInfo(
                  Encoding.Unicode.GetString(dataBuffer, symLink.SubstituteNameOffset, symLink.SubstituteNameLength),
                  Encoding.Unicode.GetString(dataBuffer, symLink.PrintNameOffset, symLink.PrintNameLength), symLink.Flags);


            default:
               throw new UnrecognizedReparsePointException(reparsePath);
         }
      }


      /// <summary>[AlphaFS] NTFS ファイルシステム上のマウントポイントまたはシンボリックリンクのターゲットに関する情報を取得します。</summary>
      /// <exception cref="NotAReparsePointException"/>
      /// <exception cref="UnrecognizedReparsePointException"/>
      [SuppressMessage("Microsoft.Reliability", "CA2000:Dispose objects before losing scope", Justification = "Disposing is controlled.")]
      [SecurityCritical]
      private static SafeGlobalMemoryBufferHandle GetLinkTargetData(SafeFileHandle safeHandle, string reparsePath)
      {
         var safeBuffer = new SafeGlobalMemoryBufferHandle(NativeMethods.MAXIMUM_REPARSE_DATA_BUFFER_SIZE);

         while (true)
         {
            var success = NativeMethods.DeviceIoControl(safeHandle, NativeMethods.FSCTL_GET_REPARSE_POINT, IntPtr.Zero, 0, safeBuffer, (uint) safeBuffer.Capacity, out var bytesReturned, IntPtr.Zero);

            var lastError = Marshal.GetLastWin32Error();
            if (!success)
            {
               switch ((uint) lastError)
               {
                  case Win32Errors.ERROR_MORE_DATA:
                  case Win32Errors.ERROR_INSUFFICIENT_BUFFER:

                     // 最大サイズを既に使用しているため、通常は発生しません。

                     if (safeBuffer.Capacity < bytesReturned)
                     {
                        safeBuffer.Close();
                     }
                     break;


                  default:
                     if (lastError != Win32Errors.ERROR_SUCCESS)
                     {
                        NativeError.ThrowException(lastError, reparsePath);
                     }
                     break;
               }
            }

            else
            {
               break;
            }
         }


         return safeBuffer;
      }

      #endregion // リンク
   }
}
