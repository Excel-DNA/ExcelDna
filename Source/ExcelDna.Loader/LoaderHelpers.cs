//  Copyright (c) Govert van Drimmelen. All rights reserved.
//  Excel-DNA is licensed under the zlib license. See LICENSE.txt for details.

// TODO: Investigate again VSTO / .NET 2.0 security loading problem, 
//       and look at ExecutionContext.SuppressFlow 
//       More info: http://social.msdn.microsoft.com/forums/en-US/clr/thread/0a48607c-5a27-4d12-8e0f-160daed38ef2
//              and http://msdn.microsoft.com/en-us/magazine/cc163644.aspx (Abortable thread pool.)

using System;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace ExcelDna.Loader
{
    internal static class ProcessHelper
    {
        private const string AssumeExcelProcessEnvironmentVariable = "EXCELDNA_ASSUME_EXCEL_PROCESS";

        private static bool _isInitialized = false;
        private static bool _isRunningOnCluster;
        private static int _processMajorVersion;

        public static bool IsRunningOnCluster
        {
            get
            {
                EnsureInitialized();
                return _isRunningOnCluster;
            }
        }

        public static int ProcessMajorVersion
        {
            get
            {
                EnsureInitialized();
                return _processMajorVersion;
            }
        }

        public static bool SupportsClusterSafe
        {
            get
            {
                return IsRunningOnCluster || (ProcessMajorVersion >= 14);
            }
        }

        public static void CollectComObjects()
        {
            for (int i = 0; i < 10; ++i)
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();

                if (!Marshal.AreComObjectsAvailableForCleanup())
                    break;
            }
        }

        private static void EnsureInitialized()
        {
            if (!_isInitialized)
            {
#if BROWSER
                if (OperatingSystem.IsBrowser())
                {
                    // There is no process to ask. The host answers as Excel 2016 and later do.
                    _processMajorVersion = 16;
                    _isInitialized = true;
                    return;
                }
#endif
                Process hostProcess = Process.GetCurrentProcess();
                _isRunningOnCluster = !IsExcelHostProcess(hostProcess.ProcessName);
                _processMajorVersion = hostProcess.MainModule.FileVersionInfo.FileMajorPart;

                _isInitialized = true;
            }
        }

        private static bool IsExcelHostProcess(string processName)
        {
            return IsAssumeExcelProcessEnabled() ||
                   processName.Equals("EXCEL", StringComparison.InvariantCultureIgnoreCase) ||
                   processName.Equals("ET", StringComparison.InvariantCultureIgnoreCase);
        }

        private static bool IsAssumeExcelProcessEnabled()
        {
            string value = Environment.GetEnvironmentVariable(AssumeExcelProcessEnvironmentVariable);
            return value != null &&
                   (value.Equals("1", StringComparison.OrdinalIgnoreCase) ||
                    value.Equals("true", StringComparison.OrdinalIgnoreCase) ||
                    value.Equals("yes", StringComparison.OrdinalIgnoreCase));
        }
    }
}
