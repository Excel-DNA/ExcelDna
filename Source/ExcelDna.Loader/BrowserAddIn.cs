//  Copyright (c) Govert van Drimmelen. All rights reserved.
//  Excel-DNA is licensed under the zlib license. See LICENSE.txt for details.

#if BROWSER

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices.JavaScript;
using System.Runtime.Versioning;
using ExcelDna.Integration;

namespace ExcelDna.Loader
{
    // The add-in's exports in a browser, where the add-in and its .NET runtime are WebAssembly in one Worker.
    // The host's script calls these methods where Excel would call an .xll's exports, and serves Excel12.
    // Operands are the C API's own structures in the runtime's memory, with 32-bit pointers, so everything
    // from the marshalling up is what runs on Windows.
    [SupportedOSPlatform("browser")]
    public static unsafe partial class BrowserAddIn
    {
        // The registered functions, by the number in their exported name (f0, f1, ...).
        static readonly List<Delegate> _procedures = new List<Delegate>();
        static readonly Dictionary<string, byte[]> _resources = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        static bool _initialized;

        [JSImport("excel12", "ExcelDna")]
        private static partial int Excel12(int function, int count, int operands, int result);

        // What the host packed with the add-in under a name: its .dna file is __MAIN__.
        [JSExport]
        internal static void AddResource(string name, byte[] content) => _resources[name] = content;

        [JSExport]
        internal static int AutoOpen()
        {
            if (!_initialized)
            {
                XlCallImpl.Excel12v = (function, count, operands, result) => Excel12(function, count, (int)operands, (int)result);
                if (XlCallImpl.TryExcelImpl(XlCallImpl.xlGetName, out object file) != XlCall.XlReturn.XlReturnSuccess) return 0;
                if (!XlAddIn.InitializeBrowser((string)file, GetResourceBytes)) return 0;
                _initialized = true;
            }
            return XlAddIn.XlAutoOpen();
        }

        [JSExport]
        internal static int AutoClose()
        {
            int result = XlAddIn.XlAutoClose();
            XlAddIn.XlAutoRemove();
            _procedures.Clear();
            return result;
        }

        [JSExport]
        internal static void AutoFree(int result) => XlAddIn.XlAutoFree12(result);

        [JSExport]
        internal static int RegistrationInfo(int version) => (int)XlAddIn.RegistrationInfo(version);

        [JSExport]
        internal static int Procedures() => _procedures.Count;

        // Call a registered function with `count` pointers from `arguments` on; its result is a pointer, or 0.
        [JSExport]
        internal static int Call(int procedure, int count, int arguments)
        {
            IntPtr* p = (IntPtr*)arguments;
            switch (_procedures[procedure])
            {
                case XlDirectMarshalTypes.XlFunc0 f: return (int)f();
                case XlDirectMarshalTypes.XlFunc1 f: return (int)f(p[0]);
                case XlDirectMarshalTypes.XlFunc2 f: return (int)f(p[0], p[1]);
                case XlDirectMarshalTypes.XlFunc3 f: return (int)f(p[0], p[1], p[2]);
                case XlDirectMarshalTypes.XlFunc4 f: return (int)f(p[0], p[1], p[2], p[3]);
                case Delegate any:
                    object[] boxed = new object[count];
                    for (int i = 0; i < count; i++) boxed[i] = p[i];
                    return any.DynamicInvoke(boxed) is IntPtr result ? (int)result : 0;
            }
            throw new InvalidOperationException("No such procedure: " + procedure);
        }

        internal static void SetProcedure(int index, Delegate procedure)
        {
            // An index whose registration failed is used again.
            if (index < _procedures.Count) _procedures[index] = procedure;
            else _procedures.Add(procedure);
        }

        // An add-in without a .dna file exports what its own library does, as the Windows package's default file says.
        static byte[] GetResourceBytes(string name, int type) => _resources.TryGetValue(name, out byte[] content) ? content : null;

        // The runtime has the add-in's assemblies already: the publish step made them part of its application.
        internal static Assembly LoadAssembly(string path) => Assembly.Load(new AssemblyName(Path.GetFileNameWithoutExtension(path)));
    }
}

#endif
