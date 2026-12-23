//  Copyright (c) Govert van Drimmelen. All rights reserved.
//  Excel-DNA is licensed under the zlib license. See LICENSE.txt for details.

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using ExcelDna.Logging;

namespace ExcelDna.Integration.Rtd
{
    // Linux (DNA Calc dc-5rwgm): RTD servers without COM. Excel creates an RTD server through COM from its ProgId and calls it
    // as an IRtdServer; here the host application (DNA Calc) calls the add-in's native exports instead (DnaCalcRtdCreate,
    // DnaCalcRtdServerStart, ...ConnectData, ...RefreshData, ...DisconnectData, ...Heartbeat, ...ServerTerminate; the ABI is
    // documented in DNA Calc's calc_xll_host::rtd). The native host forwards them to the table this class registers at
    // xlAutoOpen. RtdRegistration.TryRTD offers the server object under its fresh ProgId just before its xlfRtd call, as it
    // registers a class factory on Windows; the host takes it from there. UpdateNotify goes straight to the host's callback,
    // which only records the notice: the host calls RefreshData on its own thread, under its throttle.
    internal static class LinuxRtd
    {
        const int S_OK = 0;
        const int E_FAIL = unchecked((int)0x80004005);
        const int E_UNEXPECTED = unchecked((int)0x8000FFFF);
        const int DISP_E_TYPEMISMATCH = unchecked((int)0x80020005);
        const int DISP_E_PARAMNOTFOUND = unchecked((int)0x80020004);

        static readonly object _lock = new object();
        // ProgId (case-insensitive, as COM's) -> server object offered by TryRTD and not yet taken by the host.
        static readonly Dictionary<string, IRtdServer> _offered = new Dictionary<string, IRtdServer>(StringComparer.OrdinalIgnoreCase);
        // ProgId -> RTD server class registered through ComServer.DllRegisterServer (the registry's part on Windows).
        static readonly Dictionary<string, Type> _classes = new Dictionary<string, Type>(StringComparer.OrdinalIgnoreCase);
        // Server handle -> server object the host created.
        static readonly Dictionary<long, IRtdServer> _servers = new Dictionary<long, IRtdServer>();
        static long _nextHandle;
        static bool _available;
        static RtdUpdateSynchronization _updateSync;

        [StructLayout(LayoutKind.Sequential)]
        struct ManagedTable
        {
            public IntPtr Create, ServerStart, ConnectData, RefreshData, DisconnectData, Heartbeat, ServerTerminate;
        }
        [StructLayout(LayoutKind.Sequential)]
        internal struct RtdValue
        {
            public int Vt;
            public int Reserved;
            public double Number;
            public IntPtr Text;
            public int Length;
            public int Reserved2;
        }
        [StructLayout(LayoutKind.Sequential)]
        struct Events
        {
            public IntPtr Context, UpdateNotify, HeartbeatInterval, SetHeartbeatInterval, Disconnect;
        }

        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate int HostVersionFn();
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate void SetTableFn(IntPtr table);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate long CreateFn(IntPtr progId);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate int ServerStartFn(long server, IntPtr events, out int started);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate int ConnectDataFn(long server, int topic, IntPtr strings, int count, IntPtr sink, IntPtr context);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate int RefreshDataFn(long server, IntPtr sink, IntPtr context, out int count);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate int DisconnectDataFn(long server, int topic);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate int HeartbeatFn(long server, out int alive);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate int ServerTerminateFn(long server);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate int SinkFn(IntPtr context, int status, int topic, ref RtdValue value);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate void EventFn(IntPtr context);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate int GetIntervalFn(IntPtr context);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate int SetIntervalFn(IntPtr context, int value);

        // The delegates the native table points at; kept alive for the life of the process.
        static readonly CreateFn _create = Create;
        static readonly ServerStartFn _serverStart = ServerStart;
        static readonly ConnectDataFn _connectData = ConnectData;
        static readonly RefreshDataFn _refreshData = RefreshData;
        static readonly DisconnectDataFn _disconnectData = DisconnectData;
        static readonly HeartbeatFn _heartbeat = Heartbeat;
        static readonly ServerTerminateFn _serverTerminate = ServerTerminate;
        static SetTableFn _setTable;

        internal static bool Available { get { return _available; } }
        internal static RtdUpdateSynchronization UpdateSynchronization { get { return _available ? _updateSync : null; } }

        // At xlAutoOpen: when the native host exports the RTD table and the host application drives it, register.
        internal static void Register(bool isAutoOpen)
        {
            if (!isAutoOpen || _available) return;
            try
            {
                IntPtr library = NativeLibrary.Load(DnaLibrary.XllPath);
                IntPtr version, set;
                if (!NativeLibrary.TryGetExport(library, "DnaCalcRtdHostVersion", out version) ||
                    !NativeLibrary.TryGetExport(library, "DnaCalcSetRtdManaged", out set))
                    return;
                if (Marshal.GetDelegateForFunctionPointer<HostVersionFn>(version)() < 1)
                {
                    Logger.Initialization.Info("LinuxRtd - the host does not drive RTD servers: RTD is not available");
                    return;
                }
                _setTable = Marshal.GetDelegateForFunctionPointer<SetTableFn>(set);
                ManagedTable table = new ManagedTable
                {
                    Create = Marshal.GetFunctionPointerForDelegate(_create),
                    ServerStart = Marshal.GetFunctionPointerForDelegate(_serverStart),
                    ConnectData = Marshal.GetFunctionPointerForDelegate(_connectData),
                    RefreshData = Marshal.GetFunctionPointerForDelegate(_refreshData),
                    DisconnectData = Marshal.GetFunctionPointerForDelegate(_disconnectData),
                    Heartbeat = Marshal.GetFunctionPointerForDelegate(_heartbeat),
                    ServerTerminate = Marshal.GetFunctionPointerForDelegate(_serverTerminate),
                };
                IntPtr block = Marshal.AllocHGlobal(Marshal.SizeOf<ManagedTable>());
                try
                {
                    Marshal.StructureToPtr(table, block, false);
                    _setTable(block);   // the native host copies the table
                }
                finally
                {
                    Marshal.FreeHGlobal(block);
                }
                _updateSync = RtdUpdateSynchronization.CreateDirect();
                _available = true;
            }
            catch (Exception ex)
            {
                Logger.Initialization.Warn("LinuxRtd - RTD registration failed: " + ex.Message);
            }
        }

        internal static void Unregister()
        {
            if (!_available) return;
            _available = false;
            try { _setTable(IntPtr.Zero); } catch (Exception) { }
            lock (_lock) { _offered.Clear(); }
        }

        internal static void Offer(string progId, object server)
        {
            IRtdServer rtdServer = server as IRtdServer;
            if (rtdServer == null) throw new InvalidOperationException("RTD server object does not implement IRtdServer: " + server.GetType().FullName);
            lock (_lock) { _offered[progId] = rtdServer; }
        }

        internal static void RegisterClass(string progId, Type type)
        {
            if (progId == null || type == null) return;
            lock (_lock) { _classes[progId] = type; }
        }

        internal static void UnregisterClass(string progId)
        {
            if (progId == null) return;
            lock (_lock) { _classes.Remove(progId); }
        }

        internal static void Withdraw(string progId)
        {
            lock (_lock) { _offered.Remove(progId); }
        }

        static IRtdServer Server(long handle)
        {
            lock (_lock)
            {
                IRtdServer server;
                return _servers.TryGetValue(handle, out server) ? server : null;
            }
        }

        static int Failure(Exception ex, string method)
        {
            Logger.RtdServer.Error("Error in RTD server {0}: {1}", method, ex.ToString());
            return ex.HResult < 0 ? ex.HResult : E_FAIL;
        }

        static long Create(IntPtr progIdPointer)
        {
            try
            {
                string progId = Marshal.PtrToStringUni(progIdPointer);
                Type registered = null;
                IRtdServer server = null;
                lock (_lock)
                {
                    if (progId == null) return 0;
                    if (_offered.TryGetValue(progId, out server)) _offered.Remove(progId);
                    else if (!_classes.TryGetValue(progId, out registered)) return 0;
                }
                if (server == null)
                {
                    // A registered class, created as COM creates it from its ProgId: one new instance per server start.
                    object instance;
                    using (XlCall.Suspend()) { instance = Activator.CreateInstance(registered); }
#if COM_GENERATED
                    server = (IRtdServer)instance;
#else
                    server = instance as IRtdServer ?? new RtdServerWrapper(instance, progId);
#endif
                }
                lock (_lock)
                {
                    long handle = ++_nextHandle;
                    _servers[handle] = server;
                    return handle;
                }
            }
            catch (Exception ex)
            {
                Failure(ex, "Create");
                return 0;
            }
        }

        static int ServerStart(long handle, IntPtr events, out int started)
        {
            started = 0;
            try
            {
                IRtdServer server = Server(handle);
                if (server == null || events == IntPtr.Zero) return E_UNEXPECTED;
                started = server.ServerStart(new HostUpdateEvent(Marshal.PtrToStructure<Events>(events)));
                return S_OK;
            }
            catch (Exception ex) { return Failure(ex, "ServerStart"); }
        }

        static int ConnectData(long handle, int topic, IntPtr strings, int count, IntPtr sink, IntPtr context)
        {
            try
            {
                IRtdServer server = Server(handle);
                if (server == null || sink == IntPtr.Zero || count < 0) return E_UNEXPECTED;
                // As a SAFEARRAY of VARIANT strings arrives through COM: an object[] of strings.
                Array topicStrings = new object[count];
                for (int i = 0; i < count; i++)
                    topicStrings.SetValue(Marshal.PtrToStringUni(Marshal.ReadIntPtr(strings, i * IntPtr.Size)), i);
                bool newValues = true;
                object value = server.ConnectData(topic, ref topicStrings, ref newValues);
                Deliver(sink, context, 0, topic, value);
                return S_OK;
            }
            catch (Exception ex) { return Failure(ex, "ConnectData"); }
        }

        static int RefreshData(long handle, IntPtr sink, IntPtr context, out int count)
        {
            count = 0;
            try
            {
                IRtdServer server = Server(handle);
                if (server == null || sink == IntPtr.Zero) return E_UNEXPECTED;
                int topicCount = 0;
                Array result = server.RefreshData(ref topicCount);
                count = topicCount;
                if (result == null) return topicCount == 0 ? S_OK : E_UNEXPECTED;
                // The two-row SAFEARRAY Excel reads: topic IDs in row 0, values in row 1, one column per topic.
                if (result.Rank != 2 || result.GetLength(0) != 2 || topicCount < 0 || result.GetLength(1) != topicCount)
                    return DISP_E_TYPEMISMATCH;
                int row = result.GetLowerBound(0), first = result.GetLowerBound(1);
                for (int column = 0; column < topicCount; column++)
                {
                    object id = result.GetValue(row, first + column);
                    if (!(id is int))
                        Deliver(sink, context, DISP_E_TYPEMISMATCH, 0, null);
                    else
                        Deliver(sink, context, 0, (int)id, result.GetValue(row + 1, first + column));
                }
                return S_OK;
            }
            catch (Exception ex) { return Failure(ex, "RefreshData"); }
        }

        static int DisconnectData(long handle, int topic)
        {
            try
            {
                IRtdServer server = Server(handle);
                if (server == null) return E_UNEXPECTED;
                server.DisconnectData(topic);
                return S_OK;
            }
            catch (Exception ex) { return Failure(ex, "DisconnectData"); }
        }

        static int Heartbeat(long handle, out int alive)
        {
            alive = 0;
            try
            {
                IRtdServer server = Server(handle);
                if (server == null) return E_UNEXPECTED;
                alive = server.Heartbeat();
                return S_OK;
            }
            catch (Exception ex) { return Failure(ex, "Heartbeat"); }
        }

        static int ServerTerminate(long handle)
        {
            try
            {
                IRtdServer server = Server(handle);
                if (server == null) return E_UNEXPECTED;
                lock (_lock) { _servers.Remove(handle); }
                server.ServerTerminate();
                return S_OK;
            }
            catch (Exception ex) { return Failure(ex, "ServerTerminate"); }
        }

        // One value to the host's sink, with the VARIANT type it would have crossing COM.
        static void Deliver(IntPtr sink, IntPtr context, int status, int topic, object value)
        {
            GCHandle pin = default(GCHandle);
            try
            {
                RtdValue variant = ToVariant(value, ref pin);
                Marshal.GetDelegateForFunctionPointer<SinkFn>(sink)(context, status, topic, ref variant);
            }
            finally
            {
                if (pin.IsAllocated) pin.Free();
            }
        }

        // The VARIANT type .NET's COM marshalling gives an object (VT_* numbers); the host applies the COM transport's rule.
        internal static RtdValue ToVariant(object value, ref GCHandle pin)
        {
            RtdValue v = new RtdValue();
            if (value is Enum) value = Convert.ChangeType(value, Enum.GetUnderlyingType(value.GetType()));
            switch (value)
            {
                case null: v.Vt = 0; break;
                case DBNull _: v.Vt = 1; break;
                case short x: v.Vt = 2; v.Number = x; break;
                case int x: v.Vt = 3; v.Number = x; break;
                case float x: v.Vt = 4; v.Number = x; break;
                case double x: v.Vt = 5; v.Number = x; break;
                case DateTime x: v.Vt = 7; v.Number = x.ToOADate(); break;
                case string x:
                    v.Vt = 8;
                    pin = GCHandle.Alloc(x, GCHandleType.Pinned);
                    v.Text = pin.AddrOfPinnedObject();
                    v.Length = x.Length;
                    break;
                case ErrorWrapper x: v.Vt = 10; v.Number = x.ErrorCode; break;
                case System.Reflection.Missing _: v.Vt = 10; v.Number = DISP_E_PARAMNOTFOUND; break;
                case bool x: v.Vt = 11; v.Number = x ? -1 : 0; break;
                case decimal x: v.Vt = 14; v.Number = (double)x; break;
                case sbyte x: v.Vt = 16; v.Number = x; break;
                case byte x: v.Vt = 17; v.Number = x; break;
                case ushort x: v.Vt = 18; v.Number = x; break;
                case char x: v.Vt = 18; v.Number = x; break;
                case uint x: v.Vt = 19; v.Number = x; break;
                case long x: v.Vt = 20; v.Number = x; break;
                case ulong x: v.Vt = 21; v.Number = x; break;
                case Array _: v.Vt = 0x2000 | 12; break;
                default: v.Vt = 9; break;   // any other object crosses as an IDispatch
            }
            return v;
        }

        // The host's update callback (Excel's IRTDUpdateEvent): it records the notice; any thread may call it.
        sealed class HostUpdateEvent : IRTDUpdateEvent
        {
            readonly IntPtr _context;
            readonly EventFn _updateNotify, _disconnect;
            readonly GetIntervalFn _getInterval;
            readonly SetIntervalFn _setInterval;

            public HostUpdateEvent(Events events)
            {
                _context = events.Context;
                _updateNotify = Marshal.GetDelegateForFunctionPointer<EventFn>(events.UpdateNotify);
                _disconnect = Marshal.GetDelegateForFunctionPointer<EventFn>(events.Disconnect);
                _getInterval = Marshal.GetDelegateForFunctionPointer<GetIntervalFn>(events.HeartbeatInterval);
                _setInterval = Marshal.GetDelegateForFunctionPointer<SetIntervalFn>(events.SetHeartbeatInterval);
            }

            public void UpdateNotify() { _updateNotify(_context); }

            public int HeartbeatInterval
            {
                get { return _getInterval(_context); }
                set
                {
                    int hr = _setInterval(_context, value);
                    if (hr < 0) Marshal.ThrowExceptionForHR(hr);
                }
            }

            public void Disconnect() { _disconnect(_context); }
        }
    }
}
