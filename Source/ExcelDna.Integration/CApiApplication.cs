//  Copyright (c) Govert van Drimmelen. All rights reserved.
//  Excel-DNA is licensed under the zlib license. See LICENSE.txt for details.

#if !NETFRAMEWORK
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;

namespace ExcelDna.Integration
{
    // Linux (DNA Calc dc-vl3jc): a host without COM has no Excel object model to give ExcelDnaUtil.Application. An add-in
    // that reaches the Application late-bound (`dynamic Application = ExcelDnaUtil.Application`) gets this object instead:
    // the members below, each served through the C API the host does have. Range["A1"].Value reads with xlCoerce and writes
    // with xlSet, so a write needs a macro context (a command, or a QueueAsMacro callback), as xlSet does in Excel.
    // Members not listed here are not available: the runtime binder reports the missing member by name.
    public sealed class CApiApplication
    {
        internal static readonly CApiApplication Instance = new CApiApplication();

        /// <summary>The Application of the host's own object model library, when the add-in refers to one: the same classes
        /// and names as Microsoft.Office.Interop.Excel, so that a macro's source stays as it is.</summary>
        internal static object Library => _library.Value;

        static readonly Lazy<object> _library = new Lazy<object>(() =>
        {
            const string name = "DnaCalc.Excel";
            // It is loaded already when the add-in has used one of its types.
            Assembly library = Array.Find(AppDomain.CurrentDomain.GetAssemblies(), one => one.GetName().Name == name);
            if (library == null)
            {
                try { library = Assembly.Load(new AssemblyName(name)); }
                catch (IOException) { return null; }
            }
            Func<int, object[], object> excel = XlCall.Excel;
            return library.GetType("Microsoft.Office.Interop.Excel.Application", true).GetMethod("Connect").Invoke(null, new object[] { excel });
        });

        /// <summary>The library's events (Application.SheetChange and others) come in a command, which the host runs after they
        /// have happened. Its name begins with an underscore, so that the host doesn't offer it to a person.</summary>
        internal static void RegisterEvents()
        {
            if (OperatingSystem.IsWindows() || Library == null) return;
            Type application = Library.GetType();
            MethodInfo raise = application.GetMethod("RaiseEvents");
            // A library from before it had events.
            if (raise == null) return;
            string name = "_" + ExcelDnaUtil.XllGuid.ToString("N") + "_Events";
            application.GetProperty("EventCommand").SetValue(null, name);
            ExcelIntegration.RegisterMethods(new List<MethodInfo> { raise }, new List<object> { new ExcelCommandAttribute { Name = name } }, new List<List<object>> { new List<object>() });
        }

        CApiApplication() { }

        /// <summary>Application.Range[address]: a range on the active sheet, or on the sheet the address names.</summary>
        public CApiRanges Range { get; } = new CApiRanges();

        /// <summary>Application.Calculate: recalculates as Calculate Now (xlcCalculateNow).</summary>
        public void Calculate() => XlCall.Excel(XlCall.xlcCalculateNow);

        /// <summary>Application.Run(macro, arguments...): runs a registered command or function by name (xlUDF).</summary>
        public object Run(string macro, params object[] arguments)
        {
            object[] call = new object[(arguments?.Length ?? 0) + 1];
            call[0] = macro;
            arguments?.CopyTo(call, 1);
            return XlCall.Excel(XlCall.xlUDF, call);
        }
    }

    /// <summary>The indexer behind Application.Range["A1"] and Application.Range["A1", "B2"].</summary>
    public sealed class CApiRanges
    {
        public CApiRange this[string address] => CApiRange.Parse(address);

        public CApiRange this[string first, string last]
        {
            get
            {
                CApiRange a = CApiRange.Parse(first), b = CApiRange.Parse(last);
                ExcelReference x = a.Reference, y = b.Reference;
                return new CApiRange(new ExcelReference(
                    Math.Min(x.RowFirst, y.RowFirst), Math.Max(x.RowLast, y.RowLast),
                    Math.Min(x.ColumnFirst, y.ColumnFirst), Math.Max(x.ColumnLast, y.ColumnLast), x.SheetId));
            }
        }
    }

    /// <summary>A range of cells, read and written through the C API.</summary>
    public sealed class CApiRange
    {
        internal CApiRange(ExcelReference reference) { Reference = reference; }

        /// <summary>The C API reference this range stands for.</summary>
        public ExcelReference Reference { get; }

        /// <summary>The cell's value, or the values of a larger range as object[,] (xlCoerce); set with xlSet.</summary>
        public object Value
        {
            get => Reference.GetValue();
            set => Reference.SetValue(value);
        }

        /// <summary>As Value (the C API has no currency or date distinction to drop).</summary>
        public object Value2
        {
            get => Reference.GetValue();
            set => Reference.SetValue(value);
        }

        public int Row => Reference.RowFirst + 1;
        public int Column => Reference.ColumnFirst + 1;

        /// <summary>Parses A1, $A$1, A1:B2, Sheet1!A1 or 'My sheet'!A1:B2. Without a sheet, the active sheet.</summary>
        internal static CApiRange Parse(string address)
        {
            if (string.IsNullOrWhiteSpace(address)) throw new ArgumentException("A range address is required", nameof(address));
            string sheet = null, cells = address.Trim();
            int bang = cells.LastIndexOf('!');
            if (bang >= 0)
            {
                sheet = cells.Substring(0, bang);
                if (sheet.Length >= 2 && sheet[0] == '\'' && sheet[sheet.Length - 1] == '\'')
                    sheet = sheet.Substring(1, sheet.Length - 2).Replace("''", "'");
                cells = cells.Substring(bang + 1);
            }
            string[] corners = cells.Split(':');
            if (corners.Length > 2) throw new ArgumentException("Not a range address: " + address, nameof(address));
            (int row, int column) first = Cell(corners[0], address);
            (int row, int column) last = corners.Length == 2 ? Cell(corners[1], address) : first;
            int rowFirst = Math.Min(first.row, last.row), rowLast = Math.Max(first.row, last.row);
            int columnFirst = Math.Min(first.column, last.column), columnLast = Math.Max(first.column, last.column);
            ExcelReference reference = sheet == null
                ? new ExcelReference(rowFirst, rowLast, columnFirst, columnLast)
                : new ExcelReference(rowFirst, rowLast, columnFirst, columnLast, sheet);
            return new CApiRange(reference);
        }

        // A1 -> (0, 0); the '$' marks are ignored.
        static (int row, int column) Cell(string text, string address)
        {
            string s = text.Replace("$", "").Trim().ToUpperInvariant();
            int i = 0, column = 0;
            while (i < s.Length && s[i] >= 'A' && s[i] <= 'Z') column = column * 26 + (s[i++] - 'A' + 1);
            if (i == 0 || i == s.Length || column > 16384
                || !int.TryParse(s.Substring(i), NumberStyles.None, CultureInfo.InvariantCulture, out int row)
                || row < 1 || row > 1048576)
                throw new ArgumentException("Not a range address: " + address, nameof(address));
            return (row - 1, column - 1);
        }
    }
}
#endif
