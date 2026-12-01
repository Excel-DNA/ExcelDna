//  Copyright (c) Govert van Drimmelen. All rights reserved.
//  Excel-DNA is licensed under the zlib license. See LICENSE.txt for details.

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Text;

#if !USE_WINDOWS_FORMS
using ExcelDna.Integration.Win32;
#endif

namespace ExcelDna.Logging
{
    // CONSIDER: This TraceListener might co-operate with a more structured LogDisplay in future. 
    //           This might allow the source and EventType (and maybe a sequence) to be separate columns.
    public class LogDisplayTraceListener : TraceListener
    {
        public LogDisplayTraceListener()
        {
        }

        public LogDisplayTraceListener(string name, TraceEventType? filterLevel)
            : base(name)
        {
            if (filterLevel.HasValue)
                Filter = new DiagnosticsFilter(filterLevel.Value);
        }

        public override void TraceEvent(TraceEventCache eventCache, string source, TraceEventType eventType, int id, string message)
        {
            TraceEvent(eventCache, source, eventType, id, message, null);
        }

        public override void TraceEvent(TraceEventCache eventCache, string source, TraceEventType eventType, int id, string format, params object[] args)
        {
            if (Filter != null && !Filter.ShouldTrace(eventCache, source, eventType, id, format, args, null, null))
                return;

            string idDescription;
            if (source == "ExcelDna.Integration")
            {
                // For this source, we interpret the event id as a grouping
                IntegrationTraceEventId traceEventId = (IntegrationTraceEventId)id;
                idDescription = traceEventId.ToString();
            }
            else
            {
                // TODO: Add an extension point so that trace providers can register event ids for the display.
                idDescription = id.ToString(CultureInfo.InvariantCulture);
            }
            string header = string.Format(CultureInfo.InvariantCulture, "{0} [{1}] ", idDescription, eventType.ToString());
            base.TraceEvent(eventCache, source, eventType, id, header + format, args);

            // Linux (dc-viod1): the log window is WinForms (reported through stderr instead, see WriteLine).
            if ((eventType == TraceEventType.Error || eventType == TraceEventType.Critical) && OperatingSystem.IsWindows())
                LogDisplay.Show();
        }

        // Normally receives the header information
        // We just suppress for now.
        public override void Write(string message)
        {
            // CONSIDER: We might write to a buffer or special structure before displaying.
            //WriteLine(message);
        }

        public override void WriteLine(string message)
        {
            try
            {
                if (!OperatingSystem.IsWindows())
                {
                    Console.Error.WriteLine(message);
                    return;
                }
                LogDisplay.RecordLine(message);
            }
            catch (Exception e)
            {
                Debug.Print("LogDisplayTraceListener error: " + e.Message);
            }
        }
    }
}
