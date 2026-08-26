using Microsoft.Office.Interop.OneNote;
using System;
using System.Runtime.InteropServices;

namespace alxnbl.OneNoteMdExporter.Models
{
    public static class OneNoteApp
    {
        public static Application Instance { get; private set; }

        public static void RenewInstance()
        {
            CleanUp();
            Instance = new();
        }

        // Releasing COM object to avoid ghost OneNote.exe
        public static void CleanUp()
        {
            var instance = Instance;
            Instance = null;

            if (instance != null)
            {
                // Release pending RCWs before creating another automation connection.
                try
                {
                    Marshal.FinalReleaseComObject(instance);
                }
                finally
                {
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
            }
        }
    }
}
