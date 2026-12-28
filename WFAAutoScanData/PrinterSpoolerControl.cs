using System;
using System.Runtime.InteropServices;

namespace WFAAutoScanData
{
    public static class PrinterSpoolerControl
    {
        private const int PRINTER_CONTROL_PAUSE = 1;
        private const int PRINTER_CONTROL_RESUME = 2;

        [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Auto)]
        private static extern bool OpenPrinter(string pPrinterName, out IntPtr phPrinter, IntPtr pDefault);

        [DllImport("winspool.drv", SetLastError = true)]
        private static extern bool SetPrinter(IntPtr hPrinter, int Level, IntPtr pPrinter, int Command);

        [DllImport("winspool.drv", SetLastError = true)]
        private static extern bool ClosePrinter(IntPtr hPrinter);

        private static bool ChangePrinterState(string printerName, int command)
        {
            if (string.IsNullOrWhiteSpace(printerName) || !OpenPrinter(printerName, out IntPtr hPrinter, IntPtr.Zero))
                return false;

            try { return SetPrinter(hPrinter, 0, IntPtr.Zero, command); }
            finally { ClosePrinter(hPrinter); }
        }

        public static bool PausePrinter(string printerName) => ChangePrinterState(printerName, PRINTER_CONTROL_PAUSE);
        public static bool ResumePrinter(string printerName) => ChangePrinterState(printerName, PRINTER_CONTROL_RESUME);
    }
}
