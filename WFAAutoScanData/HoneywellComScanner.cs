using System;
using System.IO.Ports;
using System.Text;

namespace WFAAutoScanData
{
    public sealed class HoneywellComScanner : IDisposable
    {
        private readonly object _lock = new object();
        private readonly StringBuilder _scannerBuffer = new StringBuilder();
        private SerialPort _port;
        private string _lastBarcode = string.Empty;
        private DateTime _lastScanTime = DateTime.MinValue;

        public event Action<string> BarcodeReceived;
        public event Action<string> ScannerError;

        public void Start(string portName, int baudRate)
        {
            Stop();
            _port = new SerialPort(portName, baudRate, Parity.None, 8, StopBits.One)
            {
                Encoding = Encoding.ASCII,
                ReadTimeout = 500,
                WriteTimeout = 500,
                DtrEnable = true,
                RtsEnable = true
            };
            _port.DataReceived += OnDataReceived;
            _port.Open();
        }

        private void OnDataReceived(object sender, SerialDataReceivedEventArgs e)
        {
            try
            {
                if (_port == null || !_port.IsOpen) return;
                string chunk = _port.ReadExisting();
                if (string.IsNullOrEmpty(chunk)) return;

                lock (_lock)
                {
                    _scannerBuffer.Append(chunk);
                    while (true)
                    {
                        string cur = _scannerBuffer.ToString();
                        int idx = cur.IndexOfAny(new[] { '\r', '\n' });
                        if (idx < 0) break;

                        string line = cur.Substring(0, idx).Trim();
                        int next = idx;
                        while (next < cur.Length && (cur[next] == '\r' || cur[next] == '\n')) next++;
                        _scannerBuffer.Remove(0, next);

                        if (!string.IsNullOrWhiteSpace(line) && !IsDuplicateBounce(line))
                            BarcodeReceived?.Invoke(line);
                    }
                }
            }
            catch (Exception ex)
            {
                ScannerError?.Invoke(ex.Message);
            }
        }

        private bool IsDuplicateBounce(string code)
        {
            DateTime now = DateTime.UtcNow;
            bool isBounce = string.Equals(code, _lastBarcode, StringComparison.Ordinal)
                            && (now - _lastScanTime).TotalMilliseconds < 300;
            _lastBarcode = code;
            _lastScanTime = now;
            return isBounce;
        }

        public void Stop()
        {
            if (_port != null)
            {
                _port.DataReceived -= OnDataReceived;
                try { if (_port.IsOpen) _port.Close(); } catch { }
                _port.Dispose();
                _port = null;
            }

            lock (_lock)
            {
                _scannerBuffer.Clear();
                _lastBarcode = string.Empty;
            }
        }

        public void Dispose() => Stop();
    }
}
