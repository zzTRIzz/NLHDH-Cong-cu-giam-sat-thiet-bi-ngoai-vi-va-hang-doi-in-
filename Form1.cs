using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Linq;
using System.Management;
using System.Runtime.InteropServices;
using System.ServiceProcess;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace WindowsFormsApp2
{
    public partial class Form1 : Form
    {
        // =====================================================================
        // KHAI BÁO WINDOWS PRINT SPOOLER API (WINSPOOL.DRV - CHUẨN UNICODE)
        // =====================================================================
        [StructLayout(LayoutKind.Sequential)]
        private struct SYSTEMTIME
        {
            public ushort wYear;
            public ushort wMonth;
            public ushort wDayOfWeek;
            public ushort wDay;
            public ushort wHour;
            public ushort wMinute;
            public ushort wSecond;
            public ushort wMilliseconds;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct JOB_INFO_1
        {
            public uint JobId;
            [MarshalAs(UnmanagedType.LPWStr)]
            public string pPrinterName;
            [MarshalAs(UnmanagedType.LPWStr)]
            public string pMachineName;
            [MarshalAs(UnmanagedType.LPWStr)]
            public string pUserName;
            [MarshalAs(UnmanagedType.LPWStr)]
            public string pDocument;
            [MarshalAs(UnmanagedType.LPWStr)]
            public string pDatatype;
            [MarshalAs(UnmanagedType.LPWStr)]
            public string pStatus;
            public uint Status;
            public uint Priority;
            public uint Position;
            public uint TotalPages;
            public uint PagesPrinted;
            public SYSTEMTIME Submitted;
        }

        [DllImport("winspool.drv", EntryPoint = "OpenPrinterW", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern bool OpenPrinter(string pPrinterName, out IntPtr phPrinter, IntPtr pDefault);

        [DllImport("winspool.drv", EntryPoint = "EnumJobsW", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern bool EnumJobs(
            IntPtr hPrinter,
            uint FirstJob,
            uint NoJobs,
            uint Level,
            IntPtr pJob,
            uint cbBuf,
            out uint pcbNeeded,
            out uint pcReturned);

        [DllImport("winspool.drv", EntryPoint = "SetJobW", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern bool SetJob(IntPtr hPrinter, uint JobId, uint Level, IntPtr pJob, uint Command);

        [DllImport("winspool.drv", SetLastError = true)]
        private static extern bool ClosePrinter(IntPtr hPrinter);

        private const uint JOB_CONTROL_DELETE = 5;

        // =====================================================================
        // KHAI BÁO BIẾN GIAO DIỆN & DỮ LIỆU CHO 4 TAB
        // =====================================================================
        private TabControl mainTabControl;

        // --- Tab 1: Thiết bị & Driver ---
        private ComboBox cmbPnpClass;
        private TextBox txtSearchDevice;
        private CheckBox chkOnlyError;
        private DataGridView dgvDevices;
        private Label lblDeviceStats;
        private DataTable dtDevicesAll;

        // --- Tab 2: Giám sát Plug & Play (USB) ---
        private Button btnStartWatch;
        private Button btnStopWatch;
        private Button btnMarkBefore;
        private Button btnNextAttempt;
        private Button btnClearUsbLog;
        private Label lblWatchStatus;
        private TextBox txtUsbLog;
        private ManagementEventWatcher usbInsertWatcher;
        private ManagementEventWatcher usbRemoveWatcher;
        private int attemptCount = 1;
        private bool isWatching = false;
        private readonly Dictionary<string, string> usbNameCache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        // --- Tab 3: Hàng đợi In & Print Spooler ---
        private Label lblSpoolerStatus;
        private DataGridView dgvPrinters;
        private DataGridView dgvPrintJobs;
        private TextBox txtPrintLog;
        private readonly Dictionary<uint, JobHistoryRecord> jobHistoryMap = new Dictionary<uint, JobHistoryRecord>();

        private class JobHistoryRecord
        {
            public uint JobId { get; set; }
            public string DocumentName { get; set; }
            public string PrinterName { get; set; }
        }

        // --- Tab 4: Mô phỏng Cơ chế SPOOL ---
        private Label lblQueueCapacity;
        private ProgressBar pbQueueCapacity;
        private Label lblCurrentPrinting;
        private ProgressBar pbPhysicalPrinter;
        private TextBox txtSimLog;
        private readonly BlockingCollection<PrintJobSim> spoolQueue = new BlockingCollection<PrintJobSim>(5);
        private volatile bool isPrinterPaused = false;
        private readonly CancellationTokenSource simCts = new CancellationTokenSource();

        private class PrintJobSim
        {
            public string AppName { get; }
            public int Pages { get; }
            public PrintJobSim(string appName, int pages)
            {
                AppName = appName;
                Pages = pages;
            }
        }

        public Form1()
        {
            InitializeComponent();
            BuildMainInterface();
            LoadDevicesAndDrivers();
            StartPhysicalPrinterConsumer();
        }

        // =====================================================================
        // XÂY DỰNG KHUNG GIAO DIỆN CHÍNH (BANNER + 4 TAB)
        // =====================================================================
        private void BuildMainInterface()
        {
            this.Text = "Windows Peripheral & Print Queue Monitor (C# User-Mode Tool)";
            this.Size = new Size(1260, 740);
            this.MinimumSize = new Size(1060, 620);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Font = new Font("Segoe UI", 9F);

            Panel pnlHeader = new Panel
            {
                Dock = DockStyle.Top,
                Height = 68,
                BackColor = Color.FromArgb(24, 58, 109),
                Padding = new Padding(14, 10, 14, 8)
            };

            Label lblMainTitle = new Label
            {
                Text = "CÔNG CỤ GIÁM SÁT THIẾT BỊ NGOẠI VI && HÀNG ĐỢI IN TRÊN WINDOWS",
                Dock = DockStyle.Top,
                Height = 28,
                Font = new Font("Segoe UI", 13F, FontStyle.Bold),
                ForeColor = Color.White
            };

            Label lblSubTitle = new Label
            {
                Text = "Phạm vi: Ứng dụng C# Windows Forms (User Mode) — Truy vấn dữ liệu từ WMI Provider && Windows Print Spooler API",
                Dock = DockStyle.Top,
                Height = 20,
                Font = new Font("Segoe UI", 9F, FontStyle.Italic),
                ForeColor = Color.FromArgb(215, 228, 245)
            };

            pnlHeader.Controls.Add(lblSubTitle);
            pnlHeader.Controls.Add(lblMainTitle);

            mainTabControl = new TabControl
            {
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold)
            };

            mainTabControl.TabPages.Add(CreateTab1Devices());
            mainTabControl.TabPages.Add(CreateTab2UsbMonitor());
            mainTabControl.TabPages.Add(CreateTab3PrintQueue());
            mainTabControl.TabPages.Add(CreateTab4SpoolSimulation());

            this.Controls.Clear();
            this.Controls.Add(mainTabControl);
            this.Controls.Add(pnlHeader);
        }

        // =====================================================================
        // TAB 1: TRA CỨU THIẾT BỊ PLUG & PLAY VÀ THÔNG TIN DRIVER
        // =====================================================================
        private TabPage CreateTab1Devices()
        {
            TabPage page = new TabPage("1. Thiết bị & Driver (DeviceID / HardwareID)") { Padding = new Padding(8) };

            FlowLayoutPanel filterBar = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 42,
                FlowDirection = FlowDirection.LeftToRight
            };

            Label lblClass = new Label { Text = "Lớp (PNPClass):", AutoSize = false, Width = 105, Height = 28, TextAlign = ContentAlignment.MiddleLeft };
            cmbPnpClass = new ComboBox
            {
                Width = 145,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 9F)
            };
            cmbPnpClass.Items.AddRange(new object[]
            {
                "Tất cả", "USB", "HIDClass", "DiskDrive", "Net", "Bluetooth", "Display", "Printer", "MEDIA"
            });
            cmbPnpClass.SelectedIndex = 0;
            cmbPnpClass.SelectedIndexChanged += (s, e) => ApplyDeviceFilter();

            Label lblSearch = new Label { Text = "Tìm từ khóa / VID / PID:", AutoSize = false, Width = 155, Height = 28, TextAlign = ContentAlignment.MiddleRight, Padding = new Padding(0, 0, 6, 0) };
            txtSearchDevice = new TextBox { Width = 190, Font = new Font("Segoe UI", 9F) };
            txtSearchDevice.TextChanged += (s, e) => ApplyDeviceFilter();

            chkOnlyError = new CheckBox
            {
                Text = "Chỉ hiện thiết bị lỗi (Code != 0)",
                AutoSize = true,
                Padding = new Padding(10, 4, 10, 0),
                Font = new Font("Segoe UI", 9F)
            };
            chkOnlyError.CheckedChanged += (s, e) => ApplyDeviceFilter();

            Button btnRefreshDevices = new Button
            {
                Text = "Quét lại thiết bị (Refresh)",
                Width = 175,
                Height = 28,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold)
            };
            btnRefreshDevices.Click += (s, e) => LoadDevicesAndDrivers();

            filterBar.Controls.Add(lblClass);
            filterBar.Controls.Add(cmbPnpClass);
            filterBar.Controls.Add(lblSearch);
            filterBar.Controls.Add(txtSearchDevice);
            filterBar.Controls.Add(chkOnlyError);
            filterBar.Controls.Add(btnRefreshDevices);

            dgvDevices = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White,
                Font = new Font("Segoe UI", 9F)
            };
            dgvDevices.CellFormatting += DgvDevices_CellFormatting;

            lblDeviceStats = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 26,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9F, FontStyle.Italic),
                Text = "Đang tải danh sách thiết bị..."
            };

            page.Controls.Add(dgvDevices);
            page.Controls.Add(lblDeviceStats);
            page.Controls.Add(filterBar);
            return page;
        }

        private void LoadDevicesAndDrivers()
        {
            var driverMap = new Dictionary<string, Tuple<string, string>>(StringComparer.OrdinalIgnoreCase);
            try
            {
                using (var drvSearcher = new ManagementObjectSearcher("SELECT DeviceID, DriverProviderName, DriverVersion FROM Win32_PnPSignedDriver"))
                {
                    foreach (ManagementObject drv in drvSearcher.Get())
                    {
                        string id = drv["DeviceID"]?.ToString();
                        if (!string.IsNullOrWhiteSpace(id) && !driverMap.ContainsKey(id))
                        {
                            string provider = drv["DriverProviderName"]?.ToString() ?? "";
                            string version = drv["DriverVersion"]?.ToString() ?? "";
                            driverMap[id] = Tuple.Create(provider, version);
                        }
                    }
                }
            }
            catch { }

            dtDevicesAll = new DataTable();
            dtDevicesAll.Columns.Add("Tên thiết bị");
            dtDevicesAll.Columns.Add("PNPClass");
            dtDevicesAll.Columns.Add("VID / PID");
            dtDevicesAll.Columns.Add("DeviceID (Instance Path)");
            dtDevicesAll.Columns.Add("HardwareID");
            dtDevicesAll.Columns.Add("Nhà cung cấp Driver");
            dtDevicesAll.Columns.Add("Phiên bản Driver");
            dtDevicesAll.Columns.Add("Trạng thái");
            dtDevicesAll.Columns.Add("ErrorCode", typeof(int));

            int total = 0, okCount = 0, errCount = 0;

            try
            {
                using (var pnpSearcher = new ManagementObjectSearcher("SELECT Name, PNPClass, DeviceID, HardwareID, ConfigManagerErrorCode FROM Win32_PnPEntity"))
                {
                    foreach (ManagementObject dev in pnpSearcher.Get())
                    {
                        string name = dev["Name"]?.ToString() ?? "(Thiết bị không tên)";
                        string pnpClass = dev["PNPClass"]?.ToString() ?? "Unknown";
                        string deviceId = dev["DeviceID"]?.ToString() ?? "";
                        string[] hwIds = dev["HardwareID"] as string[];
                        string hardwareId = (hwIds != null && hwIds.Length > 0) ? hwIds[0] : "(Chưa có dữ liệu)";

                        string vidPid = ExtractVidPid(deviceId + " " + hardwareId);

                        string provider = "(Chưa có dữ liệu)";
                        string version = "(Chưa có dữ liệu)";
                        if (!string.IsNullOrEmpty(deviceId) && driverMap.TryGetValue(deviceId, out var drvInfo))
                        {
                            if (!string.IsNullOrWhiteSpace(drvInfo.Item1)) provider = drvInfo.Item1;
                            if (!string.IsNullOrWhiteSpace(drvInfo.Item2)) version = drvInfo.Item2;
                        }

                        int errCode = Convert.ToInt32(dev["ConfigManagerErrorCode"] ?? 0);
                        string statusText = (errCode == 0)
                            ? "Code 0: Hoạt động bình thường"
                            : $"Code {errCode}: Thiết bị gặp lỗi / bị vô hiệu hóa";

                        dtDevicesAll.Rows.Add(name, pnpClass, vidPid, deviceId, hardwareId, provider, version, statusText, errCode);

                        total++;
                        if (errCode == 0) okCount++; else errCount++;

                        if (!string.IsNullOrEmpty(deviceId))
                            usbNameCache[deviceId] = name;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi truy vấn Win32_PnPEntity: " + ex.Message, "Lỗi WMI", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            dgvDevices.DataSource = dtDevicesAll;
            if (dgvDevices.Columns["ErrorCode"] != null)
                dgvDevices.Columns["ErrorCode"].Visible = false;

            lblDeviceStats.Text = $"Tổng số thực thể PnP: {total} | Bình thường (Code 0): {okCount} | Cảnh báo/Lỗi: {errCount}";
            ApplyDeviceFilter();
        }

        private string ExtractVidPid(string source)
        {
            if (string.IsNullOrWhiteSpace(source)) return "Không áp dụng";
            var mVid = Regex.Match(source, @"VID_([0-9A-Fa-f]{4})", RegexOptions.IgnoreCase);
            var mPid = Regex.Match(source, @"PID_([0-9A-Fa-f]{4})", RegexOptions.IgnoreCase);
            if (!mVid.Success && !mPid.Success) return "Không áp dụng";

            string vid = mVid.Success ? "VID_" + mVid.Groups[1].Value.ToUpper() : "VID_-";
            string pid = mPid.Success ? "PID_" + mPid.Groups[1].Value.ToUpper() : "PID_-";
            return $"{vid} / {pid}";
        }

        private void ApplyDeviceFilter()
        {
            if (dtDevicesAll == null) return;

            var conditions = new List<string>();
            string selectedClass = cmbPnpClass.SelectedItem?.ToString() ?? "Tất cả";
            if (selectedClass != "Tất cả")
            {
                conditions.Add($"[PNPClass] = '{selectedClass.Replace("'", "''")}'");
            }

            string kw = txtSearchDevice.Text.Trim().Replace("'", "''");
            if (!string.IsNullOrEmpty(kw))
            {
                conditions.Add($"([Tên thiết bị] LIKE '%{kw}%' OR [VID / PID] LIKE '%{kw}%' OR [DeviceID (Instance Path)] LIKE '%{kw}%' OR [HardwareID] LIKE '%{kw}%')");
            }

            if (chkOnlyError.Checked)
            {
                conditions.Add("[ErrorCode] <> 0");
            }

            dtDevicesAll.DefaultView.RowFilter = string.Join(" AND ", conditions);
        }

        private void DgvDevices_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (dgvDevices.Rows[e.RowIndex].DataBoundItem is DataRowView drv)
            {
                int errCode = Convert.ToInt32(drv["ErrorCode"]);
                if (errCode != 0)
                {
                    e.CellStyle.BackColor = Color.FromArgb(255, 226, 226);
                    e.CellStyle.ForeColor = Color.DarkRed;
                }
            }
        }

        // =====================================================================
        // TAB 2: GIÁM SÁT THAY ĐỔI KẾT NỐI USB (PLUG & PLAY)
        // =====================================================================
        private TabPage CreateTab2UsbMonitor()
        {
            TabPage page = new TabPage("2. Giám sát Plug & Play (USB)") { Padding = new Padding(8) };

            FlowLayoutPanel topBar = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 42,
                FlowDirection = FlowDirection.LeftToRight
            };

            btnStartWatch = new Button { Text = "Bắt đầu theo dõi", Width = 140, Height = 28, Font = new Font("Segoe UI", 9F, FontStyle.Bold) };
            btnStartWatch.Click += (s, e) => StartUsbWatcher();

            btnStopWatch = new Button { Text = "Dừng theo dõi", Width = 130, Height = 28, Enabled = false, Font = new Font("Segoe UI", 9F) };
            btnStopWatch.Click += (s, e) => StopUsbWatcher();

            btnMarkBefore = new Button { Text = "Ghi mốc TRƯỚC thao tác", Width = 175, Height = 28, Font = new Font("Segoe UI", 9F) };
            btnMarkBefore.Click += (s, e) =>
            {
                AppendUsbLog($"--- [LƯỢT #{attemptCount} - MỐC TRƯỚC CẮM/RÚT] Sẵn sàng ghi nhận sự kiện ---");
            };

            btnNextAttempt = new Button { Text = "Sang lượt thử (+1)", Width = 145, Height = 28, Font = new Font("Segoe UI", 9F) };
            btnNextAttempt.Click += (s, e) =>
            {
                AppendUsbLog($"--- [KẾT THÚC LƯỢT #{attemptCount}] ---");
                attemptCount++;
                UpdateWatchStatusLabel();
            };

            btnClearUsbLog = new Button { Text = "Xóa nhật ký", Width = 110, Height = 28, Font = new Font("Segoe UI", 9F) };
            btnClearUsbLog.Click += (s, e) => txtUsbLog.Clear();

            topBar.Controls.AddRange(new Control[] { btnStartWatch, btnStopWatch, btnMarkBefore, btnNextAttempt, btnClearUsbLog });

            lblWatchStatus = new Label
            {
                Dock = DockStyle.Top,
                Height = 28,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                ForeColor = Color.DarkSlateBlue,
                Text = "Trạng thái: CHƯA BẬT THEO DÕI | Lượt thử hiện tại: #1"
            };

            txtUsbLog = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.White,
                Font = new Font("Consolas", 9.5F)
            };

            page.Controls.Add(txtUsbLog);
            page.Controls.Add(lblWatchStatus);
            page.Controls.Add(topBar);
            return page;
        }

        private void StartUsbWatcher()
        {
            if (isWatching) return;
            try
            {
                RefreshUsbNameCache();

                WqlEventQuery qInsert = new WqlEventQuery("__InstanceCreationEvent", TimeSpan.FromSeconds(1), "TargetInstance ISA 'Win32_USBControllerDevice'");
                usbInsertWatcher = new ManagementEventWatcher(qInsert);
                usbInsertWatcher.EventArrived += (s, e) => HandleUsbEvent(e.NewEvent, true);
                usbInsertWatcher.Start();

                WqlEventQuery qRemove = new WqlEventQuery("__InstanceDeletionEvent", TimeSpan.FromSeconds(1), "TargetInstance ISA 'Win32_USBControllerDevice'");
                usbRemoveWatcher = new ManagementEventWatcher(qRemove);
                usbRemoveWatcher.EventArrived += (s, e) => HandleUsbEvent(e.NewEvent, false);
                usbRemoveWatcher.Start();

                isWatching = true;
                btnStartWatch.Enabled = false;
                btnStopWatch.Enabled = true;
                UpdateWatchStatusLabel();
                AppendUsbLog($"[HỆ THỐNG] Bắt đầu lắng nghe sự kiện Win32_USBControllerDevice (Lượt #{attemptCount}).");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Không thể khởi tạo WMI Event Watcher: " + ex.Message, "Lỗi WMI", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void StopUsbWatcher()
        {
            try
            {
                if (usbInsertWatcher != null)
                {
                    usbInsertWatcher.Stop();
                    usbInsertWatcher.Dispose();
                    usbInsertWatcher = null;
                }
                if (usbRemoveWatcher != null)
                {
                    usbRemoveWatcher.Stop();
                    usbRemoveWatcher.Dispose();
                    usbRemoveWatcher = null;
                }
            }
            catch { }

            isWatching = false;
            btnStartWatch.Enabled = true;
            btnStopWatch.Enabled = false;
            UpdateWatchStatusLabel();
            AppendUsbLog("[HỆ THỐNG] Đã dừng lắng nghe sự kiện USB.");
        }

        private void HandleUsbEvent(ManagementBaseObject eventObj, bool isInserted)
        {
            try
            {
                var target = eventObj["TargetInstance"] as ManagementBaseObject;
                string dependent = target?["Dependent"]?.ToString() ?? "";
                string deviceId = ParseDeviceIdFromDependent(dependent);

                string friendlyName = "";
                if (isInserted)
                {
                    friendlyName = QuerySingleDeviceName(deviceId);
                    if (!string.IsNullOrWhiteSpace(friendlyName))
                        usbNameCache[deviceId] = friendlyName;
                }
                else
                {
                    usbNameCache.TryGetValue(deviceId, out friendlyName);
                }

                string actionTag = isInserted ? "TẠO LIÊN KẾT (CẮM USB)" : "XÓA LIÊN KẾT (RÚT USB)";
                string displayInfo = string.IsNullOrWhiteSpace(friendlyName)
                    ? deviceId
                    : $"{friendlyName} | DeviceID: {deviceId}";

                if (!IsDisposed)
                {
                    BeginInvoke(new Action(() =>
                    {
                        AppendUsbLog($"[LƯỢT #{attemptCount} | {actionTag}] {displayInfo}");
                    }));
                }
            }
            catch { }
        }

        private string ParseDeviceIdFromDependent(string dependent)
        {
            int idx = dependent.IndexOf("DeviceID=", StringComparison.OrdinalIgnoreCase);
            if (idx < 0) return dependent;
            string raw = dependent.Substring(idx + 9).Trim('"');
            return raw.Replace(@"\\", @"\");
        }

        private string QuerySingleDeviceName(string deviceId)
        {
            try
            {
                string escaped = deviceId.Replace(@"\", @"\\").Replace("'", "''");
                using (var searcher = new ManagementObjectSearcher($"SELECT Name FROM Win32_PnPEntity WHERE DeviceID = '{escaped}'"))
                {
                    foreach (ManagementObject obj in searcher.Get())
                        return obj["Name"]?.ToString() ?? "";
                }
            }
            catch { }
            return "";
        }

        private void RefreshUsbNameCache()
        {
            try
            {
                using (var searcher = new ManagementObjectSearcher("SELECT DeviceID, Name FROM Win32_PnPEntity"))
                {
                    foreach (ManagementObject obj in searcher.Get())
                    {
                        string id = obj["DeviceID"]?.ToString();
                        string name = obj["Name"]?.ToString();
                        if (!string.IsNullOrWhiteSpace(id) && !string.IsNullOrWhiteSpace(name))
                            usbNameCache[id] = name;
                    }
                }
            }
            catch { }
        }

        private void UpdateWatchStatusLabel()
        {
            string stateText = isWatching ? "ĐANG THEO DÕI (Chu kỳ WMI WITHIN 1s)" : "ĐÃ DỪNG THEO DÕI";
            lblWatchStatus.Text = $"Trạng thái: {stateText} | Lượt thử hiện tại: #{attemptCount}";
            lblWatchStatus.ForeColor = isWatching ? Color.DarkGreen : Color.DarkSlateBlue;
        }

        private void AppendUsbLog(string message)
        {
            if (txtUsbLog == null) return;
            txtUsbLog.AppendText($"[{DateTime.Now:HH:mm:ss.fff}] {message}{Environment.NewLine}");
        }

        // =====================================================================
        // TAB 3: HÀNG ĐỢI IN & PRINT SPOOLER API (CHUẨN UNICODE - 1 CLICK T1/T2/T3)
        // =====================================================================
        private TabPage CreateTab3PrintQueue()
        {
            TabPage page = new TabPage("3. Hàng đợi In (JobId / Position)") { Padding = new Padding(8) };

            FlowLayoutPanel topBar = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 76,
                FlowDirection = FlowDirection.LeftToRight
            };

            lblSpoolerStatus = new Label
            {
                Text = "Dịch vụ Print Spooler: Đang kiểm tra...",
                AutoSize = false,
                Width = 340,
                Height = 28,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                ForeColor = Color.DarkGreen
            };
            topBar.Controls.Add(lblSpoolerStatus);

            Button btnRefreshQueue = new Button { Text = "Làm mới hàng đợi (Refresh)", Width = 185, Height = 28, Font = new Font("Segoe UI", 9F) };
            btnRefreshQueue.Click += (s, e) => RefreshPrintQueue();
            topBar.Controls.Add(btnRefreshQueue);

            Button btnOpenFaxQueue = new Button { Text = "1. Mở hàng đợi Fax (Bật Pause)", Width = 205, Height = 28, Font = new Font("Segoe UI", 9F) };
            btnOpenFaxQueue.Click += (s, e) =>
            {
                try
                {
                    Process.Start("rundll32.exe", "printui.dll,PrintUIEntry /o /n \"Fax\"");
                    AppendPrintLog("Đã mở cửa sổ hàng đợi máy in [Fax]. Hãy vào menu Printer -> tích Pause Printing.");
                }
                catch (Exception ex)
                {
                    AppendPrintLog($"Không mở được hàng đợi Fax: {ex.Message}");
                }
            };
            topBar.Controls.Add(btnOpenFaxQueue);

            Button btnSend3Jobs = new Button { Text = "2. Gửi 3 lệnh in thử (Mốc T1)", Width = 200, Height = 28, Font = new Font("Segoe UI", 9F, FontStyle.Bold) };
            btnSend3Jobs.Click += (s, e) => SendThreeTestPrintJobs();
            topBar.Controls.Add(btnSend3Jobs);

            Button btnServeOneJob = new Button { Text = "3. Phục vụ xong 1 lệnh (Mốc T2)", Width = 205, Height = 28, Font = new Font("Segoe UI", 9F) };
            btnServeOneJob.Click += (s, e) => CompleteFirstJobInQueue();
            topBar.Controls.Add(btnServeOneJob);

            Button btnServeAllJobs = new Button { Text = "4. Hoàn tất hàng đợi (Mốc T3)", Width = 200, Height = 28, Font = new Font("Segoe UI", 9F) };
            btnServeAllJobs.Click += (s, e) => CompleteAllJobsInQueue();
            topBar.Controls.Add(btnServeAllJobs);

            Button btnRestartSpooler = new Button { Text = "Khởi động lại Print Spooler (Admin)", Width = 225, Height = 28, Font = new Font("Segoe UI", 9F) };
            btnRestartSpooler.Click += (s, e) => RestartPrintSpoolerAdmin();
            topBar.Controls.Add(btnRestartSpooler);

            TableLayoutPanel gridLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0)
            };
            gridLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 36F));
            gridLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 64F));
            gridLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            dgvPrinters = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White,
                Font = new Font("Segoe UI", 9F)
            };

            dgvPrintJobs = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White,
                Font = new Font("Segoe UI", 9F)
            };
            dgvPrintJobs.CellFormatting += DgvPrintJobs_CellFormatting;

            gridLayout.Controls.Add(dgvPrinters, 0, 0);
            gridLayout.Controls.Add(dgvPrintJobs, 1, 0);

            txtPrintLog = new TextBox
            {
                Dock = DockStyle.Bottom,
                Height = 115,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.White,
                Font = new Font("Consolas", 9.5F)
            };

            page.Controls.Add(gridLayout);
            page.Controls.Add(txtPrintLog);
            page.Controls.Add(topBar);

            RefreshPrintQueue();
            return page;
        }

        private void DgvPrintJobs_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (dgvPrintJobs.Rows[e.RowIndex].DataBoundItem is DataRowView drv)
            {
                string group = drv["Phân loại"]?.ToString() ?? "";
                if (group == "Hàng đợi hiện tại")
                {
                    e.CellStyle.BackColor = Color.FromArgb(232, 245, 233);
                    e.CellStyle.ForeColor = Color.DarkGreen;
                }
            }
        }

        private List<string> GetAllLocalPrinterNames()
        {
            var names = new List<string>();
            using (var searcher = new ManagementObjectSearcher("SELECT Name FROM Win32_Printer"))
            {
                foreach (ManagementObject printer in searcher.Get())
                {
                    string name = printer["Name"]?.ToString();
                    if (!string.IsNullOrWhiteSpace(name))
                        names.Add(name);
                }
            }
            return names;
        }

        private void RefreshPrintQueue()
        {
            string now = DateTime.Now.ToString("HH:mm:ss.fff");

            // 1. Trạng thái dịch vụ Print Spooler
            try
            {
                using (ServiceController sc = new ServiceController("Spooler"))
                {
                    string status = sc.Status.ToString().ToUpper();
                    lblSpoolerStatus.Text = $"Dịch vụ Print Spooler: {status} (Cập nhật: {now})";
                    lblSpoolerStatus.ForeColor = (sc.Status == ServiceControllerStatus.Running) ? Color.DarkGreen : Color.Firebrick;
                }
            }
            catch (Exception ex)
            {
                lblSpoolerStatus.Text = "Dịch vụ Print Spooler: Không đọc được";
                lblSpoolerStatus.ForeColor = Color.Firebrick;
                AppendPrintLog($"Lỗi đọc ServiceController Spooler: {ex.Message}");
            }

            // 2. Danh sách máy in cục bộ (Win32_Printer)
            var printerNames = new List<string>();
            DataTable dtPrinters = new DataTable();
            dtPrinters.Columns.Add("Tên máy in");
            dtPrinters.Columns.Add("Cổng kết nối");
            dtPrinters.Columns.Add("Trạng thái");

            try
            {
                using (var searcher = new ManagementObjectSearcher("SELECT * FROM Win32_Printer"))
                {
                    foreach (ManagementObject printer in searcher.Get())
                    {
                        string name = printer["Name"]?.ToString() ?? "";
                        string port = printer["PortName"]?.ToString() ?? "";
                        uint state = Convert.ToUInt32(printer["PrinterState"] ?? 0);
                        uint extStatus = Convert.ToUInt32(printer["ExtendedPrinterStatus"] ?? 0);
                        bool isPaused = ((state & 1) == 1) || (extStatus == 8);

                        string stText = isPaused ? "Paused / Tạm dừng" : "Online / Sẵn sàng";
                        dtPrinters.Rows.Add(name, port, stText);

                        if (!string.IsNullOrWhiteSpace(name))
                            printerNames.Add(name);
                    }
                }
                dgvPrinters.DataSource = dtPrinters;
            }
            catch (Exception ex)
            {
                AppendPrintLog($"Lỗi đọc Win32_Printer: {ex.Message}");
            }

            // 3. Truy vấn hàng đợi tác vụ trực tiếp từ Windows Print Spooler API (EnumJobsW - Unicode)
            var activeJobs = new List<JOB_INFO_1>();
            foreach (string printerName in printerNames)
            {
                activeJobs.AddRange(QuerySpoolerJobsUnicode(printerName));
            }

            activeJobs = activeJobs
                .OrderBy(j => j.Position == 0 ? j.JobId : j.Position)
                .ThenBy(j => j.JobId)
                .ToList();

            DataTable dtJobs = new DataTable();
            dtJobs.Columns.Add("Phân loại");
            dtJobs.Columns.Add("JobId");
            dtJobs.Columns.Add("Vị trí");
            dtJobs.Columns.Add("Tên tài liệu");
            dtJobs.Columns.Add("Trạng thái");

            var activeIds = new HashSet<uint>();
            int posCounter = 1;

            foreach (var job in activeJobs)
            {
                activeIds.Add(job.JobId);
                string docTitle = string.IsNullOrWhiteSpace(job.pDocument) ? "(Không tên)" : job.pDocument;
                string fullDocLabel = $"{docTitle} [{job.pPrinterName}]";
                string statusLabel = FormatSpoolJobStatus(job);

                dtJobs.Rows.Add("Hàng đợi hiện tại", job.JobId.ToString(), posCounter.ToString(), fullDocLabel, statusLabel);

                jobHistoryMap[job.JobId] = new JobHistoryRecord
                {
                    JobId = job.JobId,
                    DocumentName = fullDocLabel,
                    PrinterName = job.pPrinterName
                };
                posCounter++;
            }

            if (activeJobs.Count == 0)
            {
                dtJobs.Rows.Add("Hàng đợi hiện tại", "—", "—", "Không có tác vụ in trong hàng đợi", "Sẵn sàng nhận lệnh in mới");
            }

            foreach (var hist in jobHistoryMap.Values.OrderByDescending(h => h.JobId))
            {
                if (!activeIds.Contains(hist.JobId))
                {
                    dtJobs.Rows.Add("Lịch sử", hist.JobId.ToString(), "—", hist.DocumentName, "Đã rời hàng đợi (Hoàn tất phục vụ)");
                }
            }

            dgvPrintJobs.DataSource = dtJobs;
            if (dgvPrintJobs.Columns["Phân loại"] != null) dgvPrintJobs.Columns["Phân loại"].FillWeight = 18;
            if (dgvPrintJobs.Columns["JobId"] != null) dgvPrintJobs.Columns["JobId"].FillWeight = 9;
            if (dgvPrintJobs.Columns["Vị trí"] != null) dgvPrintJobs.Columns["Vị trí"].FillWeight = 9;
            if (dgvPrintJobs.Columns["Tên tài liệu"] != null) dgvPrintJobs.Columns["Tên tài liệu"].FillWeight = 32;
            if (dgvPrintJobs.Columns["Trạng thái"] != null) dgvPrintJobs.Columns["Trạng thái"].FillWeight = 32;

            // 4. Đếm tệp đệm trong C:\Windows\System32\spool\PRINTERS
            string spoolFolder = @"C:\Windows\System32\spool\PRINTERS";
            string spoolFileInfo;
            try
            {
                int fileCount = Directory.GetFiles(spoolFolder).Length;
                spoolFileInfo = $"{fileCount} tệp (.SPL/.SHD)";
            }
            catch (UnauthorizedAccessException)
            {
                spoolFileInfo = "Bị chặn đọc (Cần quyền Admin để xem thư mục PRINTERS)";
            }
            catch (Exception ex)
            {
                spoolFileInfo = $"Lỗi: {ex.Message}";
            }

            AppendPrintLog($"Làm mới hàng đợi: {activeJobs.Count} tác vụ đang xếp hàng | Thư mục PRINTERS: {spoolFileInfo}.");
        }

        private List<JOB_INFO_1> QuerySpoolerJobsUnicode(string printerName)
        {
            var list = new List<JOB_INFO_1>();
            if (!OpenPrinter(printerName, out IntPtr hPrinter, IntPtr.Zero) || hPrinter == IntPtr.Zero)
                return list;

            try
            {
                EnumJobs(hPrinter, 0, 100, 1, IntPtr.Zero, 0, out uint pcbNeeded, out _);
                if (pcbNeeded == 0) return list;

                IntPtr pBuffer = Marshal.AllocHGlobal((int)pcbNeeded);
                try
                {
                    if (EnumJobs(hPrinter, 0, 100, 1, pBuffer, pcbNeeded, out _, out uint pcReturned))
                    {
                        int structSize = Marshal.SizeOf(typeof(JOB_INFO_1));
                        for (int i = 0; i < pcReturned; i++)
                        {
                            IntPtr currentPtr = IntPtr.Add(pBuffer, i * structSize);
                            JOB_INFO_1 jobInfo = (JOB_INFO_1)Marshal.PtrToStructure(currentPtr, typeof(JOB_INFO_1));
                            list.Add(jobInfo);
                        }
                    }
                }
                finally
                {
                    Marshal.FreeHGlobal(pBuffer);
                }
            }
            finally
            {
                ClosePrinter(hPrinter);
            }
            return list;
        }

        private string FormatSpoolJobStatus(JOB_INFO_1 job)
        {
            if (!string.IsNullOrWhiteSpace(job.pStatus))
                return job.pStatus;

            var flags = new List<string>();
            if ((job.Status & 0x0001) != 0) flags.Add("Paused (Tạm dừng)");
            if ((job.Status & 0x0002) != 0) flags.Add("Error");
            if ((job.Status & 0x0004) != 0) flags.Add("Deleting");
            if ((job.Status & 0x0008) != 0) flags.Add("Spooling");
            if ((job.Status & 0x0010) != 0) flags.Add("Printing");
            if ((job.Status & 0x0020) != 0) flags.Add("Offline");

            return flags.Count > 0
                ? string.Join(", ", flags)
                : $"Đang xếp hàng trong Spooler (Ưu tiên: {job.Priority})";
        }

        private void SendThreeTestPrintJobs()
        {
            using (PrintDialog dlg = new PrintDialog())
            {
                // Tự động chọn sẵn Fax để không bị trôi lệnh như Microsoft Print to PDF
                foreach (string p in PrinterSettings.InstalledPrinters)
                {
                    if (p.Equals("Fax", StringComparison.OrdinalIgnoreCase))
                    {
                        dlg.PrinterSettings.PrinterName = p;
                        break;
                    }
                }

                if (dlg.ShowDialog() != DialogResult.OK) return;

                string[] docNames = { "TL01", "TL02", "TL03" };
                for (int i = 0; i < docNames.Length; i++)
                {
                    string docName = docNames[i];
                    PrintDocument pd = new PrintDocument
                    {
                        DocumentName = docName,
                        PrinterSettings = (PrinterSettings)dlg.PrinterSettings.Clone(),
                        PrintController = new StandardPrintController()
                    };
                    pd.PrintPage += (s, e) =>
                    {
                        e.Graphics.DrawString($"Thu nghiem hang doi Print Spooler - {docName}", new Font("Arial", 12), Brushes.Black, 80, 80);
                    };
                    pd.Print();
                    AppendPrintLog($"Đã gửi lệnh {i + 1}/3: {docName} tới [{dlg.PrinterSettings.PrinterName}].");
                }

                RefreshPrintQueue();
            }
        }

        private void CompleteFirstJobInQueue()
        {
            var allJobs = new List<JOB_INFO_1>();
            foreach (string name in GetAllLocalPrinterNames())
                allJobs.AddRange(QuerySpoolerJobsUnicode(name));

            var firstJob = allJobs
                .OrderBy(j => j.Position == 0 ? j.JobId : j.Position)
                .ThenBy(j => j.JobId)
                .FirstOrDefault();

            if (firstJob.JobId == 0)
            {
                AppendPrintLog("Hàng đợi hiện tại đang trống, không có tác vụ để giải phóng.");
                return;
            }

            if (OpenPrinter(firstJob.pPrinterName, out IntPtr hPrinter, IntPtr.Zero) && hPrinter != IntPtr.Zero)
            {
                try
                {
                    SetJob(hPrinter, firstJob.JobId, 0, IntPtr.Zero, JOB_CONTROL_DELETE);
                    AppendPrintLog($"[MỐC T2] Tác vụ đầu tiên JobId={firstJob.JobId} ({firstJob.pDocument}) đã rời hàng đợi; các tác vụ sau đôn lên.");
                }
                finally
                {
                    ClosePrinter(hPrinter);
                }
            }
            Thread.Sleep(250);
            RefreshPrintQueue();
        }

        private void CompleteAllJobsInQueue()
        {
            foreach (string name in GetAllLocalPrinterNames())
            {
                var jobs = QuerySpoolerJobsUnicode(name);
                if (jobs.Count == 0) continue;

                if (OpenPrinter(name, out IntPtr hPrinter, IntPtr.Zero) && hPrinter != IntPtr.Zero)
                {
                    try
                    {
                        foreach (var j in jobs)
                            SetJob(hPrinter, j.JobId, 0, IntPtr.Zero, JOB_CONTROL_DELETE);
                    }
                    finally
                    {
                        ClosePrinter(hPrinter);
                    }
                }
            }
            AppendPrintLog("[MỐC T3] Đã phục vụ và giải phóng toàn bộ tác vụ trong hàng đợi in.");
            Thread.Sleep(250);
            RefreshPrintQueue();
        }

        private void RestartPrintSpoolerAdmin()
        {
            try
            {
                using (ServiceController sc = new ServiceController("Spooler"))
                {
                    AppendPrintLog("Đang dừng dịch vụ Print Spooler...");
                    if (sc.Status != ServiceControllerStatus.Stopped)
                    {
                        sc.Stop();
                        sc.WaitForStatus(ServiceControllerStatus.Stopped, TimeSpan.FromSeconds(10));
                    }

                    string spoolFolder = @"C:\Windows\System32\spool\PRINTERS";
                    foreach (string file in Directory.GetFiles(spoolFolder))
                    {
                        File.Delete(file);
                    }
                    AppendPrintLog("Đã xóa sạch các tệp đệm kẹt trong thư mục PRINTERS.");

                    sc.Start();
                    sc.WaitForStatus(ServiceControllerStatus.Running, TimeSpan.FromSeconds(10));
                    AppendPrintLog("Đã khởi động lại dịch vụ Print Spooler thành công.");
                }
                RefreshPrintQueue();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Thao tác dừng/khởi động lại dịch vụ Print Spooler yêu cầu quyền Quản trị viên (Run as administrator).\n\nChi tiết: " + ex.Message,
                    "Yêu cầu quyền Administrator",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                AppendPrintLog($"Từ chối truy cập khi khởi động lại Spooler (User Mode): {ex.Message}");
            }
        }

        private void AppendPrintLog(string message)
        {
            if (txtPrintLog == null) return;
            txtPrintLog.AppendText($"[{DateTime.Now:HH:mm:ss.fff}] {message}{Environment.NewLine}");
        }

        // =====================================================================
        // TAB 4: MÔ PHỎNG CƠ CHẾ SPOOL ĐA LUỒNG (PRODUCER – CONSUMER)
        // =====================================================================
        private TabPage CreateTab4SpoolSimulation()
        {
            TabPage page = new TabPage("4. Mô phỏng Cơ chế SPOOL") { Padding = new Padding(8) };

            FlowLayoutPanel topBar = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 42,
                FlowDirection = FlowDirection.LeftToRight
            };

            Button btnBurst = new Button { Text = "Gửi đồng loạt 4 lệnh in từ 4 tiến trình", Width = 245, Height = 28, Font = new Font("Segoe UI", 9F, FontStyle.Bold) };
            btnBurst.Click += (s, e) => TriggerBurstSimulation();
            topBar.Controls.Add(btnBurst);

            Button btnPause = new Button { Text = "Tạm dừng máy in (Pause)", Width = 175, Height = 28, Font = new Font("Segoe UI", 9F) };
            btnPause.Click += (s, e) =>
            {
                isPrinterPaused = true;
                AppendSimLog("[MÁY IN VẬT LÝ] Tạm dừng xử lý (Paused). Các tiến trình vẫn có thể đẩy lệnh vào vùng đệm SPOOL.");
            };
            topBar.Controls.Add(btnPause);

            Button btnResume = new Button { Text = "Tiếp tục in (Resume)", Width = 165, Height = 28, Font = new Font("Segoe UI", 9F) };
            btnResume.Click += (s, e) =>
            {
                isPrinterPaused = false;
                AppendSimLog("[MÁY IN VẬT LÝ] Tiếp tục lấy tuần tự từng tác vụ trong hàng đợi SPOOL để in.");
            };
            topBar.Controls.Add(btnResume);

            GroupBox grpStatus = new GroupBox
            {
                Text = "Trạng thái Vùng đệm SPOOL (Thiết bị ảo) và Máy in vật lý (Tài nguyên găng)",
                Dock = DockStyle.Top,
                Height = 115,
                Padding = new Padding(10)
            };

            lblQueueCapacity = new Label { Text = "Hàng đợi SPOOL (Đĩa đệm): 0 / 5 lệnh in", Dock = DockStyle.Top, Height = 22, Font = new Font("Segoe UI", 9F) };
            pbQueueCapacity = new ProgressBar { Minimum = 0, Maximum = 5, Dock = DockStyle.Top, Height = 20 };

            lblCurrentPrinting = new Label { Text = "Máy in vật lý: Đang rảnh (Idle)", Dock = DockStyle.Top, Height = 24, Font = new Font("Segoe UI", 9F, FontStyle.Bold), Padding = new Padding(0, 4, 0, 0) };
            pbPhysicalPrinter = new ProgressBar { Minimum = 0, Maximum = 100, Dock = DockStyle.Top, Height = 20 };

            grpStatus.Controls.Add(pbPhysicalPrinter);
            grpStatus.Controls.Add(lblCurrentPrinting);
            grpStatus.Controls.Add(pbQueueCapacity);
            grpStatus.Controls.Add(lblQueueCapacity);

            txtSimLog = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.White,
                Font = new Font("Consolas", 9.5F)
            };

            page.Controls.Add(txtSimLog);
            page.Controls.Add(grpStatus);
            page.Controls.Add(topBar);
            return page;
        }

        private void TriggerBurstSimulation()
        {
            string[] apps =
            {
                "WINWORD.EXE (BaoCao.docx)",
                "CHROME.EXE (TaiLieu.pdf)",
                "EXCEL.EXE (BangTinh.xlsx)",
                "POWERPNT.EXE (Slide.pptx)"
            };

            for (int i = 0; i < apps.Length; i++)
            {
                string app = apps[i];
                int pages = 3 + i;
                Task.Run(() =>
                {
                    bool added = spoolQueue.TryAdd(new PrintJobSim(app, pages));
                    if (!IsDisposed)
                    {
                        BeginInvoke(new Action(() =>
                        {
                            UpdateSimQueueBar();
                            if (added)
                                AppendSimLog($"[PRODUCER - {app}] Ghi tệp trung gian vào vùng đệm SPOOL ({pages} trang) -> Giải phóng tiến trình ngay!");
                            else
                                AppendSimLog($"[CẢNH BÁO] Hàng đợi SPOOL đã đầy (5/5), tiến trình {app} phải chờ giải phóng chỗ trống.");
                        }));
                    }
                });
            }
        }

        private void StartPhysicalPrinterConsumer()
        {
            Task.Run(() =>
            {
                try
                {
                    foreach (var job in spoolQueue.GetConsumingEnumerable(simCts.Token))
                    {
                        while (isPrinterPaused && !simCts.Token.IsCancellationRequested)
                        {
                            Thread.Sleep(200);
                        }

                        if (!IsDisposed)
                        {
                            BeginInvoke(new Action(() =>
                            {
                                UpdateSimQueueBar();
                                lblCurrentPrinting.Text = $"Máy in vật lý: Đang in {job.AppName} ({job.Pages} trang)...";
                                AppendSimLog($"[CONSUMER - MÁY IN VẬT LÝ] Bắt đầu rút lệnh {job.AppName} khỏi SPOOL để in.");
                            }));
                        }

                        for (int pct = 0; pct <= 100; pct += 10)
                        {
                            while (isPrinterPaused && !simCts.Token.IsCancellationRequested)
                            {
                                Thread.Sleep(200);
                            }
                            simCts.Token.ThrowIfCancellationRequested();

                            int currentPct = pct;
                            if (!IsDisposed)
                            {
                                BeginInvoke(new Action(() =>
                                {
                                    pbPhysicalPrinter.Value = currentPct;
                                }));
                            }
                            Thread.Sleep(220);
                        }

                        if (!IsDisposed)
                        {
                            BeginInvoke(new Action(() =>
                            {
                                AppendSimLog($"[HOÀN TẤT] Đã in xong {job.AppName} và xóa tệp đệm.");
                                lblCurrentPrinting.Text = "Máy in vật lý: Đang rảnh (Idle)";
                                pbPhysicalPrinter.Value = 0;
                            }));
                        }
                    }
                }
                catch (OperationCanceledException) { }
            }, simCts.Token);
        }

        private void UpdateSimQueueBar()
        {
            int count = Math.Min(spoolQueue.Count, 5);
            pbQueueCapacity.Value = count;
            lblQueueCapacity.Text = $"Hàng đợi SPOOL (Đĩa đệm): {count} / 5 lệnh in";
        }

        private void AppendSimLog(string message)
        {
            if (txtSimLog == null) return;
            txtSimLog.AppendText($"[{DateTime.Now:HH:mm:ss.fff}] {message}{Environment.NewLine}");
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            StopUsbWatcher();
            simCts.Cancel();
            base.OnFormClosing(e);
        }
    }
}