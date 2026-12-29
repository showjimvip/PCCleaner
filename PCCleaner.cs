// PC 清理维护工具 - C盘垃圾清理 + 打印服务维护 + 进程管理 + 软件卸载
// 目标框架: .NET Framework 4.0 (Windows 自带, 无需安装运行时)
// 需要管理员权限 (通过 app.manifest 提权)
// 编译: csc.exe /target:winexe /win32manifest:app.manifest /win32icon:PCCleaner.ico /out:PCCleaner.exe
//        /r:System.Windows.Forms.dll /r:System.Drawing.dll
//        /r:System.ServiceProcess.dll /r:System.Management.dll /codepage:65001 PCCleaner.cs
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.ServiceProcess;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;
using System.Management;

// 程序集版本信息 (显示在 exe 属性的"详细信息"中)
[assembly: System.Reflection.AssemblyTitle("PC 清理维护工具")]
[assembly: System.Reflection.AssemblyProduct("PC 清理维护工具")]
[assembly: System.Reflection.AssemblyVersion("1.0.0.1")]
[assembly: System.Reflection.AssemblyFileVersion("1.0.0.1")]
[assembly: System.Reflection.AssemblyInformationalVersion("1.0.0.1")]

namespace PCCleaner
{
    internal static class Program
    {
        private const string MutexName = "Global\\PCCleaner_SingleInstance_Mutex_XQ_2026";
        private static Mutex _mutex;

        [STAThread]
        private static void Main()
        {
            // 单实例检测: 已有实例运行时, 激活已有窗口并退出
            bool createdNew;
            _mutex = new Mutex(true, MutexName, out createdNew);
            if (!createdNew)
            {
                // 找到已运行的窗口并置前
                ActivateExistingWindow();
                return;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());

            _mutex.ReleaseMutex();
            _mutex.Dispose();
        }

        // 查找并激活已运行的工具窗口
        private static void ActivateExistingWindow()
        {
            IntPtr hwnd = IntPtr.Zero;
            // 通过窗口标题前缀查找
            hwnd = Win32.FindWindow(null, "PC 清理维护工具");
            if (hwnd == IntPtr.Zero)
            {
                // 标题可能被后续版本修改, 尝试模糊匹配
                hwnd = Win32.FindWindowByTitlePrefix("PC 清理维护工具");
            }
            if (hwnd != IntPtr.Zero)
            {
                // 若窗口被最小化, 先恢复
                if (Win32.IsIconic(hwnd))
                    Win32.ShowWindow(hwnd, Win32.SW_RESTORE);
                // 置前并激活
                Win32.SetForegroundWindow(hwnd);
            }
            else
            {
                MessageBox.Show("工具已在运行中, 请勿重复打开。", "提示",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
    }

    // ===================== 数据模型 =====================

    internal enum CleanKind { Directory, Files, RecycleBin }

    internal class JunkItem
    {
        public string Name;
        public string Path;
        public string Description;
        public CleanKind Kind;
        public string SearchPattern = "*"; // 用于 Files 类型
        public long Size;       // 字节
        public int FileCount;
        public bool Checked = true;
        public bool Scanned;
    }

    internal class CleanProgressState
    {
        public int Percent;
        public string Text = "";
    }

    internal class ProcInfo
    {
        public int Pid;
        public string Name = "";
        public string Path = "";
        public string Description = "";
        public string Company = "";
        public double CpuPercent;
        public long MemoryBytes;
    }

    internal class AppInfo
    {
        public string Name = "";
        public string Version = "";
        public string Publisher = "";
        public string Size = "";
        public string InstallDate = "";
        public string UninstallString = "";
        public string RegKey = "";
        public string DisplayIcon = "";
        public string InstallLocation = "";
    }

    internal class PrintRow
    {
        public string[] Cols;
        public string JobName;   // WMI Name (PrinterName,JobId), null for cache files
    }

    // ===================== 主窗体 =====================

    internal class MainForm : Form
    {
        private TabControl _tabs;
        // C盘清理
        private ListView _junkList;
        private Button _scanBtn, _cleanBtn, _selAllBtn, _selNoneBtn;
        private Label _junkTotal;
        private ProgressBar _junkProgress;
        private Label _junkProgressLbl;
        private StatusStrip _status;
        private ToolStripStatusLabel _statusLabel;
        private readonly List<JunkItem> _junkItems = new List<JunkItem>();
        private readonly BackgroundWorker _scanWorker = new BackgroundWorker();
        private readonly BackgroundWorker _cleanWorker = new BackgroundWorker();
        // 打印服务
        private ListView _printList;
        private Button _refreshPrintBtn, _cleanPrintBtn, _cancelJobsBtn, _restartSvcBtn, _stopSvcBtn, _startSvcBtn;
        private Label _svcStatusLbl, _printTotal;
        private readonly BackgroundWorker _printWorker = new BackgroundWorker();
        private System.Windows.Forms.Timer _printMonitorTimer;
        private int _lastPrintJobCount = -1;   // -1 = 未知, 用于首次不触发刷新
        // 进程管理
        private ListView _procList;
        private Button _refreshProcBtn, _killProcBtn;
        private TextBox _procFilter;
        private Label _procTotal;
        private List<ProcInfo> _procAll = new List<ProcInfo>();
        private ImageList _procImageList;
        private readonly Dictionary<string, string> _procIconKeys = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly BackgroundWorker _procWorker = new BackgroundWorker();
        private int _procSortColumn = -1;
        private bool _procSortDesc = false;
        // 软件卸载
        private ListView _appList;
        private Button _refreshAppBtn, _uninstallBtn, _openRegBtn;
        private TextBox _appFilter;
        private Label _appTotal;
        private readonly BackgroundWorker _appWorker = new BackgroundWorker();
        private List<AppInfo> _apps = new List<AppInfo>();
        private ImageList _appImageList;
        private readonly Dictionary<string, string> _appIconKeys = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        // 硬件信息
        private ListView _hwList;
        private Button _refreshHwBtn;
        private readonly BackgroundWorker _hwWorker = new BackgroundWorker();

        private static readonly string SpoolFolder = Environment.SystemDirectory + @"\spool\PRINTERS";

        public MainForm()
        {
            InitializeUI();
            InitWorkers();
            BuildJunkDefinitions();
            // 窗体显示后自动查询打印服务状态 + 刷新打印缓存
            Load += (s, e) =>
            {
                UpdateSvcStatusLabel();
                RefreshPrint();
            };
        }

        private void InitializeUI()
        {
            Text = "PC 清理维护工具 v1.0.0.1  (C盘清理 / 打印服务 / 进程管理 / 软件卸载 / 硬件信息)";
            try
            {
                Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch { }
            Width = 1040;
            Height = 720;
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(920, 620);
            Font = new Font("Microsoft YaHei UI", 9F);

            _tabs = new TabControl { Dock = DockStyle.Fill };
            _tabs.TabPages.Add(BuildJunkTab());
            _tabs.TabPages.Add(BuildPrintTab());
            _tabs.TabPages.Add(BuildProcessTab());
            _tabs.TabPages.Add(BuildUninstallTab());
            _tabs.TabPages.Add(BuildHardwareTab());
            Controls.Add(_tabs);

            _status = new StatusStrip { Dock = DockStyle.Bottom };
            _statusLabel = new ToolStripStatusLabel { Text = "就绪。" };
            _status.Items.Add(_statusLabel);
            Controls.Add(_status);

            _tabs.BringToFront();

            // 打印任务自动监控定时器 (仅打印服务标签页激活时运行)
            _printMonitorTimer = new System.Windows.Forms.Timer { Interval = 3000 };
            _printMonitorTimer.Tick += PrintMonitorTimer_Tick;
            _tabs.SelectedIndexChanged += (s, e) =>
            {
                if (_tabs.SelectedTab != null && _tabs.SelectedTab.Text == "打印服务维护")
                {
                    _lastPrintJobCount = -1;   // 切入时重置, 避免误触发
                    _printMonitorTimer.Start();
                }
                else
                {
                    _printMonitorTimer.Stop();
                }
            };
        }

        // ---------- C盘清理 标签页 ----------
        private TabPage BuildJunkTab()
        {
            var page = new TabPage("C盘垃圾清理");

            var top = new Panel { Dock = DockStyle.Top, Height = 94, Padding = new Padding(10, 8, 10, 4) };
            page.Controls.Add(top);

            _scanBtn = NewBtn("扫描可清理项", 130, Color.FromArgb(225, 240, 255));
            _scanBtn.Location = new Point(10, 10);
            _scanBtn.Click += (s, e) => StartScan();
            top.Controls.Add(_scanBtn);

            _cleanBtn = NewBtn("清理选中项", 130, Color.FromArgb(225, 255, 225));
            _cleanBtn.Location = new Point(150, 10);
            _cleanBtn.Click += (s, e) => StartClean();
            _cleanBtn.Enabled = false;
            top.Controls.Add(_cleanBtn);

            _selAllBtn = NewBtn("全选", 70, SystemColors.Control);
            _selAllBtn.Location = new Point(290, 10);
            _selAllBtn.Click += (s, e) => SetAllChecked(true);
            top.Controls.Add(_selAllBtn);

            _selNoneBtn = NewBtn("全不选", 70, SystemColors.Control);
            _selNoneBtn.Location = new Point(366, 10);
            _selNoneBtn.Click += (s, e) => SetAllChecked(false);
            top.Controls.Add(_selNoneBtn);

            _junkTotal = new Label
            {
                Location = new Point(450, 14),
                AutoSize = true,
                ForeColor = Color.FromArgb(120, 120, 120),
                Text = ""
            };
            top.Controls.Add(_junkTotal);

            var tip = new Label
            {
                Location = new Point(10, 40),
                AutoSize = true,
                ForeColor = Color.Gray,
                Text = "提示: 勾选要清理的项目后点击「清理选中项」。被占用的文件会自动跳过。扫描/清理期间请勿关闭程序。"
            };
            top.Controls.Add(tip);

            _junkProgress = new ProgressBar
            {
                Location = new Point(10, 64),
                Width = 560,
                Height = 16,
                Minimum = 0,
                Maximum = 100,
                Value = 0,
                Visible = false
            };
            top.Controls.Add(_junkProgress);

            _junkProgressLbl = new Label
            {
                Location = new Point(580, 64),
                AutoSize = true,
                ForeColor = Color.FromArgb(80, 80, 80),
                Visible = false
            };
            top.Controls.Add(_junkProgressLbl);

            _junkList = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                CheckBoxes = true
            };
            _junkList.Columns.Add("项目", 220);
            _junkList.Columns.Add("大小", 100);
            _junkList.Columns.Add("文件数", 80);
            _junkList.Columns.Add("路径", 320);
            _junkList.Columns.Add("说明", 220);
            _junkList.ItemChecked += (s, e) => UpdateJunkTotal();
            page.Controls.Add(_junkList);

            _junkList.BringToFront();
            return page;
        }

        // ---------- 打印服务 标签页 ----------
        private TabPage BuildPrintTab()
        {
            var page = new TabPage("打印服务维护");

            var top = new Panel { Dock = DockStyle.Top, Height = 110, Padding = new Padding(10, 8, 10, 4) };
            page.Controls.Add(top);

            var svcLbl = new Label { Text = "打印后台服务 (Spooler) 状态:", Location = new Point(10, 12), AutoSize = true };
            top.Controls.Add(svcLbl);
            _svcStatusLbl = new Label
            {
                Location = new Point(190, 12),
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold),
                Text = "查询中…",
                ForeColor = Color.Gray
            };
            top.Controls.Add(_svcStatusLbl);

            _refreshPrintBtn = NewBtn("刷新打印任务/缓存", 160, Color.FromArgb(225, 240, 255));
            _refreshPrintBtn.Location = new Point(10, 38);
            _refreshPrintBtn.Click += (s, e) => RefreshPrint();
            top.Controls.Add(_refreshPrintBtn);

            _cleanPrintBtn = NewBtn("清理打印缓存", 140, Color.FromArgb(225, 255, 225));
            _cleanPrintBtn.Location = new Point(178, 38);
            _cleanPrintBtn.Click += (s, e) => CleanPrintCache();
            top.Controls.Add(_cleanPrintBtn);

            _cancelJobsBtn = NewBtn("取消所有打印任务", 140, Color.FromArgb(255, 230, 225));
            _cancelJobsBtn.Location = new Point(326, 38);
            _cancelJobsBtn.Click += (s, e) => CancelAllPrintJobs();
            top.Controls.Add(_cancelJobsBtn);

            _restartSvcBtn = NewBtn("重启打印服务", 120, Color.FromArgb(255, 240, 225));
            _restartSvcBtn.Location = new Point(474, 38);
            _restartSvcBtn.Click += (s, e) => RestartSpooler();
            top.Controls.Add(_restartSvcBtn);

            _stopSvcBtn = NewBtn("停止", 60, SystemColors.Control);
            _stopSvcBtn.Location = new Point(602, 38);
            _stopSvcBtn.Click += (s, e) => SetSpooler(false);
            top.Controls.Add(_stopSvcBtn);

            _startSvcBtn = NewBtn("启动", 60, SystemColors.Control);
            _startSvcBtn.Location = new Point(670, 38);
            _startSvcBtn.Click += (s, e) => SetSpooler(true);
            top.Controls.Add(_startSvcBtn);

            _printTotal = new Label
            {
                Location = new Point(740, 42),
                AutoSize = true,
                ForeColor = Color.FromArgb(120, 120, 120),
                Text = ""
            };
            top.Controls.Add(_printTotal);

            var tip = new Label
            {
                Location = new Point(10, 70),
                AutoSize = true,
                ForeColor = Color.Gray,
                Text = "清理打印缓存会自动: 停止打印服务 → 删除缓存文件(.SPL/.SHD) → 重新启动服务。打印队列中的未完成任务将被清除。"
            };
            top.Controls.Add(tip);

            _printList = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true
            };
            _printList.Columns.Add("类型", 70);
            _printList.Columns.Add("打印机", 110);
            _printList.Columns.Add("文档名/文件名", 180);
            _printList.Columns.Add("用户", 70);
            _printList.Columns.Add("页数", 45);
            _printList.Columns.Add("状态", 60);
            _printList.Columns.Add("大小", 70);
            _printList.Columns.Add("打印数据", 150);
            _printList.Columns.Add("任务描述", 150);
            _printList.Columns.Add("时间", 130);
            _printList.Columns.Add("路径", 180);
            page.Controls.Add(_printList);

            _printList.BringToFront();

            // 右键菜单: 取消打印任务
            var printCtxMenu = new ContextMenuStrip();
            var miCancelJob = new ToolStripMenuItem("取消此打印任务");
            miCancelJob.Click += (s, e) => CancelSelectedPrintJob();
            printCtxMenu.Items.Add(miCancelJob);
            _printList.ContextMenuStrip = printCtxMenu;

            return page;
        }

        private Button NewBtn(string text, int w, Color back)
        {
            return new Button
            {
                Text = text,
                Width = w,
                Height = 28,
                FlatStyle = FlatStyle.Flat,
                BackColor = back,
                UseVisualStyleBackColor = (back == SystemColors.Control)
            };
        }

        // ---------- 进程管理 标签页 ----------
        private TabPage BuildProcessTab()
        {
            var page = new TabPage("进程管理");

            var top = new Panel { Dock = DockStyle.Top, Height = 64, Padding = new Padding(10, 8, 10, 4) };
            page.Controls.Add(top);

            _refreshProcBtn = NewBtn("刷新进程", 110, Color.FromArgb(225, 240, 255));
            _refreshProcBtn.Location = new Point(10, 10);
            _refreshProcBtn.Click += (s, e) => RefreshProcesses();
            top.Controls.Add(_refreshProcBtn);

            _killProcBtn = NewBtn("结束选中进程", 130, Color.FromArgb(255, 230, 225));
            _killProcBtn.Location = new Point(130, 10);
            _killProcBtn.Click += (s, e) => KillSelectedProcess();
            top.Controls.Add(_killProcBtn);

            var filterLbl = new Label { Text = "筛选:", Location = new Point(276, 14), AutoSize = true };
            top.Controls.Add(filterLbl);
            _procFilter = new TextBox { Location = new Point(316, 11), Width = 200 };
            _procFilter.TextChanged += (s, e) => ApplyProcFilter();
            top.Controls.Add(_procFilter);

            _procTotal = new Label { Location = new Point(530, 14), AutoSize = true, ForeColor = Color.Gray, Text = "" };
            top.Controls.Add(_procTotal);

            var tip = new Label
            {
                Location = new Point(10, 40), AutoSize = true, ForeColor = Color.Gray,
                Text = "提示: 选中进程后点击「结束选中进程」。CPU 占用通过采样计算(约0.5秒), 系统关键进程可能无法结束。"
            };
            top.Controls.Add(tip);

            _procList = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                MultiSelect = true
            };
            _procImageList = new ImageList { ColorDepth = ColorDepth.Depth32Bit, ImageSize = new Size(16, 16) };
            _procImageList.Images.Add("default", SystemIcons.Application.ToBitmap());
            _procList.SmallImageList = _procImageList;
            _procList.Columns.Add("进程名", 180);
            _procList.Columns.Add("PID", 70);
            _procList.Columns.Add("CPU%", 70);
            _procList.Columns.Add("内存", 90);
            _procList.Columns.Add("公司", 120);
            _procList.Columns.Add("可执行文件路径", 420);

            // 右键菜单
            var ctxMenu = new ContextMenuStrip();
            var miOpenLocation = new ToolStripMenuItem("打开文件所在位置");
            miOpenLocation.Click += (s, e) => OpenProcessLocation();
            var miKill = new ToolStripMenuItem("结束进程");
            miKill.Click += (s, e) => KillSelectedProcess();
            ctxMenu.Items.Add(miOpenLocation);
            ctxMenu.Items.Add(new ToolStripSeparator());
            ctxMenu.Items.Add(miKill);
            _procList.ContextMenuStrip = ctxMenu;
            _procList.ColumnClick += (s, e) =>
            {
                if (_procSortColumn == e.Column)
                    _procSortDesc = !_procSortDesc;
                else
                {
                    _procSortColumn = e.Column;
                    _procSortDesc = false;
                }
                SortProcList();
            };

            page.Controls.Add(_procList);

            _procList.BringToFront();
            return page;
        }

        // ---------- 软件卸载 标签页 ----------
        private TabPage BuildUninstallTab()
        {
            var page = new TabPage("软件卸载");

            var top = new Panel { Dock = DockStyle.Top, Height = 64, Padding = new Padding(10, 8, 10, 4) };
            page.Controls.Add(top);

            _refreshAppBtn = NewBtn("刷新已安装软件", 150, Color.FromArgb(225, 240, 255));
            _refreshAppBtn.Location = new Point(10, 10);
            _refreshAppBtn.Click += (s, e) => RefreshApps();
            top.Controls.Add(_refreshAppBtn);

            _uninstallBtn = NewBtn("卸载选中软件", 130, Color.FromArgb(255, 230, 225));
            _uninstallBtn.Location = new Point(170, 10);
            _uninstallBtn.Click += (s, e) => UninstallSelected();
            top.Controls.Add(_uninstallBtn);

            _openRegBtn = NewBtn("打开注册表项", 110, SystemColors.Control);
            _openRegBtn.Location = new Point(310, 10);
            _openRegBtn.Click += (s, e) => OpenRegSelected();
            top.Controls.Add(_openRegBtn);

            var filterLbl = new Label { Text = "筛选:", Location = new Point(436, 14), AutoSize = true };
            top.Controls.Add(filterLbl);
            _appFilter = new TextBox { Location = new Point(476, 11), Width = 200 };
            _appFilter.TextChanged += (s, e) => ApplyAppFilter();
            top.Controls.Add(_appFilter);

            _appTotal = new Label { Location = new Point(690, 14), AutoSize = true, ForeColor = Color.Gray, Text = "" };
            top.Controls.Add(_appTotal);

            var tip = new Label
            {
                Location = new Point(10, 40), AutoSize = true, ForeColor = Color.Gray,
                Text = "提示: 卸载会调用软件自身的卸载程序。列表来自注册表卸载项(含64位/32位/当前用户)。"
            };
            top.Controls.Add(tip);

            _appImageList = new ImageList { ImageSize = new Size(16, 16), ColorDepth = ColorDepth.Depth32Bit };
            _appList = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                MultiSelect = false,
                SmallImageList = _appImageList
            };
            _appList.Columns.Add("软件名称", 240);
            _appList.Columns.Add("版本", 90);
            _appList.Columns.Add("发布者", 150);
            _appList.Columns.Add("大小", 90);
            _appList.Columns.Add("安装日期", 100);
            page.Controls.Add(_appList);

            _appList.BringToFront();

            // 右键菜单: 卸载 / 打开文件位置
            var appCtxMenu = new ContextMenuStrip();
            var miAppUninstall = new ToolStripMenuItem("卸载");
            miAppUninstall.Click += (s, e) => UninstallSelected();
            var miAppOpenLoc = new ToolStripMenuItem("打开文件位置");
            miAppOpenLoc.Click += (s, e) => OpenAppLocation();
            appCtxMenu.Items.Add(miAppUninstall);
            appCtxMenu.Items.Add(miAppOpenLoc);
            _appList.ContextMenuStrip = appCtxMenu;

            return page;
        }

        // ---------- 硬件信息 标签页 ----------
        private TabPage BuildHardwareTab()
        {
            var page = new TabPage("硬件信息");

            var top = new Panel { Dock = DockStyle.Top, Height = 50, Padding = new Padding(10, 8, 10, 4) };
            page.Controls.Add(top);

            _refreshHwBtn = NewBtn("刷新硬件信息", 120, Color.FromArgb(225, 240, 255));
            _refreshHwBtn.Location = new Point(10, 10);
            _refreshHwBtn.Click += (s, e) => RefreshHardware();
            top.Controls.Add(_refreshHwBtn);

            var tip = new Label
            {
                Location = new Point(140, 14), AutoSize = true, ForeColor = Color.Gray,
                Text = "通过 WMI 查询, 首次加载可能需要数秒。"
            };
            top.Controls.Add(tip);

            _hwList = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                MultiSelect = false
            };
            _hwList.Columns.Add("类别", 90);
            _hwList.Columns.Add("名称/型号", 260);
            _hwList.Columns.Add("制造商", 150);
            _hwList.Columns.Add("规格/容量", 170);
            _hwList.Columns.Add("版本/驱动", 170);
            _hwList.Columns.Add("序列号/MAC", 170);
            _hwList.Columns.Add("备注", 260);

            // 右键菜单: 复制指定列信息
            var hwMenu = new ContextMenuStrip();
            hwMenu.Items.Add("复制类别", null, (s, e) => CopyHardwareColumn(0));
            hwMenu.Items.Add("复制名称/型号", null, (s, e) => CopyHardwareColumn(1));
            hwMenu.Items.Add("复制制造商", null, (s, e) => CopyHardwareColumn(2));
            hwMenu.Items.Add("复制规格/容量", null, (s, e) => CopyHardwareColumn(3));
            hwMenu.Items.Add("复制版本/驱动", null, (s, e) => CopyHardwareColumn(4));
            hwMenu.Items.Add("复制序列号/MAC", null, (s, e) => CopyHardwareColumn(5));
            hwMenu.Items.Add("复制备注", null, (s, e) => CopyHardwareColumn(6));
            hwMenu.Items.Add(new ToolStripSeparator());
            hwMenu.Items.Add("复制整行", null, (s, e) => CopyHardwareRow());
            _hwList.ContextMenuStrip = hwMenu;
            _hwList.MouseDown += (s, e) =>
            {
                if (e.Button == MouseButtons.Right)
                {
                    var item = _hwList.GetItemAt(e.X, e.Y);
                    if (item != null)
                    {
                        _hwList.SelectedItems.Clear();
                        item.Selected = true;
                        item.Focused = true;
                    }
                }
            };
            page.Controls.Add(_hwList);

            _hwList.BringToFront();
            return page;
        }

        // ===================== 扫描/清理 worker 初始化 =====================

        private void InitWorkers()
        {
            _scanWorker.DoWork += ScanWorker_DoWork;
            _scanWorker.RunWorkerCompleted += ScanWorker_Completed;
            _scanWorker.WorkerReportsProgress = true;
            _scanWorker.ProgressChanged += (s, e) =>
            {
                string text = e.UserState as string;
                if (text == null) return;
                _junkProgressLbl.Text = text;
                _statusLabel.Text = text;
            };

            _cleanWorker.DoWork += CleanWorker_DoWork;
            _cleanWorker.RunWorkerCompleted += CleanWorker_Completed;
            _cleanWorker.WorkerReportsProgress = true;
            _cleanWorker.ProgressChanged += CleanWorker_ProgressChanged;

            _printWorker.DoWork += PrintWorker_DoWork;
            _printWorker.RunWorkerCompleted += PrintWorker_Completed;

            _procWorker.DoWork += ProcWorker_DoWork;
            _procWorker.RunWorkerCompleted += ProcWorker_Completed;

            _appWorker.DoWork += AppWorker_DoWork;
            _appWorker.RunWorkerCompleted += AppWorker_Completed;

            _hwWorker.DoWork += HwWorker_DoWork;
            _hwWorker.RunWorkerCompleted += HwWorker_Completed;
            _hwWorker.WorkerReportsProgress = true;
            _hwWorker.ProgressChanged += (s, e) => { _statusLabel.Text = (string)e.UserState; };
        }

        // ===================== 垃圾项定义 =====================

        private void BuildJunkDefinitions()
        {
            _junkItems.Clear();
            string local = Environment.GetEnvironmentVariable("LOCALAPPDATA");
            string progData = Environment.GetEnvironmentVariable("PROGRAMDATA");
            string user = Environment.GetEnvironmentVariable("USERPROFILE");

            Add("Windows 临时文件", Environment.GetEnvironmentVariable("windir") + @"\Temp",
                "系统及更新产生的临时文件", CleanKind.Directory);
            Add("用户临时文件", user + @"\AppData\Local\Temp",
                "应用程序运行产生的临时文件", CleanKind.Directory);
            Add("Windows 更新下载缓存", Environment.GetEnvironmentVariable("windir") + @"\SoftwareDistribution\Download",
                "已安装更新的下载缓存, 可安全删除", CleanKind.Directory);
            Add("预读取文件", Environment.GetEnvironmentVariable("windir") + @"\Prefetch",
                "程序启动预读取数据, 删除后系统会重建", CleanKind.Files, "*.pf");
            Add("系统 CBS 日志", Environment.GetEnvironmentVariable("windir") + @"\Logs\CBS",
                "组件维护日志文件", CleanKind.Directory);
            Add("缩略图缓存", local + @"\Microsoft\Windows\Explorer",
                "资源管理器缩略图缓存, 删除后自动重建", CleanKind.Files, "thumbcache_*.db");
            Add("图标缓存", local + @"\Microsoft\Windows\Explorer",
                "图标缓存数据库", CleanKind.Files, "iconcache_*.db");
            Add("Windows 错误报告", progData + @"\Microsoft\Windows\WER",
                "崩溃与错误报告存档", CleanKind.Directory);
            Add("内存转储文件", Environment.GetEnvironmentVariable("windir"),
                "系统蓝屏/崩溃内存转储", CleanKind.Files, "*.dmp");
            Add("小内存转储", Environment.GetEnvironmentVariable("windir") + @"\Minidump",
                "蓝屏小转储文件", CleanKind.Directory);
            Add("回收站", "C:\\",
                "各盘回收站内容 (全部清空)", CleanKind.RecycleBin);
        }

        private void Add(string name, string path, string desc, CleanKind kind, string pattern = "*")
        {
            _junkItems.Add(new JunkItem
            {
                Name = name,
                Path = path,
                Description = desc,
                Kind = kind,
                SearchPattern = pattern
            });
        }

        // ===================== 扫描 =====================

        private void StartScan()
        {
            if (_scanWorker.IsBusy) return;
            _junkList.Items.Clear();
            _scanBtn.Enabled = false;
            _cleanBtn.Enabled = false;
            _junkTotal.Text = "";
            // 扫描总时长未知: 进度条使用滚动样式表示正在工作
            _junkProgress.Style = ProgressBarStyle.Marquee;
            _junkProgress.Value = 0;
            _junkProgress.Visible = true;
            _junkProgressLbl.Text = "准备扫描…";
            _junkProgressLbl.Visible = true;
            foreach (var ji in _junkItems) { ji.Size = 0; ji.FileCount = 0; ji.Scanned = false; }
            _statusLabel.Text = "正在扫描…";
            _scanWorker.RunWorkerAsync();
        }

        private void ScanWorker_DoWork(object sender, DoWorkEventArgs e)
        {
            for (int i = 0; i < _junkItems.Count; i++)
            {
                var ji = _junkItems[i];
                _scanWorker.ReportProgress(0, string.Format("正在扫描: {0} ({1}/{2})", ji.Name, i + 1, _junkItems.Count));
                try
                {
                    if (ji.Kind == CleanKind.RecycleBin)
                    {
                        var info = new Win32.SHQUERYRBINFO();
                        info.cbSize = System.Runtime.InteropServices.Marshal.SizeOf(info);
                        if (Win32.SHQueryRecycleBin(ji.Path, ref info) == 0)
                        {
                            ji.Size = info.i64Size;
                            ji.FileCount = (int)Math.Min(int.MaxValue, info.i64NumItems);
                        }
                    }
                    else if (ji.Kind == CleanKind.Files)
                    {
                        long size; int count;
                        ScanFiles(ji.Path, ji.SearchPattern, out size, out count);
                        ji.Size = size; ji.FileCount = count;
                    }
                    else // Directory
                    {
                        long size; int count;
                        ScanDir(ji.Path, out size, out count);
                        ji.Size = size; ji.FileCount = count;
                    }
                }
                catch { ji.Size = 0; ji.FileCount = 0; }
                ji.Scanned = true;
            }
        }

        private static void ScanDir(string dir, out long size, out int count)
        {
            size = 0; count = 0;
            if (!Directory.Exists(dir)) return;
            var stack = new Stack<string>();
            stack.Push(dir);
            while (stack.Count > 0)
            {
                string current = stack.Pop();
                string[] files = null, dirs = null;
                try { files = Directory.GetFiles(current); } catch { }
                if (files != null)
                    foreach (var f in files)
                        try { size += new FileInfo(f).Length; count++; } catch { }
                try { dirs = Directory.GetDirectories(current); } catch { }
                if (dirs != null)
                    foreach (var d in dirs) stack.Push(d);
            }
        }

        private static void ScanFiles(string dir, string pattern, out long size, out int count)
        {
            size = 0; count = 0;
            if (!Directory.Exists(dir)) return;
            string[] files = null;
            try { files = Directory.GetFiles(dir, pattern, SearchOption.TopDirectoryOnly); } catch { }
            if (files != null)
                foreach (var f in files)
                    try { size += new FileInfo(f).Length; count++; } catch { }
        }

        private void ScanWorker_Completed(object sender, RunWorkerCompletedEventArgs e)
        {
            _junkList.BeginUpdate();
            _junkList.Items.Clear();
            long total = 0; int totalFiles = 0;
            foreach (var ji in _junkItems)
            {
                var item = new ListViewItem(ji.Name) { Tag = ji, Checked = ji.Checked && ji.Size > 0 };
                item.SubItems.Add(FormatSize(ji.Size));
                item.SubItems.Add(ji.FileCount.ToString());
                item.SubItems.Add(ji.Kind == CleanKind.RecycleBin ? "(回收站)" : ji.Path);
                item.SubItems.Add(ji.Description);
                if (ji.Size == 0)
                {
                    item.ForeColor = Color.Gray;
                    item.Checked = false;
                }
                _junkList.Items.Add(item);
                total += ji.Size;
                totalFiles += ji.FileCount;
            }
            _junkList.EndUpdate();
            _junkProgress.Visible = false;
            _junkProgressLbl.Visible = false;
            _scanBtn.Enabled = true;
            _cleanBtn.Enabled = _junkItems.Any(x => x.Size > 0);
            UpdateJunkTotal();
            _statusLabel.Text = string.Format("扫描完成, 共 {0} 项, 合计 {1} ({2} 个文件)。",
                _junkItems.Count, FormatSize(total), totalFiles);
        }

        private void UpdateJunkTotal()
        {
            long sel = 0;
            foreach (ListViewItem it in _junkList.Items)
            {
                if (it.Checked && it.Tag is JunkItem)
                    sel += ((JunkItem)it.Tag).Size;
            }
            _junkTotal.Text = "已选可清理: " + FormatSize(sel);
        }

        private void SetAllChecked(bool check)
        {
            foreach (ListViewItem it in _junkList.Items)
                if (it.ForeColor != Color.Gray)
                    it.Checked = check;
        }

        // ===================== 清理 =====================

        private void StartClean()
        {
            var selected = _junkList.Items.Cast<ListViewItem>()
                .Where(it => it.Checked && it.Tag is JunkItem)
                .Select(it => (JunkItem)it.Tag).ToList();
            if (selected.Count == 0)
            {
                MessageBox.Show("请先勾选要清理的项目。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            long bytes = selected.Sum(x => x.Size);
            var confirm = MessageBox.Show(
                string.Format("即将清理 {0} 项, 释放约 {1} 空间。\n此操作不可撤销, 确认继续?", selected.Count, FormatSize(bytes)),
                "确认清理", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (confirm != DialogResult.Yes) return;

            _scanBtn.Enabled = false;
            _cleanBtn.Enabled = false;
            _selAllBtn.Enabled = false;
            _selNoneBtn.Enabled = false;
            // 清理可按字节计算进度: 切回百分比样式
            _junkProgress.Style = ProgressBarStyle.Blocks;
            _junkProgress.Value = 0;
            _junkProgress.Visible = true;
            _junkProgressLbl.Text = "准备清理…";
            _junkProgressLbl.Visible = true;
            _statusLabel.Text = "正在清理…";
            _cleanWorker.RunWorkerAsync(selected);
        }

        // 清理进度回调 (UI 线程): 更新进度条与状态文字
        private void CleanWorker_ProgressChanged(object sender, ProgressChangedEventArgs e)
        {
            var st = e.UserState as CleanProgressState;
            if (st == null) return;
            int pct = Math.Max(_junkProgress.Minimum, Math.Min(_junkProgress.Maximum, st.Percent));
            _junkProgress.Value = pct;
            _junkProgressLbl.Text = st.Text;
            _statusLabel.Text = st.Text;
        }

        private void CleanWorker_DoWork(object sender, DoWorkEventArgs e)
        {
            var selected = (List<JunkItem>)e.Argument;
            long freed = 0; int deleted = 0; int failed = 0; int skippedLocked = 0;

            // 进度按各勾选项扫描到的大小加权, 同一项内按已处理文件字节数递进
            long totalUnits = 0;
            foreach (var ji in selected) totalUnits += Math.Max(1L, ji.Size);
            long done = 0;
            long itemCap = totalUnits;
            string currentName = "";
            int lastPct = -1;
            string lastText = null;

            Action<long> advance = delta =>
            {
                done = Math.Min(itemCap, done + Math.Max(0, delta));
                int pct = totalUnits <= 0 ? 0 : (int)(done * 100 / totalUnits);
                string text = string.Format("正在清理: {0}  ({1}%)", currentName, pct);
                if (pct != lastPct || text != lastText)
                {
                    lastPct = pct;
                    lastText = text;
                    _cleanWorker.ReportProgress(pct, new CleanProgressState { Percent = pct, Text = text });
                }
            };

            foreach (var ji in selected)
            {
                currentName = ji.Name;
                long itemStart = done;
                itemCap = Math.Min(totalUnits, itemStart + Math.Max(1L, ji.Size));
                advance(0);   // 立即显示当前项
                long before = ji.Size;
                if (ji.Kind == CleanKind.RecycleBin)
                {
                    try
                    {
                        int flags = 0x01 | 0x02 | 0x04; // 无确认/无进度/无声
                        Win32.SHEmptyRecycleBin(IntPtr.Zero, null, (uint)flags);
                        freed += before; deleted += ji.FileCount;
                    }
                    catch { failed++; }
                }
                else if (ji.Kind == CleanKind.Files)
                {
                    int del, fail, lock_;
                    DeleteFiles(ji.Path, ji.SearchPattern, out del, out fail, out lock_, advance);
                    deleted += del; failed += fail; skippedLocked += lock_;
                    freed += before; // 估算
                }
                else // Directory: 删除目录内文件, 保留目录本身
                {
                    int del, fail, lock_;
                    CleanDirContents(ji.Path, out del, out fail, out lock_, advance);
                    deleted += del; failed += fail; skippedLocked += lock_;
                    freed += before;
                }
                done = itemCap;   // 该项结束, 进度推进到该项份额
                advance(0);
            }
            e.Result = new { freed, deleted, failed, skippedLocked };
        }

        private static void DeleteFiles(string dir, string pattern, out int deleted, out int failed, out int locked, Action<long> onProgress)
        {
            deleted = failed = locked = 0;
            if (!Directory.Exists(dir)) return;
            string[] files = null;
            try { files = Directory.GetFiles(dir, pattern, SearchOption.TopDirectoryOnly); } catch { }
            if (files == null) return;
            foreach (var f in files)
            {
                long len = 0;
                try { len = new FileInfo(f).Length; } catch { }
                try { File.Delete(f); deleted++; }
                catch (IOException) { locked++; }
                catch (UnauthorizedAccessException) { locked++; }
                catch { failed++; }
                if (onProgress != null) onProgress(len);
            }
        }

        private static void CleanDirContents(string dir, out int deleted, out int failed, out int locked, Action<long> onProgress)
        {
            deleted = failed = locked = 0;
            if (!Directory.Exists(dir)) return;
            var stack = new Stack<string>();
            var subDirs = new List<string>();
            stack.Push(dir);
            while (stack.Count > 0)
            {
                string current = stack.Pop();
                string[] files = null, dirs = null;
                try { files = Directory.GetFiles(current); } catch { }
                if (files != null)
                    foreach (var f in files)
                    {
                        long len = 0;
                        try { len = new FileInfo(f).Length; } catch { }
                        try { File.Delete(f); deleted++; }
                        catch (IOException) { locked++; }
                        catch (UnauthorizedAccessException) { locked++; }
                        catch { failed++; }
                        if (onProgress != null) onProgress(len);
                    }
                try { dirs = Directory.GetDirectories(current); } catch { }
                if (dirs != null)
                {
                    foreach (var d in dirs) stack.Push(d);
                    subDirs.AddRange(dirs);
                }
            }
            // 清空后自底向上删除空子目录 (保留顶层目录本身)
            subDirs.Sort((a, b) => b.Length.CompareTo(a.Length));
            foreach (var d in subDirs)
                try { Directory.Delete(d, false); deleted++; }
                catch { }
        }

        private void CleanWorker_Completed(object sender, RunWorkerCompletedEventArgs e)
        {
            _scanBtn.Enabled = true;
            _cleanBtn.Enabled = true;
            _selAllBtn.Enabled = true;
            _selNoneBtn.Enabled = true;
            _junkProgress.Value = 100;
            _junkProgressLbl.Text = "清理完成 (100%)";
            _junkProgress.Visible = false;
            _junkProgressLbl.Visible = false;
            dynamic r = e.Result;
            _statusLabel.Text = string.Format("清理完成: 释放约 {0}, 删除 {1} 项, 跳过占用 {2}, 失败 {3}。",
                FormatSize((long)r.freed), (int)r.deleted, (int)r.skippedLocked, (int)r.failed);
            MessageBox.Show(
                string.Format("清理完成!\n\n释放空间: 约 {0}\n已删除: {1} 项\n跳过(占用中): {2}\n失败: {3}\n\n正在重新扫描以更新结果…",
                    FormatSize((long)r.freed), (int)r.deleted, (int)r.skippedLocked, (int)r.failed),
                "清理完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            StartScan(); // 重新扫描
        }

        // ===================== 打印服务 =====================

        private void RefreshPrint()
        {
            if (_printWorker.IsBusy) return;
            _refreshPrintBtn.Enabled = false;
            _statusLabel.Text = "正在查询打印任务…";
            UpdateSvcStatusLabel();
            _printWorker.RunWorkerAsync();
        }

        // 定时检查打印任务数量是否变化, 变化则自动刷新
        private void PrintMonitorTimer_Tick(object sender, EventArgs e)
        {
            if (_printWorker.IsBusy) return;   // 正在刷新中, 跳过

            int currentCount;
            try
            {
                using (var searcher = new ManagementObjectSearcher("SELECT Name FROM Win32_PrintJob"))
                    currentCount = searcher.Get().Count;
            }
            catch
            {
                return;   // WMI 查询失败, 静默跳过
            }

            if (_lastPrintJobCount < 0)
            {
                // 首次或切入标签页后, 仅记录不刷新
                _lastPrintJobCount = currentCount;
                return;
            }

            if (currentCount != _lastPrintJobCount)
            {
                _lastPrintJobCount = currentCount;
                _statusLabel.Text = "检测到打印任务变化, 自动刷新…";
                RefreshPrint();
            }
        }

        private void PrintWorker_DoWork(object sender, DoWorkEventArgs e)
        {
            var rows = new List<PrintRow>();
            long total = 0; int count = 0; int jobCount = 0;

            // 先读取 spool 缓存文件, 按编号分组 (.SPL=打印数据, .SHD=任务描述)
            var splFiles = new Dictionary<int, FileInfo>();
            var shdFiles = new Dictionary<int, FileInfo>();
            var unmatchedFiles = new List<FileInfo>();
            if (Directory.Exists(SpoolFolder))
            {
                string[] files = null;
                try { files = Directory.GetFiles(SpoolFolder); } catch { }
                if (files != null)
                {
                    foreach (var f in files)
                    {
                        try
                        {
                            var fi = new FileInfo(f);
                            string ext = fi.Extension.ToUpperInvariant();
                            string baseName = Path.GetFileNameWithoutExtension(f);
                            int num;
                            if (int.TryParse(baseName.Replace("FILE", "").Replace("file", ""), out num))
                            {
                                if (ext == ".SPL") splFiles[num] = fi;
                                else if (ext == ".SHD") shdFiles[num] = fi;
                                else unmatchedFiles.Add(fi);
                            }
                            else
                            {
                                unmatchedFiles.Add(fi);
                            }
                        }
                        catch { }
                    }
                }
            }

            // 1. 查询打印队列中的任务 (WMI Win32_PrintJob), 按时间排序
            var matchedNums = new HashSet<int>();
            var pendingJobs = new List<KeyValuePair<string, PrintRow>>();  // <timeStr, row>
            try
            {
                using (var searcher = new ManagementObjectSearcher("SELECT * FROM Win32_PrintJob"))
                {
                    foreach (ManagementObject mo in searcher.Get())
                    {
                        try
                        {
                            string name = SafeGet(mo, "Name");        // "PrinterName,JobId"
                            string printer = name;
                            int jobId = 0;
                            int comma = name.IndexOf(',');
                            if (comma >= 0)
                            {
                                printer = name.Substring(0, comma);
                                int.TryParse(name.Substring(comma + 1), out jobId);
                            }
                            string document = SafeGet(mo, "Document");
                            string owner = SafeGet(mo, "Owner");
                            string status = SafeGet(mo, "JobStatus");
                            if (string.IsNullOrEmpty(status)) status = SafeGet(mo, "Status");
                            string pages = "";
                            try { pages = Convert.ToUInt32(mo["TotalPages"]).ToString(); } catch { }
                            string sizeStr = "";
                            long jobSize = 0;
                            try { jobSize = (long)Convert.ToUInt64(mo["Size"]); sizeStr = FormatSize(jobSize); } catch { }
                            string timeStr = "";
                            DateTime jobTime = DateTime.MinValue;
                            try
                            {
                                string ts = mo["TimeSubmitted"] as string;
                                if (!string.IsNullOrEmpty(ts))
                                {
                                    int y = int.Parse(ts.Substring(0, 4));
                                    int mo2 = int.Parse(ts.Substring(4, 2));
                                    int d = int.Parse(ts.Substring(6, 2));
                                    int h = int.Parse(ts.Substring(8, 2));
                                    int mi = int.Parse(ts.Substring(10, 2));
                                    int s = int.Parse(ts.Substring(12, 2));
                                    jobTime = new DateTime(y, mo2, d, h, mi, s);
                                    timeStr = jobTime.ToString("yyyy-MM-dd HH:mm:ss");
                                }
                            }
                            catch { }

                            // 匹配 spool 文件
                            string splInfo = "";
                            string shdInfo = "";
                            if (jobId > 0)
                            {
                                if (splFiles.ContainsKey(jobId))
                                {
                                    var sf = splFiles[jobId];
                                    splInfo = sf.Name + " (" + FormatSize(sf.Length) + ")";
                                    matchedNums.Add(jobId);
                                    total += sf.Length;
                                }
                                if (shdFiles.ContainsKey(jobId))
                                {
                                    var hf = shdFiles[jobId];
                                    shdInfo = hf.Name + " (" + FormatSize(hf.Length) + ")";
                                    matchedNums.Add(jobId);
                                    total += hf.Length;
                                }
                            }

                            pendingJobs.Add(new KeyValuePair<string, PrintRow>(
                                jobTime.ToString("yyyyMMddHHmmss"),
                                new PrintRow {
                                    Cols = new[] { "打印任务", printer, document, owner, pages, status, sizeStr, splInfo, shdInfo, timeStr, "" },
                                    JobName = name
                                }));
                            total += jobSize; count++; jobCount++;
                        }
                        catch { }
                        finally { mo.Dispose(); }
                    }
                }
            }
            catch { }

            // 按时间升序排列后加入行
            foreach (var kv in pendingJobs.OrderBy(x => x.Key))
                rows.Add(kv.Value);

            // 2. 未匹配的缓存文件合并为一行汇总显示
            long unmatchedSplSize = 0, unmatchedShdSize = 0, unmatchedOtherSize = 0;
            int unmatchedSplCount = 0, unmatchedShdCount = 0, unmatchedOtherCount = 0;
            string latestUnmatchedTime = "";

            foreach (var fi in unmatchedFiles)
            {
                string ext = fi.Extension.ToUpperInvariant();
                if (ext == ".SPL") { unmatchedSplSize += fi.Length; unmatchedSplCount++; }
                else if (ext == ".SHD") { unmatchedShdSize += fi.Length; unmatchedShdCount++; }
                else { unmatchedOtherSize += fi.Length; unmatchedOtherCount++; }
                string t = fi.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss");
                if (string.Compare(t, latestUnmatchedTime, StringComparison.Ordinal) > 0) latestUnmatchedTime = t;
                total += fi.Length; count++;
            }
            foreach (var kv in splFiles)
            {
                if (matchedNums.Contains(kv.Key)) continue;
                unmatchedSplSize += kv.Value.Length; unmatchedSplCount++;
                string t = kv.Value.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss");
                if (string.Compare(t, latestUnmatchedTime, StringComparison.Ordinal) > 0) latestUnmatchedTime = t;
                total += kv.Value.Length; count++;
            }
            foreach (var kv in shdFiles)
            {
                if (matchedNums.Contains(kv.Key)) continue;
                unmatchedShdSize += kv.Value.Length; unmatchedShdCount++;
                string t = kv.Value.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss");
                if (string.Compare(t, latestUnmatchedTime, StringComparison.Ordinal) > 0) latestUnmatchedTime = t;
                total += kv.Value.Length; count++;
            }

            e.Result = new object[] { rows, total, count, jobCount };
        }

        private void PrintWorker_Completed(object sender, RunWorkerCompletedEventArgs e)
        {
            _refreshPrintBtn.Enabled = true;
            var result = (object[])e.Result;
            var rows = (List<PrintRow>)result[0];
            long total = (long)result[1];
            int n = (int)result[2];
            int jobCount = (int)result[3];
            string sizeStr = FormatSize(total);
            int cacheCount = n - jobCount;
            _lastPrintJobCount = jobCount;   // 同步监控计数, 避免刷新后立即触发再次刷新

            _printList.BeginUpdate();
            _printList.Items.Clear();
            foreach (var pr in rows)
            {
                var lvi = new ListViewItem(pr.Cols);
                lvi.Tag = pr.JobName;   // null for cache files
                _printList.Items.Add(lvi);
            }
            _printList.EndUpdate();

            _printTotal.Text = string.Format("打印任务 {0} 个 | 缓存文件 {1} 个, 共 {2}", jobCount, cacheCount, sizeStr);
            _cleanPrintBtn.Enabled = n > 0;
            _statusLabel.Text = string.Format("打印任务: {0} 个, 缓存文件: {1} 个, 共 {2}。", jobCount, cacheCount, sizeStr);
        }

        private void UpdateSvcStatusLabel()
        {
            try
            {
                using (var sc = new ServiceController("Spooler"))
                {
                    var st = sc.Status;
                    _svcStatusLbl.Text = StatusText(st);
                    _svcStatusLbl.ForeColor = st == ServiceControllerStatus.Running ? Color.Green : Color.FromArgb(200, 120, 0);
                    _stopSvcBtn.Enabled = st == ServiceControllerStatus.Running;
                    _startSvcBtn.Enabled = st == ServiceControllerStatus.Stopped;
                    _restartSvcBtn.Enabled = true;
                }
            }
            catch
            {
                _svcStatusLbl.Text = "无法查询";
                _svcStatusLbl.ForeColor = Color.Red;
            }
        }

        private static string StatusText(ServiceControllerStatus st)
        {
            switch (st)
            {
                case ServiceControllerStatus.Running: return "● 运行中";
                case ServiceControllerStatus.Stopped: return "○ 已停止";
                case ServiceControllerStatus.StartPending: return "◐ 启动中";
                case ServiceControllerStatus.StopPending: return "◑ 停止中";
                case ServiceControllerStatus.Paused: return "⏸ 已暂停";
                default: return st.ToString();
            }
        }

        private void SetSpooler(bool start)
        {
            try
            {
                using (var sc = new ServiceController("Spooler"))
                {
                    if (start)
                    {
                        if (sc.Status == ServiceControllerStatus.Stopped)
                        {
                            sc.Start();
                            sc.WaitForStatus(ServiceControllerStatus.Running, TimeSpan.FromSeconds(20));
                        }
                    }
                    else
                    {
                        if (sc.Status == ServiceControllerStatus.Running)
                        {
                            sc.Stop();
                            sc.WaitForStatus(ServiceControllerStatus.Stopped, TimeSpan.FromSeconds(20));
                        }
                    }
                }
                _statusLabel.Text = start ? "打印服务已启动。" : "打印服务已停止。";
            }
            catch (Exception ex)
            {
                MessageBox.Show("操作失败: " + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            UpdateSvcStatusLabel();
            RefreshPrint();
        }

        private void RestartSpooler()
        {
            try
            {
                _statusLabel.Text = "正在重启打印服务…";
                Application.DoEvents();
                using (var sc = new ServiceController("Spooler"))
                {
                    if (sc.Status == ServiceControllerStatus.Running)
                    {
                        sc.Stop();
                        sc.WaitForStatus(ServiceControllerStatus.Stopped, TimeSpan.FromSeconds(25));
                    }
                    Thread.Sleep(500);
                    sc.Start();
                    sc.WaitForStatus(ServiceControllerStatus.Running, TimeSpan.FromSeconds(25));
                }
                _statusLabel.Text = "打印服务已重启。";
            }
            catch (Exception ex)
            {
                MessageBox.Show("重启失败: " + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            UpdateSvcStatusLabel();
            RefreshPrint();
        }

        private void CleanPrintCache()
        {
            var confirm = MessageBox.Show(
                "将执行: 停止打印服务 → 删除打印缓存文件(.SPL/.SHD) → 重新启动服务。\n\n这会清除所有排队中的打印任务, 确认继续?",
                "确认清理打印缓存", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (confirm != DialogResult.Yes) return;

            _statusLabel.Text = "正在清理打印缓存…";
            Application.DoEvents();
            int deleted = 0, locked = 0; long freed = 0;
            try
            {
                // 1. 停止服务
                using (var sc = new ServiceController("Spooler"))
                {
                    if (sc.Status == ServiceControllerStatus.Running)
                    {
                        sc.Stop();
                        sc.WaitForStatus(ServiceControllerStatus.Stopped, TimeSpan.FromSeconds(25));
                    }
                }
                Thread.Sleep(500);
                // 2. 删除缓存文件
                if (Directory.Exists(SpoolFolder))
                {
                    string[] files = null;
                    try { files = Directory.GetFiles(SpoolFolder); } catch { }
                    if (files != null)
                    {
                        foreach (var f in files)
                        {
                            try
                            {
                                var fi = new FileInfo(f);
                                freed += fi.Length;
                                File.Delete(f);
                                deleted++;
                            }
                            catch (IOException) { locked++; }
                            catch (UnauthorizedAccessException) { locked++; }
                            catch { }
                        }
                    }
                }
                // 3. 启动服务
                using (var sc = new ServiceController("Spooler"))
                {
                    if (sc.Status == ServiceControllerStatus.Stopped)
                    {
                        sc.Start();
                        sc.WaitForStatus(ServiceControllerStatus.Running, TimeSpan.FromSeconds(25));
                    }
                }
                _statusLabel.Text = string.Format("打印缓存已清理: 删除 {0} 个, 释放 {1}, 跳过 {2}。", deleted, FormatSize(freed), locked);
                MessageBox.Show(string.Format("清理完成!\n\n删除缓存文件: {0}\n释放空间: {1}\n跳过(占用): {2}\n打印服务已重新启动。",
                    deleted, FormatSize(freed), locked), "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("清理过程出错: " + ex.Message + "\n\n请手动检查打印服务状态。", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            UpdateSvcStatusLabel();
            RefreshPrint();
        }

        // 右键取消单个打印任务
        private void CancelSelectedPrintJob()
        {
            if (_printList.SelectedItems.Count == 0)
            {
                MessageBox.Show("请先选中一个打印任务。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var lvi = _printList.SelectedItems[0];
            string jobName = lvi.Tag as string;
            if (string.IsNullOrEmpty(jobName))
            {
                MessageBox.Show("该项不是打印任务, 无法取消。\n只有打印队列中的任务才能取消。", "无法操作",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // jobName 格式: "PrinterName,JobId"
            string printer = jobName;
            string jobId = "";
            int comma = jobName.IndexOf(',');
            if (comma >= 0)
            {
                printer = jobName.Substring(0, comma);
                jobId = jobName.Substring(comma + 1);
            }
            string docName = lvi.SubItems.Count > 2 ? lvi.SubItems[2].Text : "";

            if (MessageBox.Show(
                string.Format("确认取消此打印任务?\n\n打印机: {0}\n任务ID: {1}\n文档: {2}", printer, jobId, docName),
                "确认取消", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                return;

            _statusLabel.Text = "正在取消打印任务…";
            bool ok = false;
            try
            {
                // 遍历所有打印任务, 按 Name 匹配后删除 (避免 WQL 中反斜杠/逗号导致查询无效)
                using (var searcher = new ManagementObjectSearcher("SELECT * FROM Win32_PrintJob"))
                {
                    foreach (ManagementObject mo in searcher.Get())
                    {
                        try
                        {
                            string curName = SafeGet(mo, "Name");
                            if (string.Equals(curName, jobName, StringComparison.OrdinalIgnoreCase))
                            {
                                mo.Delete();
                                ok = true;
                                break;
                            }
                        }
                        catch { }
                        finally { mo.Dispose(); }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("取消打印任务失败: " + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            // 先刷新列表 (异步), 再弹提示
            RefreshPrint();

            if (ok)
            {
                _statusLabel.Text = "已取消打印任务: " + docName;
                MessageBox.Show("打印任务已取消。", "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                _statusLabel.Text = "取消打印任务失败。";
                MessageBox.Show("取消失败, 该任务可能已完成或正在打印中。", "取消失败",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // 一键取消所有打印机的打印任务
        private void CancelAllPrintJobs()
        {
            // 先统计当前任务数
            int total = 0;
            try
            {
                using (var searcher = new ManagementObjectSearcher("SELECT * FROM Win32_PrintJob"))
                    total = searcher.Get().Count;
            }
            catch { }

            if (total == 0)
            {
                MessageBox.Show("当前没有打印任务。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (MessageBox.Show(string.Format("确认取消所有打印任务?  共 {0} 个任务将被取消。\n此操作不可恢复。", total),
                "确认取消", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                return;

            _statusLabel.Text = "正在取消所有打印任务…";
            _cancelJobsBtn.Enabled = false;
            int cancelled = 0, failed = 0;

            try
            {
                using (var searcher = new ManagementObjectSearcher("SELECT * FROM Win32_PrintJob"))
                {
                    foreach (ManagementObject mo in searcher.Get())
                    {
                        try
                        {
                            mo.Delete();
                            cancelled++;
                        }
                        catch { failed++; }
                        finally { mo.Dispose(); }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("取消打印任务时出错: " + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            _cancelJobsBtn.Enabled = true;
            _statusLabel.Text = string.Format("已取消 {0} 个打印任务{1}。", cancelled, failed > 0 ? string.Format(", 失败 {0} 个", failed) : "");

            // 先刷新列表 (异步), 再弹提示
            RefreshPrint();

            if (failed == 0)
                MessageBox.Show(string.Format("成功取消 {0} 个打印任务。", cancelled), "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            else
                MessageBox.Show(string.Format("取消 {0} 个, 失败 {1} 个。\n失败的可能是正在打印中的任务。", cancelled, failed),
                    "部分完成", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        // ===================== 进程管理 =====================

        private void RefreshProcesses()
        {
            if (_procWorker.IsBusy) return;
            _refreshProcBtn.Enabled = false;
            _killProcBtn.Enabled = false;
            _statusLabel.Text = "正在采样进程信息…";
            _procList.Items.Clear();
            _procList.Items.Add(new ListViewItem("采样中, 请稍候…"));
            _procWorker.RunWorkerAsync();
        }

        private void ProcWorker_DoWork(object sender, DoWorkEventArgs e)
        {
            var result = new List<ProcInfo>();
            // 第一次采样
            var procs1 = Process.GetProcesses();
            var cpu1 = new Dictionary<int, TimeSpan>();
            foreach (var p in procs1)
            {
                try { cpu1[p.Id] = p.TotalProcessorTime; }
                catch { }
            }
            long startTicks = Stopwatch.GetTimestamp();
            Thread.Sleep(500);
            long elapsedTicks = Stopwatch.GetTimestamp() - startTicks;
            double elapsedSec = elapsedTicks / (double)Stopwatch.Frequency;
            int cpuCount = Environment.ProcessorCount;
            if (cpuCount < 1) cpuCount = 1;

            // 第二次采样并计算
            var procs2 = Process.GetProcesses();
            foreach (var p in procs2)
            {
                var info = new ProcInfo { Pid = p.Id, Name = p.ProcessName };
                try { info.MemoryBytes = p.WorkingSet64; } catch { }
                try { info.Description = p.MainModule.FileVersionInfo.FileDescription; } catch { }
                try { info.Company = p.MainModule.FileVersionInfo.CompanyName; } catch { }
                try { info.Path = p.MainModule.FileName; } catch { }
                try
                {
                    TimeSpan t2 = p.TotalProcessorTime;
                    if (cpu1.ContainsKey(p.Id))
                    {
                        double delta = (t2 - cpu1[p.Id]).TotalSeconds;
                        info.CpuPercent = (delta / (elapsedSec * cpuCount)) * 100.0;
                        if (info.CpuPercent < 0) info.CpuPercent = 0;
                    }
                }
                catch { }
                result.Add(info);
            }
            // 按内存降序
            result.Sort((a, b) => b.MemoryBytes.CompareTo(a.MemoryBytes));
            e.Result = result;
        }

        private void ProcWorker_Completed(object sender, RunWorkerCompletedEventArgs e)
        {
            _refreshProcBtn.Enabled = true;
            _killProcBtn.Enabled = true;
            _procAll = (List<ProcInfo>)e.Result;
            long totalMem = _procAll.Sum(p => p.MemoryBytes);
            _procTotal.Text = string.Format("共 {0} 个进程, 总内存 {1}", _procAll.Count, FormatSize(totalMem));
            _statusLabel.Text = string.Format("进程列表已刷新, 共 {0} 个。", _procAll.Count);
            ApplyProcFilter();
        }

        // 构建单个进程列表项
        private ListViewItem BuildProcItem(ProcInfo pi)
        {
            string iconKey = GetProcessIconKey(pi.Path);
            var item = new ListViewItem(pi.Name) { Tag = pi, ImageKey = iconKey };
            item.SubItems.Add(pi.Pid.ToString());
            item.SubItems.Add(pi.CpuPercent.ToString("0.0"));
            item.SubItems.Add(FormatSize(pi.MemoryBytes));
            item.SubItems.Add(string.IsNullOrEmpty(pi.Company) ? pi.Description : pi.Company);
            item.SubItems.Add(string.IsNullOrEmpty(pi.Path) ? "(无权限/系统进程)" : pi.Path);
            if (pi.CpuPercent >= 10) item.ForeColor = Color.FromArgb(200, 80, 0);
            return item;
        }

        // 右键菜单: 在资源管理器中打开文件所在位置并选中
        private void OpenProcessLocation()
        {
            if (_procList.SelectedItems.Count == 0)
            {
                MessageBox.Show("请先选中一个进程。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var pi = _procList.SelectedItems[0].Tag as ProcInfo;
            if (pi == null) return;
            if (string.IsNullOrEmpty(pi.Path) || !File.Exists(pi.Path))
            {
                MessageBox.Show("无法获取该进程的可执行文件路径 (可能是系统进程或权限不足)。", "无法打开",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            try
            {
                // 用 explorer /select 打开资源管理器并选中文件
                Process.Start("explorer.exe", "/select,\"" + pi.Path + "\"");
                _statusLabel.Text = "已打开文件位置: " + pi.Path;
            }
            catch (Exception ex)
            {
                MessageBox.Show("打开失败: " + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ApplyProcFilter()
        {
            string f = (_procFilter.Text ?? "").Trim().ToLowerInvariant();
            _procList.BeginUpdate();
            _procList.Items.Clear();
            if (string.IsNullOrEmpty(f))
            {
                foreach (var pi in _procAll)
                    _procList.Items.Add(BuildProcItem(pi));
            }
            else
            {
                foreach (var pi in _procAll)
                {
                    if (pi.Name.ToLowerInvariant().Contains(f)
                        || (pi.Path ?? "").ToLowerInvariant().Contains(f)
                        || pi.Pid.ToString() == f)
                    {
                        _procList.Items.Add(BuildProcItem(pi));
                    }
                }
            }
            _procList.EndUpdate();
            _procTotal.Text = string.Format("显示 {0} / 共 {1} 个进程", _procList.Items.Count, _procAll.Count);
            if (_procSortColumn >= 0) SortProcList();
        }

        private void SortProcList()
        {
            if (_procSortColumn < 0 || _procList.Items.Count == 0) return;
            int col = _procSortColumn;
            bool desc = _procSortDesc;
            var items = new List<ListViewItem>(_procList.Items.Cast<ListViewItem>());

            items.Sort((a, b) =>
            {
                var pa = a.Tag as ProcInfo;
                var pb = b.Tag as ProcInfo;
                int result;
                if (pa != null && pb != null)
                {
                    switch (col)
                    {
                        case 0: result = string.Compare(pa.Name, pb.Name, StringComparison.OrdinalIgnoreCase); break;
                        case 1: result = pa.Pid.CompareTo(pb.Pid); break;
                        case 2: result = pa.CpuPercent.CompareTo(pb.CpuPercent); break;
                        case 3: result = pa.MemoryBytes.CompareTo(pb.MemoryBytes); break;
                        case 4: result = string.Compare(
                            string.IsNullOrEmpty(pa.Company) ? pa.Description : pa.Company,
                            string.IsNullOrEmpty(pb.Company) ? pb.Description : pb.Company,
                            StringComparison.OrdinalIgnoreCase); break;
                        case 5: result = string.Compare(pa.Path ?? "", pb.Path ?? "", StringComparison.OrdinalIgnoreCase); break;
                        default: result = 0; break;
                    }
                }
                else
                {
                    result = string.Compare(a.SubItems.Count > col ? a.SubItems[col].Text : "",
                        b.SubItems.Count > col ? b.SubItems[col].Text : "",
                        StringComparison.OrdinalIgnoreCase);
                }
                return desc ? -result : result;
            });

            _procList.BeginUpdate();
            _procList.Items.Clear();
            foreach (var item in items)
                _procList.Items.Add(item);
            _procList.EndUpdate();
        }

        private string GetProcessIconKey(string exePath)
        {
            if (string.IsNullOrEmpty(exePath) || !File.Exists(exePath))
                return "default";

            string key = exePath.ToLowerInvariant();
            if (_procIconKeys.ContainsKey(key))
                return _procIconKeys[key];

            try
            {
                using (Icon icon = Icon.ExtractAssociatedIcon(exePath))
                {
                    if (icon != null)
                    {
                        _procImageList.Images.Add(key, icon.ToBitmap());
                        _procIconKeys[key] = key;
                        return key;
                    }
                }
            }
            catch { }

            _procIconKeys[key] = "default";
            return "default";
        }

        private void KillSelectedProcess()
        {
            if (_procList.SelectedItems.Count == 0)
            {
                MessageBox.Show("请先选中要结束的进程。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var sel = _procList.SelectedItems.Cast<ListViewItem>().ToList();
            var confirm = MessageBox.Show(
                string.Format("确认结束 {0} 个进程?\n强制结束可能导致未保存的数据丢失。", sel.Count),
                "确认结束进程", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (confirm != DialogResult.Yes) return;

            int ok = 0, fail = 0;
            foreach (var it in sel)
            {
                var pi = it.Tag as ProcInfo;
                if (pi == null) continue;
                try
                {
                    var p = Process.GetProcessById(pi.Pid);
                    p.Kill();
                    p.WaitForExit(3000);
                    ok++;
                    it.BackColor = Color.FromArgb(230, 255, 230);
                    it.ForeColor = Color.Gray;
                }
                catch (Exception ex)
                {
                    fail++;
                    it.SubItems[0].Text = it.SubItems[0].Text + "(失败)";
                    it.BackColor = Color.FromArgb(255, 230, 230);
                }
            }
            _statusLabel.Text = string.Format("结束 {0} 个进程, 失败 {1} 个。", ok, fail);
            MessageBox.Show(string.Format("已结束 {0} 个, 失败 {1} 个。\n(系统关键进程或权限不足时无法结束)", ok, fail),
                "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            RefreshProcesses();
        }

        // ===================== 软件卸载 =====================

        private void RefreshApps()
        {
            if (_appWorker.IsBusy) return;
            _refreshAppBtn.Enabled = false;
            _uninstallBtn.Enabled = false;
            _statusLabel.Text = "正在读取已安装软件…";
            _appList.Items.Clear();
            _appList.Items.Add(new ListViewItem("读取中, 请稍候…"));
            _appWorker.RunWorkerAsync();
        }

        private void AppWorker_DoWork(object sender, DoWorkEventArgs e)
        {
            var apps = new List<AppInfo>();
            string[][] roots = new[] {
                new[] { @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall", "HKLM64" },
                new[] { @"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall", "HKLM32" },
                new[] { @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall", "HKCU" }
            };
            foreach (var root in roots)
            {
                RegistryKey baseKey = root[1] == "HKCU" ? Registry.CurrentUser : Registry.LocalMachine;
                RegistryKey un;
                try { un = baseKey.OpenSubKey(root[0]); } catch { continue; }
                if (un == null) continue;
                foreach (var subName in un.GetSubKeyNames())
                {
                    RegistryKey sk;
                    try { sk = un.OpenSubKey(subName); } catch { continue; }
                    if (sk == null) continue;
                    try
                    {
                        string name = (sk.GetValue("DisplayName") as string) ?? "";
                        if (string.IsNullOrWhiteSpace(name)) continue;
                        string sysComp = (sk.GetValue("SystemComponent") as string);
                        if (sysComp == "1") continue; // 跳过系统组件
                        var ai = new AppInfo
                        {
                            Name = name,
                            Version = (sk.GetValue("DisplayVersion") as string) ?? "",
                            Publisher = (sk.GetValue("Publisher") as string) ?? "",
                            UninstallString = (sk.GetValue("UninstallString") as string) ?? (sk.GetValue("QuietUninstallString") as string) ?? "",
                            RegKey = sk.Name,
                            DisplayIcon = (sk.GetValue("DisplayIcon") as string) ?? "",
                            InstallLocation = (sk.GetValue("InstallLocation") as string) ?? ""
                        };
                        object sizeObj = sk.GetValue("EstimatedSize");
                        if (sizeObj != null)
                        {
                            int kb;
                            if (int.TryParse(sizeObj.ToString(), out kb) && kb > 0)
                                ai.Size = FormatSize((long)kb * 1024);
                        }
                        string idate = (sk.GetValue("InstallDate") as string) ?? "";
                        if (idate.Length == 8)
                            ai.InstallDate = idate.Substring(0, 4) + "-" + idate.Substring(4, 2) + "-" + idate.Substring(6, 2);
                        else
                            ai.InstallDate = idate;
                        apps.Add(ai);
                    }
                    finally { sk.Close(); }
                }
                un.Close();
            }
            // 去重(按名称+版本) 并排序
            var distinct = apps.GroupBy(a => a.Name + "|" + a.Version)
                               .Select(g => g.First())
                               .OrderBy(a => a.Name, StringComparer.OrdinalIgnoreCase)
                               .ToList();
            e.Result = distinct;
        }

        private void AppWorker_Completed(object sender, RunWorkerCompletedEventArgs e)
        {
            _refreshAppBtn.Enabled = true;
            _uninstallBtn.Enabled = true;
            _apps = (List<AppInfo>)e.Result;
            _appImageList.Images.Clear();
            _appIconKeys.Clear();
            // 预置一个默认图标 (索引0)
            try
            {
                _appImageList.Images.Add("default",
                    SystemIcons.Application.ToBitmap().GetHicon() != IntPtr.Zero
                        ? Icon.FromHandle(SystemIcons.Application.ToBitmap().GetHicon())
                        : SystemIcons.Application);
            }
            catch { _appImageList.Images.Add("default", SystemIcons.Application); }

            _appList.BeginUpdate();
            _appList.Items.Clear();
            foreach (var ai in _apps)
                _appList.Items.Add(BuildAppItem(ai));
            _appList.EndUpdate();
            _appTotal.Text = string.Format("共 {0} 个软件", _apps.Count);
            _statusLabel.Text = string.Format("已列出 {0} 个已安装软件。", _apps.Count);
            ApplyAppFilter();
        }

        // 构建单个软件列表项
        private ListViewItem BuildAppItem(AppInfo ai)
        {
            string iconKey = GetAppIconKey(ai);
            var item = new ListViewItem(ai.Name, iconKey) { Tag = ai };
            item.SubItems.Add(ai.Version);
            item.SubItems.Add(ai.Publisher);
            item.SubItems.Add(ai.Size);
            item.SubItems.Add(ai.InstallDate);
            if (string.IsNullOrEmpty(ai.UninstallString))
            {
                item.ForeColor = Color.Gray;
                item.SubItems.Add("(无卸载入口)");
            }
            return item;
        }

        /// <summary>
        /// 从软件的 DisplayIcon / InstallLocation 提取图标, 缓存到 ImageList。
        /// </summary>
        private string GetAppIconKey(AppInfo ai)
        {
            string cacheKey = ai.DisplayIcon ?? "";
            if (string.IsNullOrEmpty(cacheKey))
                cacheKey = ai.InstallLocation ?? "";
            if (string.IsNullOrEmpty(cacheKey))
                return "default";

            if (_appIconKeys.ContainsKey(cacheKey))
                return _appIconKeys[cacheKey];

            string key = "app_" + _appIconKeys.Count;
            try
            {
                Icon icon = ExtractAppIcon(ai);
                if (icon != null)
                {
                    _appImageList.Images.Add(key, icon);
                    _appIconKeys[cacheKey] = key;
                    return key;
                }
            }
            catch { }
            _appIconKeys[cacheKey] = "default";
            return "default";
        }

        /// <summary>
        /// 解析 DisplayIcon 字段并提取图标。格式可能为 "C:\path\app.exe,0" 或 "C:\path\app.ico"。
        /// 若无 DisplayIcon, 尝试从 InstallLocation 中查找 exe。
        /// </summary>
        private static Icon ExtractAppIcon(AppInfo ai)
        {
            string iconPath = ai.DisplayIcon;
            if (string.IsNullOrWhiteSpace(iconPath))
            {
                // 尝试从 InstallLocation 找 exe
                string loc = ai.InstallLocation;
                if (!string.IsNullOrWhiteSpace(loc) && Directory.Exists(loc))
                {
                    var exes = Directory.GetFiles(loc, "*.exe");
                    if (exes.Length > 0) iconPath = exes[0];
                }
            }
            if (string.IsNullOrWhiteSpace(iconPath)) return null;

            // 解析 "path,index" 格式
            string filePath = iconPath.Trim();
            int comma = filePath.LastIndexOf(',');
            int iconIndex = 0;
            if (comma > 0)
            {
                string idxStr = filePath.Substring(comma + 1).Trim();
                int.TryParse(idxStr, out iconIndex);
                filePath = filePath.Substring(0, comma).Trim();
            }
            // 去除首尾引号
            filePath = filePath.Trim('"', ' ');
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath)) return null;

            string ext = Path.GetExtension(filePath).ToLowerInvariant();
            if (ext == ".ico")
            {
                return new Icon(filePath, 16, 16);
            }
            if (ext == ".exe" || ext == ".dll")
            {
                // 用 ExtractAssociatedIcon 提取 (兼容 .NET 4)
                return Icon.ExtractAssociatedIcon(filePath);
            }
            return null;
        }

        private void ApplyAppFilter()
        {
            string f = (_appFilter.Text ?? "").Trim().ToLowerInvariant();
            _appList.BeginUpdate();
            _appList.Items.Clear();
            if (string.IsNullOrEmpty(f))
            {
                foreach (var ai in _apps)
                    _appList.Items.Add(BuildAppItem(ai));
            }
            else
            {
                foreach (var ai in _apps)
                {
                    if ((ai.Name ?? "").ToLowerInvariant().Contains(f)
                        || (ai.Publisher ?? "").ToLowerInvariant().Contains(f)
                        || (ai.Version ?? "").ToLowerInvariant().Contains(f))
                    {
                        _appList.Items.Add(BuildAppItem(ai));
                    }
                }
            }
            _appList.EndUpdate();
            _appTotal.Text = string.Format("显示 {0} / 共 {1} 个软件", _appList.Items.Count, _apps.Count);
        }

        private void UninstallSelected()
        {
            if (_appList.SelectedItems.Count == 0)
            {
                MessageBox.Show("请先选中要卸载的软件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var ai = _appList.SelectedItems[0].Tag as AppInfo;
            if (ai == null) return;
            if (string.IsNullOrEmpty(ai.UninstallString))
            {
                MessageBox.Show("该项没有可用的卸载入口。", "无法卸载", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            var confirm = MessageBox.Show(
                string.Format("确认卸载「{0}」?\n将调用该软件自带的卸载程序, 请按提示完成。", ai.Name),
                "确认卸载", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (confirm != DialogResult.Yes) return;

            string us = ai.UninstallString.Trim();
            try
            {
                bool started = false;

                // 方法1: 以引号开头 - 提取引号内路径 + 剩余参数
                if (us.StartsWith("\""))
                {
                    int end = us.IndexOf('"', 1);
                    if (end > 0)
                    {
                        string exe = us.Substring(1, end - 1);
                        string args = end + 1 < us.Length ? us.Substring(end + 1).TrimStart() : "";
                        Process.Start(new ProcessStartInfo { FileName = exe, Arguments = args, UseShellExecute = true });
                        started = true;
                    }
                }

                // 方法2: MsiExec / rundll32 等系统命令 (按第一个空格拆分)
                if (!started)
                {
                    string lower = us.ToLowerInvariant();
                    if (lower.StartsWith("msiexec") || lower.StartsWith("rundll32") || lower.StartsWith("regsvr32"))
                    {
                        int sp = us.IndexOf(' ');
                        if (sp > 0)
                        {
                            Process.Start(new ProcessStartInfo
                            {
                                FileName = us.Substring(0, sp),
                                Arguments = us.Substring(sp + 1).TrimStart(),
                                UseShellExecute = true
                            });
                        }
                        else
                        {
                            Process.Start(new ProcessStartInfo { FileName = us, UseShellExecute = true });
                        }
                        started = true;
                    }
                }

                // 方法3: 逐个空格尝试, 找到存在的可执行文件路径
                if (!started)
                {
                    for (int i = 0; i < us.Length; i++)
                    {
                        if (us[i] == ' ')
                        {
                            string candidate = us.Substring(0, i);
                            if (File.Exists(candidate))
                            {
                                string args = i + 1 < us.Length ? us.Substring(i + 1).TrimStart() : "";
                                Process.Start(new ProcessStartInfo
                                {
                                    FileName = candidate,
                                    Arguments = args,
                                    UseShellExecute = true
                                });
                                started = true;
                                break;
                            }
                        }
                    }
                }

                // 方法4: 无空格或以上都失败, 直接启动整串
                if (!started)
                {
                    Process.Start(new ProcessStartInfo { FileName = us, UseShellExecute = true });
                }

                _statusLabel.Text = "已启动卸载程序: " + ai.Name;
            }
            catch (Exception)
            {
                // 最终回退: cmd /c 执行原始字符串
                try
                {
                    Process.Start(new ProcessStartInfo("cmd.exe", "/c " + us) { UseShellExecute = true, CreateNoWindow = true });
                    _statusLabel.Text = "已启动卸载程序(回退方式): " + ai.Name;
                }
                catch (Exception ex2)
                {
                    MessageBox.Show("启动卸载程序失败:\n" + ex2.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private static void SplitUninstallString(string s, out string fileName, out string arguments)
        {
            s = s.Trim();
            fileName = s; arguments = "";
            if (s.Length == 0) return;
            // 引号包裹的路径
            if (s[0] == '"')
            {
                int end = s.IndexOf('"', 1);
                if (end > 0)
                {
                    fileName = s.Substring(1, end - 1);
                    if (end + 1 < s.Length) arguments = s.Substring(end + 1).TrimStart();
                    return;
                }
            }
            // 逐个空格尝试, 找到存在的可执行文件
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] == ' ')
                {
                    string candidate = s.Substring(0, i);
                    if (File.Exists(candidate))
                    {
                        fileName = candidate;
                        arguments = s.Substring(i + 1).TrimStart();
                        return;
                    }
                }
            }
            // 回退: 按第一个空格拆分
            int space = s.IndexOf(' ');
            if (space > 0)
            {
                fileName = s.Substring(0, space);
                arguments = s.Substring(space + 1).TrimStart();
            }
        }

        private void OpenRegSelected()
        {
            if (_appList.SelectedItems.Count == 0)
            {
                MessageBox.Show("请先选中一个软件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var ai = _appList.SelectedItems[0].Tag as AppInfo;
            if (ai == null || string.IsNullOrEmpty(ai.RegKey)) return;
            try
            {
                // 用 regedit 打开到对应项 (regedit 需要先定位到该项, 通过 /v 不支持跳转,
                // 这里仅启动 regedit 并提示完整路径)
                Clipboard.SetText(ai.RegKey);
                Process.Start("regedit.exe");
                _statusLabel.Text = "已打开注册表编辑器, 路径已复制到剪贴板: " + ai.RegKey;
                MessageBox.Show("已打开注册表编辑器。\n注册表路径已复制到剪贴板:\n" + ai.RegKey +
                    "\n\n可在 regedit 中按 Ctrl+F 粘贴查找, 或手动定位。", "注册表", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("打开注册表失败: " + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // 打开选中软件的安装目录
        private void OpenAppLocation()
        {
            if (_appList.SelectedItems.Count == 0)
            {
                MessageBox.Show("请先选中一个软件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var ai = _appList.SelectedItems[0].Tag as AppInfo;
            if (ai == null) return;

            // 优先使用 InstallLocation; 若为空则尝试从 UninstallString / DisplayIcon 中提取路径
            string loc = ai.InstallLocation;
            if (string.IsNullOrEmpty(loc) || !Directory.Exists(loc))
            {
                // 从 UninstallString 中提取目录
                if (!string.IsNullOrEmpty(ai.UninstallString))
                {
                    string fn, args;
                    SplitUninstallString(ai.UninstallString, out fn, out args);
                    if (!string.IsNullOrEmpty(fn) && File.Exists(fn))
                    {
                        loc = Path.GetDirectoryName(fn);
                    }
                }
            }
            if (string.IsNullOrEmpty(loc) || !Directory.Exists(loc))
            {
                // 从 DisplayIcon 中提取目录
                if (!string.IsNullOrEmpty(ai.DisplayIcon))
                {
                    string iconPath = ai.DisplayIcon;
                    int comma = iconPath.LastIndexOf(',');
                    if (comma >= 0) iconPath = iconPath.Substring(0, comma).Trim();
                    iconPath = iconPath.Trim('"').Trim();
                    if (File.Exists(iconPath))
                        loc = Path.GetDirectoryName(iconPath);
                    else if (Directory.Exists(iconPath))
                        loc = iconPath;
                }
            }

            if (string.IsNullOrEmpty(loc) || !Directory.Exists(loc))
            {
                MessageBox.Show("无法获取该软件的安装路径。\n注册表中未记录 InstallLocation 信息。",
                    "无法打开", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                Process.Start("explorer.exe", "\"" + loc + "\"");
                _statusLabel.Text = "已打开文件位置: " + loc;
            }
            catch (Exception ex)
            {
                MessageBox.Show("打开失败: " + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ===================== 硬件信息 =====================

        private void RefreshHardware()
        {
            if (_hwWorker.IsBusy) return;
            _refreshHwBtn.Enabled = false;
            _statusLabel.Text = "正在查询硬件信息…";
            _hwList.Items.Clear();
            _hwList.Items.Add(new ListViewItem(new[] { "查询中", "请稍候…", "" }));
            _hwWorker.RunWorkerAsync();
        }

        private void HwWorker_DoWork(object sender, DoWorkEventArgs e)
        {
            var rows = new List<string[]>();

            // 列结构: 类别 / 名称型号 / 制造商 / 规格容量 / 版本驱动 / 序列号MAC / 备注
            // ===== 操作系统 =====
            _hwWorker.ReportProgress(0, "正在查询: 操作系统");
            try
            {
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_OperatingSystem"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        string totalMem = FormatSize(ParseLong(SafeGet(mo, "TotalVisibleMemorySize")) * 1024);
                        string freeMem = FormatSize(ParseLong(SafeGet(mo, "FreePhysicalMemory")) * 1024);
                        AddHwRow(rows, "操作系统", SafeGet(mo, "Caption"), "Microsoft",
                            SafeGet(mo, "OSArchitecture"),
                            SafeGet(mo, "Version") + " (Build " + SafeGet(mo, "BuildNumber") + ")",
                            "",
                            "安装: " + ParseWmiDate(SafeGet(mo, "InstallDate")) + "; 内存: " + totalMem + "; 可用: " + freeMem);
                    }
            }
            catch (Exception ex) { AddHwRow(rows, "操作系统", "查询失败", "", "", "", "", ex.Message); }

            // ===== 计算机系统 =====
            _hwWorker.ReportProgress(0, "正在查询: 计算机信息");
            try
            {
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_ComputerSystem"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        AddHwRow(rows, "计算机", SafeGet(mo, "Name") + " / " + SafeGet(mo, "Model"),
                            SafeGet(mo, "Manufacturer"), SafeGet(mo, "SystemType"), "", "", "域/工作组: " + SafeGet(mo, "Domain"));
                    }
            }
            catch (Exception ex) { AddHwRow(rows, "计算机", "查询失败", "", "", "", "", ex.Message); }

            // ===== CPU =====
            _hwWorker.ReportProgress(0, "正在查询: CPU");
            try
            {
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_Processor"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        string spec = SafeGet(mo, "NumberOfCores") + " 核 / " + SafeGet(mo, "NumberOfLogicalProcessors") + " 线程; "
                            + FormatFreq(SafeGet(mo, "MaxClockSpeed"));
                        string cache = "L2 " + FormatSize(ParseLong(SafeGet(mo, "L2CacheSize")) * 1024)
                            + "; L3 " + FormatSize(ParseLong(SafeGet(mo, "L3CacheSize")) * 1024);
                        AddHwRow(rows, "CPU", SafeGet(mo, "Name"), SafeGet(mo, "Manufacturer"), spec,
                            "当前 " + FormatFreq(SafeGet(mo, "CurrentClockSpeed")), SafeGet(mo, "ProcessorId"), cache);
                    }
            }
            catch (Exception ex) { AddHwRow(rows, "CPU", "查询失败", "", "", "", "", ex.Message); }

            // ===== 主板 =====
            _hwWorker.ReportProgress(0, "正在查询: 主板");
            try
            {
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_BaseBoard"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        AddHwRow(rows, "主板", SafeGet(mo, "Product"), SafeGet(mo, "Manufacturer"), "",
                            SafeGet(mo, "Version"), SafeGet(mo, "SerialNumber"), "");
                    }
            }
            catch (Exception ex) { AddHwRow(rows, "主板", "查询失败", "", "", "", "", ex.Message); }

            // ===== BIOS =====
            _hwWorker.ReportProgress(0, "正在查询: BIOS");
            try
            {
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_BIOS"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        AddHwRow(rows, "BIOS", SafeGet(mo, "Name"), SafeGet(mo, "Manufacturer"), "",
                            SafeGet(mo, "SMBIOSBIOSVersion"), SafeGet(mo, "SerialNumber"),
                            "发布日期: " + ParseWmiDate(SafeGet(mo, "ReleaseDate")));
                    }
            }
            catch (Exception ex) { AddHwRow(rows, "BIOS", "查询失败", "", "", "", "", ex.Message); }

            // ===== 内存条 =====
            _hwWorker.ReportProgress(0, "正在查询: 内存");
            try
            {
                int memIdx = 0;
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_PhysicalMemory"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        memIdx++;
                        string name = "内存条 " + memIdx + " " + SafeGet(mo, "PartNumber").Trim();
                        string spec = FormatSize(ParseLong(SafeGet(mo, "Capacity"))) + "; " + FormatFreq(SafeGet(mo, "ConfiguredClockSpeed"));
                        AddHwRow(rows, "内存", name, SafeGet(mo, "Manufacturer"), spec, SafeGet(mo, "MemoryType"),
                            SafeGet(mo, "SerialNumber"), "插槽: " + SafeGet(mo, "DeviceLocator"));
                    }
                if (memIdx == 0) AddHwRow(rows, "内存", "未检测到内存条信息", "", "", "", "", "");
            }
            catch (Exception ex) { AddHwRow(rows, "内存", "查询失败", "", "", "", "", ex.Message); }

            // ===== 显卡 =====
            _hwWorker.ReportProgress(0, "正在查询: 显卡");
            try
            {
                int gpuIdx = 0;
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_VideoController"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        gpuIdx++;
                        string res = SafeGet(mo, "CurrentHorizontalResolution") + " x " + SafeGet(mo, "CurrentVerticalResolution");
                        AddHwRow(rows, "显卡", SafeGet(mo, "Name"), SafeGet(mo, "AdapterCompatibility"),
                            "显存 " + FormatSize(ParseLong(SafeGet(mo, "AdapterRAM"))),
                            SafeGet(mo, "DriverVersion"), "",
                            "芯片: " + SafeGet(mo, "VideoProcessor") + "; 分辨率: " + res + "; 驱动日期: " + ParseWmiDate(SafeGet(mo, "DriverDate")));
                    }
                if (gpuIdx == 0) AddHwRow(rows, "显卡", "未检测到显卡信息", "", "", "", "", "");
            }
            catch (Exception ex) { AddHwRow(rows, "显卡", "查询失败", "", "", "", "", ex.Message); }

            // ===== 磁盘 =====
            _hwWorker.ReportProgress(0, "正在查询: 磁盘");
            try
            {
                int diskIdx = 0;
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_DiskDrive"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        diskIdx++;
                        string onlineTime = GetDiskPowerOnHours(diskIdx - 1);
                        AddHwRow(rows, "磁盘", SafeGet(mo, "Model"), SafeGet(mo, "Manufacturer"),
                            FormatSize(ParseLong(SafeGet(mo, "Size"))) + "; " + SafeGet(mo, "InterfaceType"),
                            SafeGet(mo, "FirmwareRevision"), SafeGet(mo, "SerialNumber"),
                            "分区数: " + SafeGet(mo, "Partitions") + "; 介质: " + SafeGet(mo, "MediaType") + "; 在线时间: " + onlineTime);
                    }
                if (diskIdx == 0) AddHwRow(rows, "磁盘", "未检测到磁盘信息", "", "", "", "", "");
            }
            catch (Exception ex) { AddHwRow(rows, "磁盘", "查询失败", "", "", "", "", ex.Message); }

            // ===== 逻辑分区 =====
            _hwWorker.ReportProgress(0, "正在查询: 分区");
            try
            {
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_LogicalDisk WHERE DriveType=3"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        long size = ParseLong(SafeGet(mo, "Size"));
                        long free = ParseLong(SafeGet(mo, "FreeSpace"));
                        AddHwRow(rows, "分区", SafeGet(mo, "DeviceID") + " " + SafeGet(mo, "VolumeName"), SafeGet(mo, "FileSystem"),
                            FormatSize(size), "", SafeGet(mo, "VolumeSerialNumber"), "可用: " + FormatSize(free));
                    }
            }
            catch (Exception ex) { AddHwRow(rows, "分区", "查询失败", "", "", "", "", ex.Message); }

            // ===== 网卡 =====
            _hwWorker.ReportProgress(0, "正在查询: 网卡");
            try
            {
                int nicIdx = 0;
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_NetworkAdapter WHERE NetEnabled = TRUE OR PhysicalAdapter = TRUE"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        string name = SafeGet(mo, "Name");
                        if (name.Contains("Virtual") || name.Contains("VMware") || name.Contains("VirtualBox")) continue;
                        nicIdx++;
                        AddHwRow(rows, "网卡", name, SafeGet(mo, "Manufacturer"), FormatNicSpeed(SafeGet(mo, "Speed")),
                            SafeGet(mo, "AdapterType"), SafeGet(mo, "MACAddress"), SafeGet(mo, "NetConnectionID"));
                    }
                if (nicIdx == 0) AddHwRow(rows, "网卡", "未检测到网卡信息", "", "", "", "", "");
            }
            catch (Exception ex) { AddHwRow(rows, "网卡", "查询失败", "", "", "", "", ex.Message); }

            // ===== 声卡 =====
            _hwWorker.ReportProgress(0, "正在查询: 声卡");
            try
            {
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_SoundDevice"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        AddHwRow(rows, "声卡", SafeGet(mo, "Name"), SafeGet(mo, "Manufacturer"), "", SafeGet(mo, "Status"), "", SafeGet(mo, "PNPDeviceID"));
                    }
            }
            catch (Exception ex) { AddHwRow(rows, "声卡", "查询失败", "", "", "", "", ex.Message); }

            // ===== 电池 =====
            _hwWorker.ReportProgress(0, "正在查询: 电池");
            try
            {
                int batIdx = 0;
                using (var mos = new ManagementObjectSearcher("SELECT * FROM Win32_Battery"))
                    foreach (ManagementObject mo in mos.Get())
                    {
                        batIdx++;
                        AddHwRow(rows, "电池", SafeGet(mo, "Name"), SafeGet(mo, "Manufacturer"),
                            "设计容量 " + SafeGet(mo, "DesignCapacity"), SafeGet(mo, "BatteryStatus"), "", SafeGet(mo, "Status"));
                    }
                if (batIdx == 0) AddHwRow(rows, "电池", "未检测到电池", "", "", "", "", "台式机可忽略");
            }
            catch { }

            e.Result = rows;
        }

        private void HwWorker_Completed(object sender, RunWorkerCompletedEventArgs e)
        {
            _refreshHwBtn.Enabled = true;
            var rows = (List<string[]>)e.Result;
            _hwList.BeginUpdate();
            _hwList.Items.Clear();
            string lastCat = "";
            foreach (var row in rows)
            {
                var item = new ListViewItem(row[0]);
                for (int i = 1; i < row.Length; i++)
                    item.SubItems.Add(row[i]);
                if (row[0] != lastCat)
                {
                    item.BackColor = Color.FromArgb(240, 245, 255);
                    lastCat = row[0];
                }
                _hwList.Items.Add(item);
            }
            _hwList.EndUpdate();
            _statusLabel.Text = string.Format("硬件信息已按列加载, 共 {0} 项。", rows.Count);
        }

        private static void AddHwRow(List<string[]> rows, string category, string name, string manufacturer, string spec, string version, string serial, string note)
        {
            rows.Add(new[] { category ?? "", name ?? "", manufacturer ?? "", spec ?? "", version ?? "", serial ?? "", note ?? "" });
        }

        private void CopyHardwareColumn(int columnIndex)
        {
            if (_hwList.SelectedItems.Count == 0)
            {
                MessageBox.Show("请先右击或选中一条硬件信息。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var item = _hwList.SelectedItems[0];
            if (columnIndex < 0 || columnIndex >= item.SubItems.Count) return;
            string text = item.SubItems[columnIndex].Text ?? "";
            try
            {
                Clipboard.SetDataObject(text, true, 5, 10);
                _statusLabel.Text = "已复制: " + text;
            }
            catch (Exception ex)
            {
                _statusLabel.Text = "复制失败: " + ex.Message;
                MessageBox.Show("复制失败: " + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void CopyHardwareRow()
        {
            if (_hwList.SelectedItems.Count == 0)
            {
                MessageBox.Show("请先右击或选中一条硬件信息。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var item = _hwList.SelectedItems[0];
            var parts = new List<string>();
            for (int i = 0; i < item.SubItems.Count; i++)
            {
                string colName = i < _hwList.Columns.Count ? _hwList.Columns[i].Text : ("列" + i);
                parts.Add(colName + ": " + item.SubItems[i].Text);
            }
            string text = string.Join("\r\n", parts.ToArray());
            try
            {
                Clipboard.SetDataObject(text, true, 5, 10);
                _statusLabel.Text = "已复制整行硬件信息。";
            }
            catch (Exception ex)
            {
                _statusLabel.Text = "复制失败: " + ex.Message;
                MessageBox.Show("复制失败: " + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // WMI 辅助方法
        private static string SafeGet(ManagementObject mo, string prop)
        {
            try { return mo[prop] != null ? mo[prop].ToString().Trim() : ""; }
            catch { return ""; }
        }

        private static long ParseLong(string s)
        {
            long v; long.TryParse(s, out v); return v;
        }

        private static string ParseWmiDate(string s)
        {
            if (string.IsNullOrEmpty(s) || s.Length < 8) return s;
            try
            {
                // WMI 日期格式: 20260812120000.000000+480
                string y = s.Substring(0, 4);
                string m = s.Substring(4, 2);
                string d = s.Substring(6, 2);
                if (s.Length >= 14)
                    return y + "-" + m + "-" + d + " " + s.Substring(8, 2) + ":" + s.Substring(10, 2);
                return y + "-" + m + "-" + d;
            }
            catch { return s; }
        }

        private static string FormatFreq(string mhz)
        {
            long v = ParseLong(mhz);
            if (v <= 0) return mhz;
            if (v >= 1000) return (v / 1000.0).ToString("0.00") + " GHz";
            return v + " MHz";
        }

        private static string FormatNicSpeed(string bps)
        {
            long v = ParseLong(bps);
            if (v <= 0) return bps;
            if (v >= 1000000000) return (v / 1000000000.0).ToString("0.0") + " Gbps";
            if (v >= 1000000) return (v / 1000000.0).ToString("0.0") + " Mbps";
            return v + " bps";
        }

        /// <summary>
        /// 读取硬盘 SMART 属性 09(Power-On Hours)。
        /// 说明：该值依赖磁盘/控制器/驱动是否暴露 SMART 数据，部分 NVMe/RAID/USB 磁盘可能无法获取。
        /// </summary>
        private static string GetDiskPowerOnHours(int diskIndex)
        {
            try
            {
                int current = 0;
                using (var mos = new ManagementObjectSearcher(@"root\WMI", "SELECT * FROM MSStorageDriver_FailurePredictData"))
                {
                    foreach (ManagementObject mo in mos.Get())
                    {
                        if (current++ != diskIndex) continue;
                        byte[] data = mo["VendorSpecific"] as byte[];
                        if (data == null || data.Length < 362) return "未获取到";

                        // SMART 属性表从偏移 2 开始，每项 12 字节；ID=9 为通电小时数
                        for (int offset = 2; offset + 11 < data.Length; offset += 12)
                        {
                            byte attrId = data[offset];
                            if (attrId == 0) continue;
                            if (attrId == 9)
                            {
                                long hours = data[offset + 5]
                                    | (data[offset + 6] << 8)
                                    | (data[offset + 7] << 16)
                                    | (data[offset + 8] << 24);
                                if (hours <= 0) return "未获取到";
                                double days = hours / 24.0;
                                return hours + " 小时 (" + days.ToString("0.0") + " 天)";
                            }
                        }
                    }
                }
            }
            catch { }
            return "未获取到";
        }

        // ===================== 工具方法 =====================

        private static string FormatSize(long bytes)
        {
            if (bytes < 1024) return bytes + " B";
            double v = bytes; string[] u = { "KB", "MB", "GB", "TB" }; int i = -1;
            do { v /= 1024; i++; } while (v >= 1024 && i < u.Length - 1);
            return v.ToString("0.0") + " " + u[i];
        }
    }

    // ===================== Win32 API =====================
    internal static class Win32
    {
        [StructLayout(LayoutKind.Sequential)]
        public struct SHQUERYRBINFO
        {
            public int cbSize;
            public long i64Size;
            public long i64NumItems;
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        public static extern int SHQueryRecycleBin(string pszRootPath, ref SHQUERYRBINFO info);

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        public static extern int SHEmptyRecycleBin(IntPtr hwnd, string pszRootPath, uint dwFlags);

        // ---- 窗口查找与激活 (单实例用) ----
        public const int SW_RESTORE = 9;

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern IntPtr FindWindow(string lpClassName, string lpWindowName);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern IntPtr FindWindowEx(IntPtr hwndParent, IntPtr hwndChildAfter, string lpszClass, string lpszWindow);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetWindowText(IntPtr hWnd, System.Text.StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll")]
        public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        /// <summary>
        /// 按窗口标题前缀枚举查找顶层窗口。
        /// </summary>
        public static IntPtr FindWindowByTitlePrefix(string prefix)
        {
            IntPtr found = IntPtr.Zero;
            EnumWindows((hWnd, lParam) =>
            {
                var sb = new System.Text.StringBuilder(256);
                if (GetWindowText(hWnd, sb, sb.Capacity) > 0)
                {
                    string title = sb.ToString();
                    if (title.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    {
                        found = hWnd;
                        return false; // 停止枚举
                    }
                }
                return true;
            }, IntPtr.Zero);
            return found;
        }
    }
}
