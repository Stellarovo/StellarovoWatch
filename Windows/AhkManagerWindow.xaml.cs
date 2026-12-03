using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.IO;
using System.Collections.ObjectModel;
using System.ComponentModel.DataAnnotations;
using System.Xml.Linq;
using System.Runtime.InteropServices;
using System.Diagnostics;
using System.Reflection;



// 文件职责：AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。
// 说明范围：本文件的类型、字段和方法均围绕上述软件子系统展开；下方注释按实际代码行为说明。
namespace StellarWatch
{
    
    // 类型说明：AHK 脚本进程管理器；维护脚本文件名与进程 ID 的映射，并负责启动、停止和扫描脚本。
    public static class AhkManager
    {
        // 成员说明：运行中脚本索引：以 AHK 文件名为键、进程 ID 为值，供列表刷新、停止脚本和恢复脚本使用。
        public static Dictionary<string, int> Ahks = new Dictionary<string, int>();

        const string folderName = "Ahk";
        public static string directory;
        static bool init = false;

        
        
        // 代码作用：只初始化一次 AHK 管理路径和脚本清单；按配置决定是否自动启动上次运行的脚本。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        public static void Init()
        {
            if (init) return;
            init = true;

            directory = Path.Combine(App.ExeDirectory, folderName);
            if (!File.Exists(directory))
                Directory.CreateDirectory(directory);

            Logger.Debug($"Ahk dir: {directory}");
            ReloadAhksFromDirectory();

            if (Config.Instance.Settings.AHK_AutoOpen)
            {
                foreach (var ahk in Config.Instance.LastOpenAhks)
                {
                    TryStartAhk(ahk);
                }
            }
        }


        
        
        // 代码作用：若脚本未处于运行状态且文件存在，则以独立进程启动该 .ahk 文件并记录进程 ID。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        public static bool TryStartAhk(string name)
        {
            if (Ahks.ContainsKey(name) && Ahks[name] > 0)
                return false;

            var path = Path.Combine(directory, name);
            if (!File.Exists(path))
                return false;

            var p = new Process();
            p.StartInfo = new ProcessStartInfo(path) { UseShellExecute = true };
            p.Start();
            Ahks[name] = p.Id;
            Logger.Debug($"Started {name} with pid {Ahks[name]}");
            return true;
        }
        
        
        // 代码作用：按记录的进程 ID 终止 AHK 进程树并等待退出；进程已不存在时按已停止处理。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        public static bool TryStopAhk(string name)
        {
            if (Ahks.ContainsKey(name))
            {
                try
                {
                    var p = Process.GetProcessById((int)Ahks[name]);
                    p.Kill(true);
                    p.WaitForExit();
                    Ahks[name] = 0;
                    Logger.Debug($"Killed {name}");
                    return true;
                }
                catch (ArgumentException)
                {
                    return true;
                }
                catch (Exception ex)
                {
                    Logger.Error(ex);
                }
            }

            Logger.Debug($"{name} not found");
            return false;
        }


        
        
        // 代码作用：重新扫描 Ahk 目录下的 .ahk 文件并重建映射，再调用窗口枚举逻辑识别仍在运行的脚本。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        public static void ReloadAhksFromDirectory()
        {
            Ahks.Clear();
            var query = Directory.GetFiles(directory, "*.ahk").Select(x => Path.GetFileName(x));
            foreach (string file in query)
                Ahks.Add(file, 0);

            PopulateOpenAhks();
            Logger.Debug($"Found {Ahks.Count} ahk scripts, {Ahks.Values.Where(x => x > 0).Count()} active");
        }

        
        
        // 代码作用：枚举顶层 Windows 窗口，筛选标题包含 AutoHotkey 且路径属于脚本目录的窗口，再回填其进程 ID。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        static void PopulateOpenAhks()
        {
            [DllImport("USER32.DLL")]
            static extern IntPtr GetShellWindow();

            [DllImport("USER32.DLL")]
            static extern int GetWindowTextLength(IntPtr IntPtr);

            [DllImport("USER32.DLL")]
            static extern int GetWindowText(IntPtr IntPtr, StringBuilder lpString, int nMaxCount);

            [DllImport("USER32.DLL")]
            static extern bool EnumWindows(EnumWindowsProc enumFunc, int lParam);

            [DllImport("user32.dll", SetLastError = true)]
            static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

            IntPtr shellWindow = GetShellWindow();

            EnumWindows(delegate (IntPtr IntPtr, int lParam)
            {
                if (IntPtr == shellWindow) return true;

                int length = GetWindowTextLength(IntPtr);
                if (length == 0) return true;

                StringBuilder builder = new StringBuilder(length);
                GetWindowText(IntPtr, builder, length + 1);

                var title = builder.ToString();
                var split = title.Split(" - ");

                if (split.Length < 2 || !split[1].Contains("AutoHotkey")) return true;

                if (!split[0].Contains(directory) && !directory.Contains(split[0]))
                {
                    if (!split[0].Contains("launcher"))
                        Logger.Debug($"Wrong dir: {split[0]}");
                    return true;
                }

                var name = Path.GetFileName(split[0]);
                Logger.Debug($"Found working {name}");

                uint processID = 0;
                uint threadID = GetWindowThreadProcessId(IntPtr, out processID);
                Ahks[name] = (int)processID;
                return true;

            }, 0);
        }
        delegate bool EnumWindowsProc(IntPtr IntPtr, int lParam);
    }

    
    // 类型说明：AHK 管理窗口；把 AhkManager 的脚本状态呈现为列表复选框，并处理刷新、开关和目录打开操作。
    public partial class AhkManagerWindow : Window
    {
        const string tempvar = "q7i";
        Dictionary<string, int> Ahks => AhkManager.Ahks;
        
        
        
        // 代码作用：加载 AHK 管理窗口 XAML，并在控件完成 Loaded 阶段后刷新脚本列表。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        public AhkManagerWindow()
        {
            InitializeComponent();
            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, () => Refresh());
        }

        
        
        // 代码作用：重新扫描脚本目录并刷新窗口列表。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        void Refresh()
        {
            AhkManager.ReloadAhksFromDirectory();
            UpdateList();
        }

        
        
        // 代码作用：清空旧列表，为每个发现的脚本生成一个开关复选框和名称文本，再按文件名排序显示。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        void UpdateList()
        {
            Listing.Children.Clear();
            foreach (var s in Ahks.OrderBy(x => x.Key))
            {
                var name = s.Key.Replace(".ahk", "");
                var sp = new StackPanel();
                var cb = new Controls.Checkbox() { Name = tempvar + name.Replace(" ", tempvar) };
                cb.Click += Checkbox_Click;
                var tb = new TextBlock() { Text = name, Foreground = Application.Current.Resources["AccentColor"] as SolidColorBrush, Opacity = 0.8 };

                cb.SetState(s.Value > 0);
                sp.Children.Add(cb);
                sp.Children.Add(tb);
                Listing.Children.Add(sp);
            }
        }

        

        
        
        // 代码作用：处理脚本列表开关点击：根据复选框状态启动或停止脚本，失败时恢复原状态，并短暂禁用控件避免重复操作。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        private void Checkbox_Click(object sender, RoutedEventArgs e)
        {
            var checkbox = sender as Controls.Checkbox;
            checkbox.IsEnabled = false;
            var name = checkbox.Name[tempvar.Length..].Replace(tempvar, " ") + ".ahk";

            var result = checkbox.Checked ? AhkManager.TryStartAhk(name) : AhkManager.TryStopAhk(name);
            if (!result)
            {
                checkbox.SetState(!checkbox.Checked);
            }

            Dispatcher.BeginInvoke(async () =>
            {
                await Task.Delay(300);
                checkbox.IsEnabled = true;
            });
        }

        
        
        // 代码作用：关闭 AHK 管理窗口，不会直接终止整个 Stellar 主程序。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        private void ExitButton_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }

        
        
        // 代码作用：响应刷新按钮，重新扫描目录并更新脚本列表。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        private void RefreshButton_Click(object sender, RoutedEventArgs e)
        {
            Refresh();
        }

        
        
        // 代码作用：调用 Windows Explorer 打开当前 AHK 脚本目录，方便用户放入或编辑脚本文件。
        // 软件位置：该成员归属「AutoHotkey 管理功能：扫描 Ahk 目录、启动/停止脚本并识别已运行脚本，同时为 AHK 管理窗口提供列表交互。」组件，是该组件在软件运行流程中的具体实现。
        private void OpenFolder_Click(object sender, RoutedEventArgs e)
        {
            Process.Start("explorer.exe", AhkManager.directory);
        }
    }
}
