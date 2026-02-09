using Microsoft.Win32;
using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;

namespace MergeExcelWpf
{
    public partial class MainWindow : Window, INotifyPropertyChanged
    {
        public ObservableCollection<string> BaseFiles { get; } = new();
        public ObservableCollection<string> FillFiles { get; } = new();

        private int _maxDiffSec = 60;
        public int MaxDiffSec
        {
            get => _maxDiffSec;
            set { _maxDiffSec = value; OnPropertyChanged(nameof(MaxDiffSec)); }
        }

        private string _outputFile = Path.Combine(Environment.CurrentDirectory, "合并.xlsx");
        public string OutputFile
        {
            get => _outputFile;
            set { _outputFile = value; OnPropertyChanged(nameof(OutputFile)); }
        }

        private int _progressValue;
        public int ProgressValue
        {
            get => _progressValue;
            set { _progressValue = value; OnPropertyChanged(nameof(ProgressValue)); }
        }

        private string _logText = "";
        public string LogText
        {
            get => _logText;
            set { _logText = value; OnPropertyChanged(nameof(LogText)); }
        }

        private bool _canRun = true;
        public bool CanRun
        {
            get => _canRun;
            set { _canRun = value; OnPropertyChanged(nameof(CanRun)); }
        }

        private bool _canCancel = false;
        public bool CanCancel
        {
            get => _canCancel;
            set { _canCancel = value; OnPropertyChanged(nameof(CanCancel)); }
        }

        private CancellationTokenSource? _cts;

        public MainWindow()
        {
            InitializeComponent();
            DataContext = this;

            // 可选：给你默认文件名（你原来 Program.cs 的默认）
            //BaseFiles.Add("工控机202601270130.xlsx");
            //FillFiles.Add("随钻202601270134.xlsx");

            AppendLog("就绪。当前目录: " + Environment.CurrentDirectory);
        }

        public event PropertyChangedEventHandler? PropertyChanged;
        private void OnPropertyChanged(string name) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));

        private void AppendLog(string msg)
        {
            LogText += $"[{DateTime.Now:HH:mm:ss}] {msg}\r\n";
        }

        private void AddBase_Click(object sender, RoutedEventArgs e)
        {
            var ofd = new OpenFileDialog
            {
                Filter = "Excel文件 (*.xlsx)|*.xlsx",
                Multiselect = true
            };
            if (ofd.ShowDialog() != true) return;

            foreach (var f in ofd.FileNames)
                if (!BaseFiles.Contains(f)) BaseFiles.Add(f);
        }

        private void AddFill_Click(object sender, RoutedEventArgs e)
        {
            var ofd = new OpenFileDialog
            {
                Filter = "Excel文件 (*.xlsx)|*.xlsx",
                Multiselect = true
            };
            if (ofd.ShowDialog() != true) return;

            foreach (var f in ofd.FileNames)
                if (!FillFiles.Contains(f)) FillFiles.Add(f);
        }

        private void RemoveBase_Click(object sender, RoutedEventArgs e)
        {
            // 简化：移除最后一个（你也可以改成绑定 SelectedItem）
            if (BaseFiles.Count > 0) BaseFiles.RemoveAt(BaseFiles.Count - 1);
        }

        private void RemoveFill_Click(object sender, RoutedEventArgs e)
        {
            if (FillFiles.Count > 0) FillFiles.RemoveAt(FillFiles.Count - 1);
        }

        private void BrowseOut_Click(object sender, RoutedEventArgs e)
        {
            var sfd = new SaveFileDialog
            {
                Filter = "Excel文件 (*.xlsx)|*.xlsx",
                FileName = "合并.xlsx"
            };
            if (sfd.ShowDialog() == true)
                OutputFile = sfd.FileName;
        }

        private async void Run_Click(object sender, RoutedEventArgs e)
        {
            if (BaseFiles.Count == 0)
            {
                MessageBox.Show("请添加工控机文件。");
                return;
            }
            if (FillFiles.Count == 0)
            {
                MessageBox.Show("请添加随钻文件。");
                return;
            }
            if (string.IsNullOrWhiteSpace(OutputFile))
            {
                MessageBox.Show("请设置输出文件路径。");
                return;
            }

            CanRun = false;
            CanCancel = true;
            ProgressValue = 0;
            AppendLog("开始合并...");

            _cts = new CancellationTokenSource();
            var token = _cts.Token;

            try
            {
                var baseList = BaseFiles.ToList();
                var fillList = FillFiles.ToList();
                var outFile = OutputFile;
                var maxDiff = MaxDiffSec;

                var result = await Task.Run(() =>
                {
                    return MergeEngine.Run(
                        baseList,
                        fillList,
                        outFile,
                        maxDiff,
                        log: s => Dispatcher.Invoke(() => AppendLog(s)),
                        progress: p => Dispatcher.Invoke(() => ProgressValue = p),
                        isCancelRequested: () => token.IsCancellationRequested
                    );
                }, token);

                AppendLog($"完成：工控机行数={result.BaseRowCount}，随钻行数={result.FillRowCount}，对齐行数={result.MatchedRows}，补齐单元格数={result.FilledCells}");
                MessageBox.Show($"合并完成！\n输出：{result.OutputFile}\n补齐单元格：{result.FilledCells}", "完成");
            }
            catch (OperationCanceledException)
            {
                AppendLog("已取消。");
                MessageBox.Show("已取消合并。", "取消");
            }
            catch (Exception ex)
            {
                AppendLog("[ERR] " + ex.Message);
                MessageBox.Show(ex.Message, "错误");
            }
            finally
            {
                CanRun = true;
                CanCancel = false;
                _cts?.Dispose();
                _cts = null;
            }
        }

        private void Cancel_Click(object sender, RoutedEventArgs e)
        {
            _cts?.Cancel();
        }
    }
}
