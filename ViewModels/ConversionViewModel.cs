using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using Microsoft.Win32;
using JoPdfConverter.Core;
using JoPdfConverter.Core.Models;
using JoPdfConverter.Helpers;
using JoPdfConverter.Services;
using Serilog;
using JoPdfConverter.Models.Core;

namespace JoPdfConverter.ViewModels
{
    public class ConversionViewModel : INotifyPropertyChanged
    {
        private string _statusMessage = string.Empty;
        private bool _isGenerating;
        private string _outputFolderPath = string.Empty;
        private ObservableCollection<BatchConversionItem> _batchItems = new();
        private double _overallProgress;
        private int _completedCount;
        private int _totalCount;
        private CancellationTokenSource? _cancellationTokenSource;

        // 布局设置属性
        private PdfPageMode _pageMode = PdfPageMode.Fixed;
        private bool _isLandscape = true;
        private PdfPageSizeName _pageSize = PdfPageSizeName.A4;
        private bool _centerContent = true;
        private bool _showPageNumbers = true;   
        private float _marginTop = 10f;  // 减小边距
        private float _marginBottom = 10f;
        private float _marginLeft = 5f;
        private float _marginRight = 5f;

        private int? _headerStartRow;
        private int? _headerEndRow;
        private int? _footerStartRow;
        private int? _footerEndRow;

        private float _floatingIconScale = 2.5f;  // 默认2，用户可自定义

        public event PropertyChangedEventHandler? PropertyChanged;

        /// <summary>
        /// 毫米转换为点（QuestPDF使用点作为单位）
        /// </summary>
        private static float MmToPoints(float mm)
        {
            return mm * (72f / 25.4f);  // 1mm = 2.835pt
        }

        public ICommand SelectBatchFilesCommand { get; }
        public ICommand GenerateBatchPdfCommand { get; }
        public ICommand ClearBatchCommand { get; }
        public ICommand RemoveItemCommand { get; }
        public ICommand OpenOutputFolderCommand { get; }
        public ICommand CancelBatchCommand { get; }

        public bool CanGenerateBatch => _batchItems.Any() && !IsGenerating;
        public bool CanCancelBatch => IsGenerating;

        public string OutputFolderPath
        {
            get => _outputFolderPath;
            set
            {
                _outputFolderPath = value;
                OnPropertyChanged();
            }
        }

        public string StatusMessage
        {
            get => _statusMessage;
            set
            {
                _statusMessage = value;
                OnPropertyChanged();
            }
        }

        public bool IsGenerating
        {
            get => _isGenerating;
            set
            {
                _isGenerating = value;
                OnPropertyChanged();
                OnPropertyChanged(nameof(CanGenerateBatch));
                OnPropertyChanged(nameof(CanCancelBatch));
            }
        }

        public double OverallProgress
        {
            get => _overallProgress;
            set
            {
                _overallProgress = value;
                OnPropertyChanged();
            }
        }

        public int CompletedCount
        {
            get => _completedCount;
            set
            {
                _completedCount = value;
                OnPropertyChanged();
            }
        }

        public int TotalCount
        {
            get => _totalCount;
            set
            {
                _totalCount = value;
                OnPropertyChanged();
            }
        }

        // 布局设置公共属性
        public PdfPageMode PageMode
        {
            get => _pageMode;
            set
            {
                _pageMode = value;
                OnPropertyChanged();
            }
        }

        public bool IsLandscape
        {
            get => _isLandscape;
            set
            {
                _isLandscape = value;
                OnPropertyChanged();
            }
        }

        public PdfPageSizeName PageSize
        {
            get => _pageSize;
            set
            {
                _pageSize = value;
                OnPropertyChanged();
            }
        }

        public int? HeaderStartRow
        {
            get => _headerStartRow;
            set
            {
                _headerStartRow = value == 0 ? null : value;
                OnPropertyChanged();
            }
        }

        public int? HeaderEndRow
        {
            get => _headerEndRow;
            set
            {
                _headerEndRow = value == 0 ? null : value;
                OnPropertyChanged();
            }
        }

        public int? FooterStartRow
        {
            get => _footerStartRow;
            set
            {
                _footerStartRow = value == 0 ? null : value;
                OnPropertyChanged();
            }
        }

        public int? FooterEndRow
        {
            get => _footerEndRow;
            set
            {
                _footerEndRow = value == 0 ? null : value;
                OnPropertyChanged();
            }
        }

        public bool CenterContent
        {
            get => _centerContent;
            set
            {
                _centerContent = value;
                OnPropertyChanged();
            }
        }

        public bool ShowPageNumbers
        {
            get => _showPageNumbers;
            set
            {
                _showPageNumbers = value;
                OnPropertyChanged();
            }
        }

        public float MarginTop
        {
            get => _marginTop;
            set
            {
                _marginTop = value;
                OnPropertyChanged();
            }
        }

        public float MarginBottom
        {
            get => _marginBottom;
            set
            {
                _marginBottom = value;
                OnPropertyChanged();
            }
        }

        public float MarginLeft
        {
            get => _marginLeft;
            set
            {
                _marginLeft = value;
                OnPropertyChanged();
            }
        }

        public float MarginRight
        {
            get => _marginRight;
            set
            {
                _marginRight = value;
                OnPropertyChanged();
            }
        }

        public float FloatingIconScale
        {
            get => _floatingIconScale;
            set
            {
                _floatingIconScale = value;
                OnPropertyChanged();
            }
        }

        public ObservableCollection<BatchConversionItem> BatchItems
        {
            get => _batchItems;
            set
            {
                _batchItems = value;
                OnPropertyChanged();
                OnPropertyChanged(nameof(CanGenerateBatch));
            }
        }

        public ConversionViewModel()
        {
            SelectBatchFilesCommand = new RelayCommand(SelectBatchFiles);
            GenerateBatchPdfCommand = new RelayCommand(GenerateBatchPdf, () => CanGenerateBatch);
            ClearBatchCommand = new RelayCommand(ClearBatch);
            RemoveItemCommand = new RelayCommand<BatchConversionItem>(RemoveBatchItem);
            OpenOutputFolderCommand = new RelayCommand(OpenOutputFolder);
            CancelBatchCommand = new RelayCommand(CancelBatch, () => CanCancelBatch);
            
            // 设置默认输出文件夹为桌面
            OutputFolderPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "Excel转PDF输出");
        }

        // 添加一个方法来刷新命令状态
        public void RefreshCommands()
        {
            ((RelayCommand)GenerateBatchPdfCommand).RaiseCanExecuteChanged();
            ((RelayCommand)CancelBatchCommand).RaiseCanExecuteChanged();
        }

        private void CancelBatch()
        {
            try
            {
                _cancellationTokenSource?.Cancel();
                StatusMessage = "正在取消批量转换...";
                
                // 标记未完成的文件为已取消
                foreach (var item in BatchItems.Where(x => x.Status == ConversionStatus.Processing))
                {
                    item.Status = ConversionStatus.Skipped;
                    item.EndTime = DateTime.Now;
                    if (item.ProcessingTime.HasValue)
                        item.DetailText = $"已取消 | 用时 {item.ProcessingTime.Value:mm\\:ss}";
                    else
                        item.DetailText = "已取消";
                }
            }
            catch (Exception ex)
            {
                StatusMessage = $"取消操作时出错: {ex.Message}";
            }
        }

        private void OpenOutputFolder()
        {
            try
            {
                if (Directory.Exists(OutputFolderPath))
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = OutputFolderPath,
                        UseShellExecute = true
                    });
                }
                else
                {
                    Directory.CreateDirectory(OutputFolderPath);
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = OutputFolderPath,
                        UseShellExecute = true
                    });
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"无法打开文件夹: {ex.Message}", "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void SelectBatchFiles()
        {
            var openFileDialog = new Microsoft.Win32.OpenFileDialog
            {
                Filter = "Excel Files|*.xlsx;*.xls",
                Title = "选择多个Excel文件",
                Multiselect = true
            };

            if (openFileDialog.ShowDialog() == true)
            {
                foreach (string fileName in openFileDialog.FileNames)
                {
                    if (!BatchItems.Any(item => item.FilePath == fileName))
                    {
                        BatchItems.Add(new BatchConversionItem
                        {
                            FilePath = fileName,
                            Status = ConversionStatus.Pending,
                            DetailText = "等待处理"
                        });
                    }
                }
                
                StatusMessage = $"已添加 {openFileDialog.FileNames.Length} 个文件到批处理列表";
                OnPropertyChanged(nameof(CanGenerateBatch));
                RefreshCommands();
            }
        }

        private void ClearBatch()
        {
            BatchItems.Clear();
            OverallProgress = 0;
            CompletedCount = 0;
            TotalCount = 0;
            StatusMessage = "批处理列表已清空";
            OnPropertyChanged(nameof(CanGenerateBatch));
            RefreshCommands();
        }

        private void RemoveBatchItem(BatchConversionItem? item)
        {
            if (item != null && BatchItems.Contains(item))
            {
                BatchItems.Remove(item);
                StatusMessage = $"已移除文件: {item.FileName}";
                OnPropertyChanged(nameof(CanGenerateBatch));
                RefreshCommands();
            }
        }

        private async void GenerateBatchPdf()
        {
            try
            {
                Log.Debug("开始批量PDF生成，文件数量: {Count}", BatchItems.Count);
                
                IsGenerating = true;
                OverallProgress = 0;
                CompletedCount = 0;
                TotalCount = BatchItems.Count;
                StatusMessage = $"开始批量转换 {TotalCount} 个文件...";
                
                // 初始化取消令牌
                _cancellationTokenSource = new CancellationTokenSource();

                RefreshCommands();

                // 确保输出文件夹存在
                if (!Directory.Exists(OutputFolderPath))
                {
                    Directory.CreateDirectory(OutputFolderPath);
                }

                var progress = new Progress<double>(value =>
                {
                    OverallProgress = value;
                }) as IProgress<double>;

                // 使用Task.Run将CPU密集型操作放到后台线程
                await Task.Run(async () =>
                {
                    try
                    {
                        for (int i = 0; i < BatchItems.Count; i++)
                        {
                            // 检查是否已取消
                            _cancellationTokenSource.Token.ThrowIfCancellationRequested();
                            
                            var item = BatchItems[i];
                            
                            // 在UI线程更新状态
                            Application.Current.Dispatcher.Invoke(() =>
                            {
                                item.Status = ConversionStatus.Processing;
                                item.StartTime = DateTime.Now;
                                item.Progress = 0;
                                item.DetailText = "准备开始";
                            });

                            // 更新单个文件进度
                            var fileProgress = new Progress<double>(value =>
                            {
                                // 在UI线程更新进度
                                Application.Current.Dispatcher.Invoke(() =>
                                {
                                    item.Progress = value;
                                    // 计算总体进度
                                    double overallValue = (i + value / 100.0) / TotalCount * 100;
                                    progress.Report(overallValue);
                                });
                            });

                            // 在UI线程更新状态消息
                            Application.Current.Dispatcher.Invoke(() =>
                            {
                                StatusMessage = $"正在处理 ({i + 1}/{TotalCount}): {item.FileName}";
                            });

                            try
                            {
                                // 在后台线程执行耗时操作
                                byte[] excelBytes = await File.ReadAllBytesAsync(item.FilePath, _cancellationTokenSource.Token);
                                await UpdateProgress(fileProgress, 30);

                                // 使用JoPdfService进行转换
                                var layout = new PdfLayoutOptions
                                {
                                    PageMode = _pageMode,                    
                                    IsLandscape = _isLandscape,
                                    // ContentSize模式下使用默认值，但PdfGenerator会忽略它
                                    PageSize = _pageSize,
                                    // 将毫米转换为点（QuestPDF使用点作为单位）
                                    MarginTop = MmToPoints(_marginTop),
                                    MarginBottom = MmToPoints(_marginBottom),
                                    MarginLeft = MmToPoints(_marginLeft),
                                    MarginRight = MmToPoints(_marginRight),
                                    CenterContent = _centerContent,
                                    ShowPageNumbers = _showPageNumbers,
                                    HeaderStartRow = _headerStartRow,
                                    HeaderEndRow = _headerEndRow,
                                    FooterStartRow = _footerStartRow,
                                    FooterEndRow = _footerEndRow,
                                    FloatingIconScale = _floatingIconScale
                                };

                                Log.Debug("开始转换文件 {FileName}，布局参数: PageMode={PageMode}, IsLandscape={IsLandscape}, PageSize={PageSize}, " +
                                         "Margins=({MarginTop:F1},{MarginBottom:F1},{MarginLeft:F1},{MarginRight:F1}), " +
                                         "CenterContent={CenterContent}, ShowPageNumbers={ShowPageNumbers}, " +
                                         "Header=({HeaderStartRow}-{HeaderEndRow}), Footer=({FooterStartRow}-{FooterEndRow}), " +
                                         "FloatingIconScale={FloatingIconScale}", 
                                         item.FileName, layout.PageMode, layout.IsLandscape, layout.PageSize,
                                         layout.MarginTop, layout.MarginBottom, layout.MarginLeft, layout.MarginRight,
                                         layout.CenterContent, layout.ShowPageNumbers,
                                         layout.HeaderStartRow, layout.HeaderEndRow,
                                         layout.FooterStartRow, layout.FooterEndRow,
                                         layout.FloatingIconScale);

                                // 使用带心跳的转换包装器，避免长时间无进度看起来像“卡住”
                                string pdfBase64 = await ConvertExcelToPdfBase64WithHeartbeatAsync(
                                    excelBytes,
                                    layout,
                                    item,
                                    i,
                                    fileProgress,
                                    _cancellationTokenSource.Token);
                                await UpdateProgress(fileProgress, 90);

                                // 生成PDF文件名
                                string excelFileName = Path.GetFileNameWithoutExtension(item.FilePath);
                                string pdfFileName = $"{excelFileName}_{DateTime.Now:yyyyMMdd_HHmmss}.pdf";
                                string pdfFilePath = Path.Combine(OutputFolderPath, pdfFileName);

                                // 保存PDF文件
                                byte[] pdfBytes = Convert.FromBase64String(pdfBase64);
                                await File.WriteAllBytesAsync(pdfFilePath, pdfBytes, _cancellationTokenSource.Token);
                                await UpdateProgress(fileProgress, 100);

                                // 在UI线程更新完成状态
                                Application.Current.Dispatcher.Invoke(() =>
                                {
                                    item.Status = ConversionStatus.Completed;
                                    item.Progress = 100; // 确保进度显示满格
                                    item.OutputPath = pdfFilePath;
                                    item.EndTime = DateTime.Now;
                                    if (item.ProcessingTime.HasValue)
                                        item.DetailText = $"完成 | 用时 {item.ProcessingTime.Value:mm\\:ss}";
                                    CompletedCount++;
                                });
                            }
                            catch (OperationCanceledException)
                            {
                                // 操作被取消，跳出循环
                                break;
                            }
                            catch (Exception ex)
                            {
                                Log.Error(ex, "处理文件 {FileName} 时发生异常，布局参数: PageMode={PageMode}, IsLandscape={IsLandscape}, PageSize={PageSize}, " +
                                         "Margins=({MarginTop:F1},{MarginBottom:F1},{MarginLeft:F1},{MarginRight:F1}), " +
                                         "CenterContent={CenterContent}, ShowPageNumbers={ShowPageNumbers}, " +
                                         "Header=({HeaderStartRow}-{HeaderEndRow}), Footer=({FooterStartRow}-{FooterEndRow})", 
                                         item.FileName, _pageMode, _isLandscape, _pageSize,
                                         MmToPoints(_marginTop), MmToPoints(_marginBottom), MmToPoints(_marginLeft), MmToPoints(_marginRight),
                                         _centerContent, _showPageNumbers,
                                         _headerStartRow, _headerEndRow,
                                         _footerStartRow, _footerEndRow);
                                
                                // 在UI线程更新错误状态
                                Application.Current.Dispatcher.Invoke(() =>
                                {
                                    item.Status = ConversionStatus.Failed;
                                    item.Progress = item.Progress > 0 ? item.Progress : 0; // 保持当前进度或设为0
                                    item.ErrorMessage = ex.Message;
                                    item.EndTime = DateTime.Now;
                                    if (item.ProcessingTime.HasValue)
                                        item.DetailText = $"失败 | 用时 {item.ProcessingTime.Value:mm\\:ss}";
                                    else
                                        item.DetailText = "失败";
                                    CompletedCount++;
                                    
                                    // 记录错误但继续处理其他文件
                                    StatusMessage = $"处理 {item.FileName} 时出错: {ex.Message}";
                                });
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Log.Error(ex, "批量转换Task.Run内部发生未捕获异常");
                        Application.Current.Dispatcher.Invoke(() =>
                        {
                            StatusMessage = $"批量转换内部错误: {ex.Message}";
                        });
                    }
                }, _cancellationTokenSource.Token);

                // 确保进度条显示100%
                progress.Report(100);
                await UpdateProgress(progress, 100);

                // 统计结果
                var completed = BatchItems.Count(x => x.Status == ConversionStatus.Completed);
                var failed = BatchItems.Count(x => x.Status == ConversionStatus.Failed);
                var skipped = BatchItems.Count(x => x.Status == ConversionStatus.Skipped);

                StatusMessage = $"批量转换完成! 成功: {completed}, 失败: {failed}, 跳过: {skipped}";
                MessageBox.Show($"批量转换完成！\n成功: {completed} 个文件\n失败: {failed} 个文件\n跳过: {skipped} 个文件\n输出文件夹: {OutputFolderPath}", 
                    "批量转换完成", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (OperationCanceledException)
            {
                StatusMessage = "批量转换已取消";
                MessageBox.Show("批量转换已被用户取消", "操作取消", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                Log.Error(ex, "批量转换出错");
                StatusMessage = $"批量转换出错: {ex.Message}";
                MessageBox.Show($"批量转换过程中发生错误: {ex.Message}", "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                IsGenerating = false;
                _cancellationTokenSource?.Dispose();
                _cancellationTokenSource = null;
                RefreshCommands();
            }
        }

        private static async System.Threading.Tasks.Task UpdateProgress(IProgress<double> progress, double value)
        {
            await System.Threading.Tasks.Task.Delay(100);
            progress.Report(value);
        }

        private async Task<string> ConvertExcelToPdfBase64WithHeartbeatAsync(
            byte[] excelBytes,
            PdfLayoutOptions layout,
            BatchConversionItem item,
            int itemIndex,
            IProgress<double> fileProgress,
            CancellationToken cancellationToken)
        {
            try
            {
                return await ConvertExcelToPdfBase64ViaWorkerAsync(
                    excelBytes,
                    layout,
                    item,
                    itemIndex,
                    fileProgress,
                    cancellationToken,
                    skipImages: false,
                    attemptName: "标准模式");
            }
            catch (Exception firstEx) when (!cancellationToken.IsCancellationRequested)
            {
                Log.Warning(firstEx, "文件 {FileName} 标准模式转换失败，尝试禁用图片后重试", item.FileName);

                Application.Current.Dispatcher.Invoke(() =>
                {
                    item.DetailText = "兼容模式(禁用图片) | 重试中";
                    StatusMessage = $"正在重试 ({itemIndex + 1}/{TotalCount}): {item.FileName}，已切换为兼容模式";
                });

                fileProgress.Report(35);

                return await ConvertExcelToPdfBase64ViaWorkerAsync(
                    excelBytes,
                    layout,
                    item,
                    itemIndex,
                    fileProgress,
                    cancellationToken,
                    skipImages: true,
                    attemptName: "兼容模式(禁用图片)");
            }
        }

        private async Task<string> ConvertExcelToPdfBase64ViaWorkerAsync(
            byte[] excelBytes,
            PdfLayoutOptions layout,
            BatchConversionItem item,
            int itemIndex,
            IProgress<double> fileProgress,
            CancellationToken cancellationToken,
            bool skipImages,
            string attemptName)
        {
            string tempRoot = Path.Combine(Path.GetTempPath(), "JoPdfConverterWorker", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempRoot);

            string inputPath = Path.Combine(tempRoot, Path.GetFileName(item.FilePath));
            string outputPath = Path.Combine(tempRoot, Path.GetFileNameWithoutExtension(item.FilePath) + ".pdf");
            string requestPath = Path.Combine(tempRoot, "request.json");
            string responsePath = Path.Combine(tempRoot, "response.json");

            try
            {
                await File.WriteAllBytesAsync(inputPath, excelBytes, cancellationToken);

                var request = new WorkerConversionRequest
                {
                    InputExcelPath = inputPath,
                    OutputPdfPath = outputPath,
                    Layout = layout,
                    SkipImages = skipImages
                };

                await File.WriteAllTextAsync(requestPath, JsonSerializer.Serialize(request), cancellationToken);

                string exePath = Environment.ProcessPath
                                 ?? Process.GetCurrentProcess().MainModule?.FileName
                                 ?? throw new InvalidOperationException("无法定位当前程序路径。");

                using var process = new Process
                {
                    StartInfo = new ProcessStartInfo
                    {
                        FileName = exePath,
                        Arguments = $"--worker \"{requestPath}\" \"{responsePath}\"",
                        UseShellExecute = false,
                        CreateNoWindow = true,
                        WorkingDirectory = AppDomain.CurrentDomain.BaseDirectory
                    }
                };

                if (!process.Start())
                    throw new InvalidOperationException("无法启动转换子进程。");

                var stopwatch = Stopwatch.StartNew();
                double lastReportedProgress = 30;
                bool slowFileLogged = false;
                TimeSpan timeout = skipImages ? TimeSpan.FromSeconds(120) : TimeSpan.FromSeconds(75);

                while (!process.HasExited)
                {
                    cancellationToken.ThrowIfCancellationRequested();

                    if (stopwatch.Elapsed > timeout)
                    {
                        try { process.Kill(true); } catch { }
                        throw new TimeoutException($"{attemptName} 超时（{timeout.TotalSeconds:F0} 秒）。");
                    }

                    await Task.Delay(800, cancellationToken);

                    lastReportedProgress = Math.Min(88, 30 + stopwatch.Elapsed.TotalSeconds * (skipImages ? 0.8 : 1.15));
                    fileProgress.Report(lastReportedProgress);

                    if (stopwatch.Elapsed.TotalSeconds >= 15 && !slowFileLogged)
                    {
                        slowFileLogged = true;
                        Log.Information("文件 {FileName} {AttemptName} 耗时较长，已运行 {ElapsedSeconds:F0} 秒，仍在处理中",
                            item.FileName, attemptName, stopwatch.Elapsed.TotalSeconds);
                    }

                    Application.Current.Dispatcher.Invoke(() =>
                    {
                        item.UpdateElapsedDisplay(stopwatch.Elapsed, attemptName);
                        StatusMessage = $"正在处理 ({itemIndex + 1}/{TotalCount}): {item.FileName}，{attemptName}";
                    });
                }

                if (process.ExitCode != 0)
                    throw new InvalidOperationException($"{attemptName} 子进程异常退出，ExitCode={process.ExitCode}");

                if (!File.Exists(responsePath))
                    throw new FileNotFoundException("未找到转换响应文件。", responsePath);

                var response = JsonSerializer.Deserialize<WorkerConversionResponse>(await File.ReadAllTextAsync(responsePath, cancellationToken))
                               ?? throw new InvalidOperationException("无法读取转换响应。");

                if (!response.Success)
                    throw new InvalidOperationException(response.ErrorMessage);

                if (!File.Exists(outputPath))
                    throw new FileNotFoundException("未找到输出PDF文件。", outputPath);

                byte[] pdfBytes = await File.ReadAllBytesAsync(outputPath, cancellationToken);

                Log.Information("文件 {FileName} 通过{AttemptName}转换成功，耗时 {ElapsedMilliseconds} ms, SkipImages={SkipImages}",
                    item.FileName, attemptName, stopwatch.ElapsedMilliseconds, skipImages);

                return Convert.ToBase64String(pdfBytes);
            }
            finally
            {
                try
                {
                    if (Directory.Exists(tempRoot))
                        Directory.Delete(tempRoot, true);
                }
                catch
                {
                }
            }
        }

        public virtual void OnPropertyChanged([CallerMemberName] string propertyName = "")
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }

    public class RelayCommand(Action execute, Func<bool>? canExecute = null) : ICommand
    {
        private readonly Action _execute = execute ?? throw new ArgumentNullException(nameof(execute));
        private readonly Func<bool> _canExecute = canExecute ?? (() => true);

        public event EventHandler? CanExecuteChanged;

        public bool CanExecute(object? parameter)
        {
            return _canExecute == null || _canExecute();
        }

        public void Execute(object? parameter)
        {
            _execute();
        }

        public void RaiseCanExecuteChanged()
        {
            CanExecuteChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    public class RelayCommand<T> : ICommand where T : class
    {
        private readonly Action<T?> _execute;
        private readonly Func<T?, bool>? _canExecute;

        public RelayCommand(Action<T?> execute, Func<T?, bool>? canExecute = null)
        {
            _execute = execute ?? throw new ArgumentNullException(nameof(execute));
            _canExecute = canExecute;
        }

        public event EventHandler? CanExecuteChanged;

        public bool CanExecute(object? parameter)
        {
            return _canExecute == null || _canExecute(parameter as T);
        }

        public void Execute(object? parameter)
        {
            _execute(parameter as T);
        }

        public void RaiseCanExecuteChanged()
        {
            CanExecuteChanged?.Invoke(this, EventArgs.Empty);
        }
    }
}
