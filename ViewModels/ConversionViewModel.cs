using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using ExcelToPdfConverter.Core;
using ExcelToPdfConverter.Core.Models;
using ExcelToPdfConverter.Services;

namespace ExcelToPdfConverter.ViewModels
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
        private PdfPageMode _pageMode = PdfPageMode.ContentSize;
        private PdfOrientation _orientation = PdfOrientation.Landscape;
        private PdfPageSizeName _pageSizeName = PdfPageSizeName.A4;
        private bool _centerContent = true;
        private bool _showPageNumbers = false;  // ContentSize模式下默认关闭页码
        private float _marginTop = 10f;  // 减小边距
        private float _marginBottom = 10f;
        private float _marginLeft = 5f;
        private float _marginRight = 5f;

        public event PropertyChangedEventHandler? PropertyChanged;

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
                // 当切换到ContentSize时，自动禁用页码显示
                if (value == PdfPageMode.ContentSize)
                {
                    ShowPageNumbers = false;
                }
            }
        }

        public PdfOrientation Orientation
        {
            get => _orientation;
            set
            {
                _orientation = value;
                OnPropertyChanged();
            }
        }

        public PdfPageSizeName PageSizeName
        {
            get => _pageSizeName;
            set
            {
                _pageSizeName = value;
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
                            Status = ConversionStatus.Pending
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
                                Orientation = _orientation,
                                // 只有在Fixed模式下才设置PageSizeName
                                PageSizeName = _pageMode == PdfPageMode.Fixed ? _pageSizeName : PdfPageSizeName.A4,
                                MarginTop = _marginTop,
                                MarginBottom = _marginBottom,
                                MarginLeft = _marginLeft,
                                MarginRight = _marginRight,
                                CenterContent = _centerContent,
                                ShowPageNumbers = _showPageNumbers
                            };

                            // 使用JoPdfService获取PDF Base64
                            string pdfBase64 = JoPdfService.ConvertExcelToPdfBase64(excelBytes, layout);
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
                            // 在UI线程更新错误状态
                            Application.Current.Dispatcher.Invoke(() =>
                            {
                                item.Status = ConversionStatus.Failed;
                                item.Progress = item.Progress > 0 ? item.Progress : 0; // 保持当前进度或设为0
                                item.ErrorMessage = ex.Message;
                                item.EndTime = DateTime.Now;
                                CompletedCount++;
                                
                                // 记录错误但继续处理其他文件
                                StatusMessage = $"处理 {item.FileName} 时出错: {ex.Message}";
                            });
                        }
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
