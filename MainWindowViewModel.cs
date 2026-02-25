using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Input;
using ExcelToPdfConverter.Core;
using ExcelToPdfConverter.Core.Models;

namespace ExcelToPdfConverter
{
    public class MainWindowViewModel : INotifyPropertyChanged
    {
        // 在字段声明时为 _excelFilePath、_statusMessage 提供默认值，避免 CS8618 警告
        private string _excelFilePath = string.Empty;
        private string _statusMessage = string.Empty;
        private bool _isGenerating;
        private double _progressValue;
        private string _outputFolderPath = string.Empty;

        public event PropertyChangedEventHandler? PropertyChanged;

        public ICommand SelectExcelFileCommand { get; }
        public ICommand GeneratePdfCommand { get; }
        public ICommand SelectOutputFolderCommand { get; }

        public string ExcelFilePath
        {
            get => _excelFilePath;
            set
            {
                _excelFilePath = value;
                OnPropertyChanged();
                OnPropertyChanged(nameof(CanGeneratePdf)); // 添加这行
            }
        }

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
                OnPropertyChanged(nameof(CanGeneratePdf)); // 添加这行
            }
        }

        public double ProgressValue
        {
            get => _progressValue;
            set
            {
                _progressValue = value;
                OnPropertyChanged();
            }
        }

        public bool CanGeneratePdf => !string.IsNullOrEmpty(ExcelFilePath) && File.Exists(ExcelFilePath) && !IsGenerating;

        public MainWindowViewModel()
        {
            SelectExcelFileCommand = new RelayCommand(SelectExcelFile);
            GeneratePdfCommand = new RelayCommand(GeneratePdf, () => CanGeneratePdf);
            SelectOutputFolderCommand = new RelayCommand(SelectOutputFolder);
            
            // 设置默认输出文件夹为桌面
            OutputFolderPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "Excel转PDF输出");
        }

        // 添加一个方法来刷新命令状态
        public void RefreshCommands()
        {
            ((RelayCommand)GeneratePdfCommand).RaiseCanExecuteChanged();
        }

        private void SelectExcelFile()
        {
            var openFileDialog = new Microsoft.Win32.OpenFileDialog
            {
                Filter = "Excel Files|*.xlsx;*.xls",
                Title = "Select Excel Template"
            };

            if (openFileDialog.ShowDialog() == true)
            {
                ExcelFilePath = openFileDialog.FileName;
                StatusMessage = $"Selected file: {Path.GetFileName(ExcelFilePath)}";
                
                // 调试信息
                bool fileExists = File.Exists(ExcelFilePath);
                StatusMessage += $" | File exists: {fileExists} | IsGenerating: {IsGenerating} | CanGenerate: {CanGeneratePdf}";
                
                OnPropertyChanged(nameof(CanGeneratePdf));
                RefreshCommands(); // 添加这行
            }
        }

        private void SelectOutputFolder()
        {
            // 使用OpenFileDialog模拟文件夹选择
            var openFileDialog = new Microsoft.Win32.OpenFileDialog
            {
                Filter = "文件夹|*.*",
                Title = "选择PDF输出文件夹",
                CheckFileExists = false,
                CheckPathExists = true,
                FileName = OutputFolderPath
            };

            // 如果用户选择了"文件"，实际上获取的是文件夹路径
            if (openFileDialog.ShowDialog() == true)
            {
                string selectedPath = openFileDialog.FileName;
                if (Directory.Exists(selectedPath))
                {
                    OutputFolderPath = selectedPath;
                    StatusMessage = $"PDF输出文件夹已设置为: {OutputFolderPath}";
                }
            }
        }

        private async void GeneratePdf()
        {
            try
            {
                IsGenerating = true;
                ProgressValue = 0;
                StatusMessage = "正在生成PDF...";

                // 确保在开始生成前刷新命令状态
                RefreshCommands();

                // 模拟进度更新
                var progress = new Progress<double>(value =>
                {
                    ProgressValue = value;
                });

                // 读取Excel文件
                byte[] excelBytes = File.ReadAllBytes(ExcelFilePath);
                await UpdateProgress(progress, 30);

                // 解析Excel模板
                var parser = new ExcelParser();
                var templateData = parser.ParseExcelTemplate(excelBytes);
                await UpdateProgress(progress, 60);

                // 生成PDF（直接转换，无需数据）
                var generator = new PdfGenerator();
                string pdfBase64 = generator.GeneratePdf(templateData);
                await UpdateProgress(progress, 90);

                // 确保输出文件夹存在
                if (!Directory.Exists(OutputFolderPath))
                {
                    Directory.CreateDirectory(OutputFolderPath);
                }

                // 生成PDF文件名
                string excelFileName = Path.GetFileNameWithoutExtension(ExcelFilePath);
                string pdfFileName = $"{excelFileName}_{DateTime.Now:yyyyMMdd_HHmmss}.pdf";
                string pdfFilePath = Path.Combine(OutputFolderPath, pdfFileName);

                // 保存PDF文件
                byte[] pdfBytes = Convert.FromBase64String(pdfBase64);
                File.WriteAllBytes(pdfFilePath, pdfBytes);
                await UpdateProgress(progress, 100);

                StatusMessage = $"PDF文件已成功保存到: {pdfFilePath}";
                MessageBox.Show($"PDF文件已成功生成并保存！\n文件位置: {pdfFilePath}", "成功", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                StatusMessage = $"Error: {ex.Message}";
                MessageBox.Show($"Error generating PDF: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                IsGenerating = false;
                RefreshCommands(); // 确保在生成结束后刷新命令状态
            }
        }

        private async System.Threading.Tasks.Task UpdateProgress(IProgress<double> progress, double value)
        {
            await System.Threading.Tasks.Task.Delay(100);
            progress.Report(value);
        }

        protected virtual void OnPropertyChanged([CallerMemberName] string propertyName = "")
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }

    public class RelayCommand : ICommand
    {
        private readonly Action _execute;
        private readonly Func<bool> _canExecute;

        public event EventHandler? CanExecuteChanged;

        public RelayCommand(Action execute, Func<bool>? canExecute = null)
        {
            _execute = execute ?? throw new ArgumentNullException(nameof(execute));
            _canExecute = canExecute ?? (() => true);
        }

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
}