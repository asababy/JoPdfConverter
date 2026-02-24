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
        // 在字段声明时为 _excelFilePath、_statusMessage、_generatedPdfBase64 提供默认值，避免 CS8618 警告
        private string _excelFilePath = string.Empty;
        private string _statusMessage = string.Empty;
        private bool _isGenerating;
        private double _progressValue;
        private string _generatedPdfBase64 = string.Empty;

        public event PropertyChangedEventHandler? PropertyChanged;

        public ICommand SelectExcelFileCommand { get; }
        public ICommand GeneratePdfCommand { get; }
        public ICommand SavePdfCommand { get; }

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
        public bool CanSavePdf => !string.IsNullOrEmpty(_generatedPdfBase64);

        public MainWindowViewModel()
        {
            SelectExcelFileCommand = new RelayCommand(SelectExcelFile);
            GeneratePdfCommand = new RelayCommand(GeneratePdf, () => CanGeneratePdf);
            SavePdfCommand = new RelayCommand(SavePdf, () => CanSavePdf);
        }

        // 添加一个方法来刷新命令状态
        public void RefreshCommands()
        {
            ((RelayCommand)GeneratePdfCommand).RaiseCanExecuteChanged();
            ((RelayCommand)SavePdfCommand).RaiseCanExecuteChanged();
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

        private async void GeneratePdf()
        {
            try
            {
                IsGenerating = true;
                ProgressValue = 0;
                StatusMessage = "正在生成CS代码...";

                // 确保在开始生成前刷新命令状态
                RefreshCommands();

                // 模拟进度更新
                var progress = new Progress<double>(value =>
                {
                    ProgressValue = value;
                });

                // 读取Excel文件
                byte[] excelBytes = File.ReadAllBytes(ExcelFilePath);
                await UpdateProgress(progress, 20);

                // 解析Excel模板
                var parser = new ExcelParser();
                var templateData = parser.ParseExcelTemplate(excelBytes);
                await UpdateProgress(progress, 40);

                // 生成示例数据
                var model = GenerateSampleData();
                await UpdateProgress(progress, 60);

                // 生成PDF (用于验证)
                var generator = new PdfGenerator();
                _generatedPdfBase64 = generator.GeneratePdf(templateData, model);
                await UpdateProgress(progress, 80);

                // 生成CS代码
                var analyzer = new TemplateAnalyzer();
                string generatedCode = analyzer.GenerateQuestPdfCode(templateData);
                await UpdateProgress(progress, 90);

                // 保存生成的CS代码到临时文件
                string codeFilePath = Path.Combine(Path.GetTempPath(), "GeneratedPdfCode.cs");
                File.WriteAllText(codeFilePath, generatedCode);

                StatusMessage = $"CS代码生成成功！保存到: {codeFilePath}";
                MessageBox.Show($"CS代码生成成功！\n代码文件保存到: {codeFilePath}\n\n现在可以点击'生成真正的PDF'按钮来生成PDF文件。", "成功", MessageBoxButton.OK, MessageBoxImage.Information);

                OnPropertyChanged(nameof(CanSavePdf));
                RefreshCommands();
            }
            catch (Exception ex)
            {
                StatusMessage = $"Error: {ex.Message}";
                MessageBox.Show($"Error generating CS code: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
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

        private ExcelToPdfConverter.Core.Models.DataObject GenerateSampleData()
        {
            var model = new ExcelToPdfConverter.Core.Models.DataObject();

            // 固定数据 - 根据你的Excel模板中的占位符
            model.FixedData = new Dictionary<string, object>
            {
                { "G", "PT 印尼 Certi质量品牌产品" },
                { "T", "华青 ficat 证明名称" },
                { "CompanyName", "Chin 铝业" },
                { "TotalBundles", "100" },
                { "TotalWeight", "5000.00" },
                { "Grade", "A1" },
                { "ReportDate", DateTime.Now.ToString("yyyy-MM-dd") },
                { "CertNo", "CERT-2024-001" }
            };

            // 动态数据 - 根据你的Excel模板
            model.DynamicData = new List<Dictionary<string, object>>
            {
                new Dictionary<string, object>
                {
                    { "BatchNo", "BATCH-001" },
                    { "BaleNumber", "B001" },
                    { "BlockCount", "44" },
                    { "Weight", "120.50" },
                    { "Si", "0.12" },
                    { "Fe", "0.35" },
                    { "Zn", "0.02" },
                    { "Ga", "0.01" },
                    { "V", "0.08" },
                    { "Cr", "0.15" },
                    { "Cu", "0.05" }
                },
                new Dictionary<string, object>
                {
                    { "BatchNo", "BATCH-002" },
                    { "BaleNumber", "B002" },
                    { "BlockCount", "44" },
                    { "Weight", "118.75" },
                    { "Si", "0.11" },
                    { "Fe", "0.33" },
                    { "Zn", "0.03" },
                    { "Ga", "0.01" },
                    { "V", "0.07" },
                    { "Cr", "0.14" },
                    { "Cu", "0.04" }
                }
            };

            return model;
        }

        private void SavePdf()
        {
            if (string.IsNullOrEmpty(_generatedPdfBase64))
            {
                MessageBox.Show("请先生成CS代码！", "提示", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var saveFileDialog = new Microsoft.Win32.SaveFileDialog
            {
                Filter = "PDF Files|*.pdf",
                Title = "保存生成的PDF",
                FileName = $"Generated_{DateTime.Now:yyyyMMdd_HHmmss}.pdf"
            };

            if (saveFileDialog.ShowDialog() == true)
            {
                try
                {
                    byte[] pdfBytes = Convert.FromBase64String(_generatedPdfBase64);
                    File.WriteAllBytes(saveFileDialog.FileName, pdfBytes);
                    StatusMessage = $"PDF保存成功: {saveFileDialog.FileName}";
                    MessageBox.Show("PDF生成并保存成功！", "成功", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                catch (Exception ex)
                {
                    StatusMessage = $"Error saving PDF: {ex.Message}";
                    MessageBox.Show($"Error saving PDF: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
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