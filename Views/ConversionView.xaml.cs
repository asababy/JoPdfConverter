using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.IO;
using System.Linq;
using ExcelToPdfConverter.Core.Models;
using ExcelToPdfConverter.ViewModels;

namespace ExcelToPdfConverter.Views
{
    /// <summary>
    /// BatchConversionView.xaml 的交互逻辑
    /// </summary>
    public partial class BatchConversionView : UserControl
    {
        public BatchConversionView()
        {
            InitializeComponent();
        }

        private void Border_DragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                e.Effects = DragDropEffects.Copy;
                ((Border)sender).Background = System.Windows.Media.Brushes.LightBlue;
            }
            else
            {
                e.Effects = DragDropEffects.None;
            }
        }

        private void Border_DragLeave(object sender, DragEventArgs e)
        {
            ((Border)sender).Background = System.Windows.Media.Brushes.White;
        }

        private void Border_DragOver(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                e.Effects = DragDropEffects.Copy;
            }
            else
            {
                e.Effects = DragDropEffects.None;
            }
        }

        private void Border_Drop(object sender, DragEventArgs e)
        {
            ((Border)sender).Background = System.Windows.Media.Brushes.White;
            
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files.Length > 0)
                {
                    var validFiles = files.Where(file => 
                    {
                        string extension = System.IO.Path.GetExtension(file).ToLower();
                        return extension == ".xlsx" || extension == ".xls";
                    }).ToArray();

                    if (validFiles.Length == 0)
                    {
                        MessageBox.Show("请拖入Excel文件 (.xlsx 或 .xls)", "文件格式错误", MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }

                    // 添加所有有效文件到批处理列表
                    if (DataContext is ConversionViewModel viewModel)
                    {
                        foreach (string file in validFiles)
                        {
                            if (!viewModel.BatchItems.Any(item => item.FilePath == file))
                            {
                                viewModel.BatchItems.Add(new BatchConversionItem
                                {
                                    FilePath = file,
                                    Status = ConversionStatus.Pending
                                });
                            }
                        }
                        
                        // 刷新UI状态和命令
                        viewModel.OnPropertyChanged(nameof(ConversionViewModel.CanGenerateBatch));
                        viewModel.RefreshCommands();
                        
                        if (validFiles.Length > 1)
                        {
                            MessageBox.Show($"已添加 {validFiles.Length} 个文件到批处理列表", "文件已添加", MessageBoxButton.OK, MessageBoxImage.Information);
                        }
                        else
                        {
                            // 单个文件也显示状态更新
                            viewModel.StatusMessage = $"已添加 1 个文件到批处理列表";
                        }
                    }
                }
            }
        }

        private void ListBox_DragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                e.Effects = DragDropEffects.Copy;
                ((ListBox)sender).Background = System.Windows.Media.Brushes.LightBlue;
            }
            else
            {
                e.Effects = DragDropEffects.None;
            }
        }

        private void ListBox_DragLeave(object sender, DragEventArgs e)
        {
            ((ListBox)sender).Background = System.Windows.Media.Brushes.Transparent;
        }

        private void ListBox_DragOver(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                e.Effects = DragDropEffects.Copy;
            }
            else
            {
                e.Effects = DragDropEffects.None;
            }
        }

        private void ListBox_Drop(object sender, DragEventArgs e)
        {
            ((ListBox)sender).Background = System.Windows.Media.Brushes.Transparent;
            
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files.Length > 0)
                {
                    var validFiles = files.Where(file => 
                    {
                        string extension = System.IO.Path.GetExtension(file).ToLower();
                        return extension == ".xlsx" || extension == ".xls";
                    }).ToArray();

                    if (validFiles.Length == 0)
                    {
                        MessageBox.Show("请拖入Excel文件 (.xlsx 或 .xls)", "文件格式错误", MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }

                    // 添加所有有效文件到批处理列表
                    if (DataContext is ConversionViewModel viewModel)
                    {
                        foreach (string file in validFiles)
                        {
                            if (!viewModel.BatchItems.Any(item => item.FilePath == file))
                            {
                                viewModel.BatchItems.Add(new BatchConversionItem
                                {
                                    FilePath = file,
                                    Status = ConversionStatus.Pending
                                });
                            }
                        }
                        
                        // 刷新UI状态和命令
                        viewModel.OnPropertyChanged(nameof(ConversionViewModel.CanGenerateBatch));
                        viewModel.RefreshCommands();
                        
                        if (validFiles.Length > 1)
                        {
                            MessageBox.Show($"已添加 {validFiles.Length} 个文件到批处理列表", "文件已添加", MessageBoxButton.OK, MessageBoxImage.Information);
                        }
                        else
                        {
                            // 单个文件也显示状态更新
                            viewModel.StatusMessage = $"已添加 1 个文件到批处理列表";
                        }
                    }
                }
            }
        }
    }
}
