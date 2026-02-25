using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.IO;
using System.Linq;

namespace ExcelToPdfConverter
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        public MainWindow()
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
                    string file = files[0];
                    string extension = System.IO.Path.GetExtension(file).ToLower();
                    
                    if (extension == ".xlsx" || extension == ".xls")
                    {
                        // 通过ViewModel设置文件路径
                        if (DataContext is MainWindowViewModel viewModel)
                        {
                            viewModel.ExcelFilePath = file;
                        }
                    }
                    else
                    {
                        MessageBox.Show("请拖入Excel文件 (.xlsx 或 .xls)", "文件格式错误", MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                }
            }
        }
    }
}