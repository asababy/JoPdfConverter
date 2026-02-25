using System.ComponentModel;
using System.Runtime.CompilerServices;
using ExcelToPdfConverter.ViewModels;

namespace ExcelToPdfConverter
{
    /// <summary>
    /// 简化的主窗口ViewModel - 只做框架，业务逻辑委托给专门的ViewModel
    /// </summary>
    public class MainWindowViewModel : INotifyPropertyChanged
    {
        private ConversionViewModel _ConversionViewModel = null!;

        public ConversionViewModel ConversionViewModel 
        { 
            get => _ConversionViewModel;
            set
            {
                _ConversionViewModel = value;
                OnPropertyChanged();
            }
        }

        public MainWindowViewModel()
        {
            ConversionViewModel = new ConversionViewModel();
        }

        public event PropertyChangedEventHandler? PropertyChanged;

        public virtual void OnPropertyChanged([CallerMemberName] string propertyName = "")
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }
}
