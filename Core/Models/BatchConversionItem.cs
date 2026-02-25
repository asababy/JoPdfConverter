using System;
using System.ComponentModel;
using System.Runtime.CompilerServices;

namespace ExcelToPdfConverter.Core.Models
{
    public class BatchConversionItem : INotifyPropertyChanged
    {
        private ConversionStatus _status = ConversionStatus.Pending;
        private double _progress = 0;

        public string FilePath { get; set; } = string.Empty;
        public string FileName => System.IO.Path.GetFileName(FilePath);
        
        public ConversionStatus Status
        {
            get => _status;
            set
            {
                _status = value;
                OnPropertyChanged();
            }
        }
        
        public string OutputPath { get; set; } = string.Empty;
        public string ErrorMessage { get; set; } = string.Empty;
        public DateTime? StartTime { get; set; }
        public DateTime? EndTime { get; set; }
        public TimeSpan? ProcessingTime => StartTime.HasValue && EndTime.HasValue ? EndTime.Value - StartTime.Value : null;
        
        public double Progress
        {
            get => _progress;
            set
            {
                _progress = value;
                OnPropertyChanged();
            }
        }

        public event PropertyChangedEventHandler? PropertyChanged;

        protected virtual void OnPropertyChanged([CallerMemberName] string propertyName = "")
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }

    public enum ConversionStatus
    {
        Pending,
        Processing,
        Completed,
        Failed,
        Skipped
    }
}
