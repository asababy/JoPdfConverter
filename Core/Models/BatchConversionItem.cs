using System;
using System.ComponentModel;
using System.Runtime.CompilerServices;

namespace JoPdfConverter.Core.Models
{
    public class BatchConversionItem : INotifyPropertyChanged
    {
        private ConversionStatus _status = ConversionStatus.Pending;
        private double _progress = 0;
        private string _detailText = string.Empty;
        private DateTime? _startTime;
        private DateTime? _endTime;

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
        public DateTime? StartTime
        {
            get => _startTime;
            set
            {
                _startTime = value;
                OnPropertyChanged();
                OnPropertyChanged(nameof(ProcessingTime));
            }
        }

        public DateTime? EndTime
        {
            get => _endTime;
            set
            {
                _endTime = value;
                OnPropertyChanged();
                OnPropertyChanged(nameof(ProcessingTime));
            }
        }

        public TimeSpan? ProcessingTime => StartTime.HasValue && EndTime.HasValue ? EndTime.Value - StartTime.Value : null;

        public string DetailText
        {
            get => _detailText;
            set
            {
                _detailText = value;
                OnPropertyChanged();
            }
        }
        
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

        public void UpdateElapsedDisplay(TimeSpan elapsed, string? prefix = null)
        {
            DetailText = string.IsNullOrWhiteSpace(prefix)
                ? $"已耗时 {elapsed:mm\\:ss}"
                : $"{prefix} | 已耗时 {elapsed:mm\\:ss}";
        }

        public void ClearDetailText()
        {
            DetailText = string.Empty;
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
