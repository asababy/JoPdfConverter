using JoPdfConverter.Models.Core;

namespace JoPdfConverter.Core.Models
{
    public class WorkerConversionRequest
    {
        public string InputExcelPath { get; set; } = string.Empty;
        public string OutputPdfPath { get; set; } = string.Empty;
        public PdfLayoutOptions Layout { get; set; } = new();
        public bool SkipImages { get; set; }
    }

    public class WorkerConversionResponse
    {
        public bool Success { get; set; }
        public bool SkipImages { get; set; }
        public string ErrorMessage { get; set; } = string.Empty;
    }
}
