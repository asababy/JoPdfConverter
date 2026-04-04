using System;
using System.IO;
using System.Threading.Tasks;
using JoPdfConverter.Core;
using JoPdfConverter.Core.Models;
using JoPdfConverter.Models.Core;
using Serilog;

namespace JoPdfConverter.Services
{
    /// <summary>
    /// Excel转PDF服务 - 提供简洁的API供外部调用
    /// </summary>
    public class JoPdfService
    {

        /// <summary>
        /// 将Excel文件转换为PDF（使用默认布局）
        /// </summary>
        /// <param name="excelFilePath">Excel文件路径</param>
        /// <param name="outputPdfPath">输出PDF文件路径</param>
        /// <returns>转换是否成功</returns>
        public static async Task<bool> ConvertExcelToPdfAsync(string excelFilePath, string outputPdfPath)
        {
            try
            {
                return await ConvertExcelToPdfAsync(excelFilePath, outputPdfPath, PdfLayoutOptions.Default);
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 将Excel文件转换为PDF（自定义布局）
        /// </summary>
        /// <param name="excelFilePath">Excel文件路径</param>
        /// <param name="outputPdfPath">输出PDF文件路径</param>
        /// <param name="layout">PDF布局选项</param>
        /// <returns>转换是否成功</returns>
        public static async Task<bool> ConvertExcelToPdfAsync(string excelFilePath, string outputPdfPath, PdfLayoutOptions layout)
        {
            try
            {
                // 读取Excel文件
                byte[] excelBytes = await File.ReadAllBytesAsync(excelFilePath);

                // 解析Excel模板
                var templateData = ExcelParser.ParseExcelTemplate(excelBytes);

                // 生成PDF
                var generator = new PdfGenerator();
                string pdfBase64 = generator.GeneratePdf(templateData, layout);

                // 保存PDF文件
                byte[] pdfBytes = Convert.FromBase64String(pdfBase64);
                await File.WriteAllBytesAsync(outputPdfPath, pdfBytes);

                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 将Excel文件转换为PDF并返回字节数组
        /// </summary>
        /// <param name="excelFilePath">Excel文件路径</param>
        /// <param name="layout">PDF布局选项，为null时使用默认布局</param>
        /// <returns>PDF字节数组</returns>
        public static async Task<byte[]> ConvertExcelToPdfBytesAsync(string excelFilePath, PdfLayoutOptions? layout = null)
        {
            try
            {
                // 读取Excel文件
                byte[] excelBytes = await File.ReadAllBytesAsync(excelFilePath);

                // 解析Excel模板
                var templateData = ExcelParser.ParseExcelTemplate(excelBytes);

                // 生成PDF
                var generator = new PdfGenerator();
                string pdfBase64 = generator.GeneratePdf(templateData, layout ?? PdfLayoutOptions.Default);

                // 返回PDF字节数组
                return Convert.FromBase64String(pdfBase64);
            }
            catch
            {
                throw;
            }
        }

        /// <summary>
        /// 将Excel字节数组转换为PDF字节数组
        /// </summary>
        /// <param name="excelBytes">Excel文件字节数组</param>
        /// <param name="layout">PDF布局选项，为null时使用默认布局</param>
        /// <returns>PDF字节数组</returns>
        public static byte[] ConvertExcelToPdfBytes(byte[] excelBytes, PdfLayoutOptions? layout = null, bool skipImages = false)
        {
            try
            {
                Log.Debug("开始转换Excel字节数组到PDF字节数组，布局模式: {PageMode}, SkipImages={SkipImages}",
                    layout?.PageMode ?? PdfLayoutOptions.Default.PageMode, skipImages);

                // 解析Excel模板
                var templateData = ExcelParser.ParseExcelTemplate(excelBytes, skipImages);
                Log.Debug("Excel解析完成，行数: {Rows}, 列数: {Cols}", templateData.Cells.Count, templateData.ColumnWidths.Count);

                // 生成PDF
                var generator = new PdfGenerator();
                string pdfBase64 = generator.GeneratePdf(templateData, layout ?? PdfLayoutOptions.Default);

                // 返回PDF字节数组
                return Convert.FromBase64String(pdfBase64);
            }
            catch (Exception ex)
            {
                Log.Error(ex, "Excel转PDF字节数组失败，布局模式: {PageMode}, SkipImages={SkipImages}",
                    layout?.PageMode ?? PdfLayoutOptions.Default.PageMode, skipImages);
                throw;
            }
        }

        /// <summary>
        /// 将Excel文件转换为PDF并返回base64字符串
        /// </summary>
        /// <param name="excelFilePath">Excel文件路径</param>
        /// <param name="layout">PDF布局选项，为null时使用默认布局</param>
        /// <returns>PDF base64字符串</returns>
        public static async Task<string> ConvertExcelToPdfBase64Async(string excelFilePath, PdfLayoutOptions? layout = null)
        {
            try
            {
                // 读取Excel文件
                byte[] excelBytes = await File.ReadAllBytesAsync(excelFilePath);

                // 解析Excel模板
                var templateData = ExcelParser.ParseExcelTemplate(excelBytes);

                // 生成PDF并返回base64字符串
                var generator = new PdfGenerator();
                return generator.GeneratePdf(templateData, layout ?? PdfLayoutOptions.Default);
            }
            catch
            {
                throw;
            }
        }

        /// <summary>
        /// 将Excel字节数组转换为PDF base64字符串
        /// </summary>
        /// <param name="excelBytes">Excel文件字节数组</param>
        /// <param name="layout">PDF布局选项，为null时使用默认布局</param>
        /// <returns>PDF base64字符串</returns>
        public static string ConvertExcelToPdfBase64(byte[] excelBytes, PdfLayoutOptions? layout = null, bool skipImages = false)
        {
            try
            {
                Log.Debug("开始转换Excel字节数组到PDF Base64，布局模式: {PageMode}, SkipImages={SkipImages}",
                    layout?.PageMode ?? PdfLayoutOptions.Default.PageMode, skipImages);

                // 解析Excel模板
                var templateData = ExcelParser.ParseExcelTemplate(excelBytes, skipImages);
                Log.Debug("Excel解析完成，行数: {Rows}, 列数: {Cols}", templateData.Cells.Count, templateData.ColumnWidths.Count);

                // 生成PDF并返回base64字符串
                var generator = new PdfGenerator();
                return generator.GeneratePdf(templateData, layout ?? PdfLayoutOptions.Default);
            }
            catch (Exception ex)
            {
                Log.Error(ex, "Excel转PDF Base64失败，布局模式: {PageMode}, SkipImages={SkipImages}",
                    layout?.PageMode ?? PdfLayoutOptions.Default.PageMode, skipImages);
                throw;
            }
        }

        /// <summary>
        /// 批量转换Excel文件为PDF并返回Base64结果
        /// </summary>
        /// <param name="excelFilePaths">Excel文件路径数组</param>
        /// <param name="layout">PDF布局选项，为null时使用默认布局</param>
        /// <param name="progress">进度报告</param>
        /// <returns>批量转换结果（包含Base64）</returns>
        public static async Task<BatchConversionBase64Result> ConvertBatchExcelToPdfBase64Async(
            string[] excelFilePaths, 
            PdfLayoutOptions? layout = null,
            IProgress<BatchConversionProgress>? progress = null)
        {
            var result = new BatchConversionBase64Result
            {
                TotalFiles = excelFilePaths.Length,
                StartTime = DateTime.Now
            };

            var layoutOptions = layout ?? PdfLayoutOptions.Default;

            for (int i = 0; i < excelFilePaths.Length; i++)
            {
                var excelFilePath = excelFilePaths[i];
                var fileName = Path.GetFileNameWithoutExtension(excelFilePath);

                try
                {
                    // 转换为base64
                    string pdfBase64 = await ConvertExcelToPdfBase64Async(excelFilePath, layoutOptions);
                    
                    result.SuccessfulFiles.Add(new BatchConversionItemResult
                    {
                        FileName = fileName + ".pdf",
                        OriginalPath = excelFilePath,
                        PdfBase64 = pdfBase64
                    });
                }
                catch (Exception ex)
                {
                    result.FailedFiles.Add(new BatchConversionFailedItem
                    {
                        FileName = Path.GetFileName(excelFilePath),
                        OriginalPath = excelFilePath,
                        Error = ex.Message
                    });
                }

                // 报告进度
                progress?.Report(new BatchConversionProgress
                {
                    CurrentFile = i + 1,
                    TotalFiles = excelFilePaths.Length,
                    SuccessfulCount = result.SuccessfulFiles.Count,
                    FailedCount = result.FailedFiles.Count,
                    CurrentFileName = Path.GetFileName(excelFilePath)
                });
            }

            result.EndTime = DateTime.Now;
            return result;
        }

        /// <summary>
        /// 批量转换Excel文件为PDF
        /// </summary>
        /// <param name="excelFilePaths">Excel文件路径数组</param>
        /// <param name="outputDirectory">输出目录</param>
        /// <param name="layout">PDF布局选项，为null时使用默认布局</param>
        /// <param name="progress">进度报告</param>
        /// <returns>转换结果统计</returns>
        public static async Task<BatchConversionResult> ConvertBatchExcelToPdfAsync(
            string[] excelFilePaths, 
            string outputDirectory, 
            PdfLayoutOptions? layout = null,
            IProgress<BatchConversionProgress>? progress = null)
        {
            var result = new BatchConversionResult
            {
                TotalFiles = excelFilePaths.Length,
                StartTime = DateTime.Now
            };

            var layoutOptions = layout ?? PdfLayoutOptions.Default;

            // 确保输出目录存在
            if (!Directory.Exists(outputDirectory))
            {
                Directory.CreateDirectory(outputDirectory);
            }

            for (int i = 0; i < excelFilePaths.Length; i++)
            {
                var excelFilePath = excelFilePaths[i];
                var fileName = Path.GetFileNameWithoutExtension(excelFilePath);
                var pdfFilePath = Path.Combine(outputDirectory, $"{fileName}.pdf");

                try
                {
                    var success = await ConvertExcelToPdfAsync(excelFilePath, pdfFilePath, layoutOptions);
                    
                    if (success)
                    {
                        result.SuccessfulFiles.Add(pdfFilePath);
                    }
                    else
                    {
                        result.FailedFiles.Add(excelFilePath);
                    }
                }
                catch
                {
                    result.FailedFiles.Add(excelFilePath);
                }

                // 报告进度
                progress?.Report(new BatchConversionProgress
                {
                    CurrentFile = i + 1,
                    TotalFiles = excelFilePaths.Length,
                    SuccessfulCount = result.SuccessfulFiles.Count,
                    FailedCount = result.FailedFiles.Count,
                    CurrentFileName = Path.GetFileName(excelFilePath)
                });
            }

            result.EndTime = DateTime.Now;
            return result;
        }
    }

    /// <summary>
    /// 批量转换结果（包含Base64）
    /// </summary>
    public class BatchConversionBase64Result
    {
        public int TotalFiles { get; set; }
        public List<BatchConversionItemResult> SuccessfulFiles { get; set; } = new();
        public List<BatchConversionFailedItem> FailedFiles { get; set; } = new();
        public DateTime StartTime { get; set; }
        public DateTime EndTime { get; set; }
        public TimeSpan Duration => EndTime - StartTime;
        public int SuccessfulCount => SuccessfulFiles.Count;
        public int FailedCount => FailedFiles.Count;
        public double SuccessRate => TotalFiles > 0 ? (double)SuccessfulCount / TotalFiles * 100 : 0;
    }

    /// <summary>
    /// 批量转换成功项目结果
    /// </summary>
    public class BatchConversionItemResult
    {
        public string FileName { get; set; } = string.Empty;
        public string OriginalPath { get; set; } = string.Empty;
        public string PdfBase64 { get; set; } = string.Empty;
        public int PdfSize => PdfBase64.Length;
    }

    /// <summary>
    /// 批量转换失败项目
    /// </summary>
    public class BatchConversionFailedItem
    {
        public string FileName { get; set; } = string.Empty;
        public string OriginalPath { get; set; } = string.Empty;
        public string Error { get; set; } = string.Empty;
    }

    /// <summary>
    /// 批量转换结果
    /// </summary>
    public class BatchConversionResult
    {
        public int TotalFiles { get; set; }
        public List<string> SuccessfulFiles { get; set; } = new();
        public List<string> FailedFiles { get; set; } = new();
        public DateTime StartTime { get; set; }
        public DateTime EndTime { get; set; }
        public TimeSpan Duration => EndTime - StartTime;
    }

    /// <summary>
    /// 批量转换进度
    /// </summary>
    public class BatchConversionProgress
    {
        public int CurrentFile { get; set; }
        public int TotalFiles { get; set; }
        public int SuccessfulCount { get; set; }
        public int FailedCount { get; set; }
        public string CurrentFileName { get; set; } = string.Empty;
        public double ProgressPercentage => TotalFiles > 0 ? (double)CurrentFile / TotalFiles * 100 : 0;
    }
}
