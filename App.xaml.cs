using System.IO;
using System.Text.Json;
using System.Windows;
using JoPdfConverter.Core.Models;
using JoPdfConverter.Services;
using Serilog;

namespace JoPdfConverter
{
    /// <summary>
    /// Interaction logic for App.xaml
    /// </summary>
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            try
            {
                string projectDir = GetProjectDirectory();
                string logPath = Path.Combine(projectDir, "logs", "app-.log");
                Directory.CreateDirectory(Path.GetDirectoryName(logPath)!);
                Log.Logger = new LoggerConfiguration()
                    .MinimumLevel.Debug()
                    .WriteTo.Console()
                    .WriteTo.File(logPath, 
                        rollingInterval: RollingInterval.Day,
                        retainedFileCountLimit: 7,
                        outputTemplate: "{Timestamp:yyyy-MM-dd HH:mm:ss.fff zzz} [{Level:u3}] {Message:lj}{NewLine}{Exception}")
                    .CreateLogger();
                Log.Information("应用程序启动");
                Log.Debug($"日志路径: {logPath}");
                Log.Debug($"项目目录: {projectDir}");
                Log.Debug($"运行目录: {AppDomain.CurrentDomain.BaseDirectory}");
           
                
                // 添加全局异常处理
                AppDomain.CurrentDomain.UnhandledException += (sender, args) =>
                {
                    var ex = args.ExceptionObject as Exception;
                    Log.Error(ex, "全局未处理异常");
                };
                
                DispatcherUnhandledException += (sender, args) =>
                {
                    Log.Error(args.Exception, "UI线程未处理异常");
                    args.Handled = true;
                };

                if (IsWorkerMode(e.Args))
                {
                    ExecuteWorkerMode(e.Args);
                    Shutdown(0);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"日志配置失败: {ex.Message}", "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            
            base.OnStartup(e);
        }

        private static bool IsWorkerMode(string[] args)
        {
            return args.Length >= 3 && args[0] == "--worker";
        }

        private static void ExecuteWorkerMode(string[] args)
        {
            string requestPath = args[1];
            string responsePath = args[2];

            var response = new WorkerConversionResponse();

            try
            {
                var requestJson = File.ReadAllText(requestPath);
                var request = JsonSerializer.Deserialize<WorkerConversionRequest>(requestJson)
                              ?? throw new InvalidOperationException("无法读取转换请求。");

                Log.Information("Worker模式开始处理，Input={InputExcelPath}, SkipImages={SkipImages}",
                    request.InputExcelPath, request.SkipImages);

                byte[] excelBytes = File.ReadAllBytes(request.InputExcelPath);
                byte[] pdfBytes = JoPdfService.ConvertExcelToPdfBytes(excelBytes, request.Layout, request.SkipImages);
                File.WriteAllBytes(request.OutputPdfPath, pdfBytes);

                response.Success = true;
                response.SkipImages = request.SkipImages;

                Log.Information("Worker模式处理完成，Output={OutputPdfPath}, SkipImages={SkipImages}",
                    request.OutputPdfPath, request.SkipImages);
            }
            catch (Exception ex)
            {
                response.Success = false;
                response.ErrorMessage = ex.ToString();
                Log.Error(ex, "Worker模式处理失败");
            }

            File.WriteAllText(responsePath, JsonSerializer.Serialize(response));
        }

        private string GetProjectDirectory()
        {
            // 将类型声明为 string?，允许其为 null
            string? currentDir = AppDomain.CurrentDomain.BaseDirectory;
            
            while (currentDir != null)
            {
                if (File.Exists(Path.Combine(currentDir, "JoPdfConverter.csproj")))
                {
                    return currentDir;
                }
                
                // 此处返回 null 是安全的，因为循环条件会处理它
                currentDir = Path.GetDirectoryName(currentDir);
            }
            
            return AppDomain.CurrentDomain.BaseDirectory;
        }

        protected override void OnExit(ExitEventArgs e)
        {
            Log.Information("应用程序退出");
            Log.CloseAndFlush();
            base.OnExit(e);
        }
    }
}
