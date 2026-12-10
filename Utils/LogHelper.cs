using System;
using System.Diagnostics;
using System.IO;
using System.Text;

namespace SalaryMail.Utils
{
    /// <summary>
    /// 极简本地日志：按天滚动，保留最近 30 天。
    /// 全部写入 %AppData%\SalaryMail\logs，不联网、不上报。
    /// </summary>
    public static class LogHelper
    {
        private static readonly object Sync = new object();
        private const int KeepDays = 30;

        public static string LogDir
        {
            get { return Models.LocalStorage.LogDir; }
        }

        public static void Info(string message) { Write("INFO", message, null); }
        public static void Warn(string message, Exception ex = null) { Write("WARN", message, ex); }
        public static void Error(string message, Exception ex = null) { Write("ERROR", message, ex); }

        public static void Write(string level, string message, Exception ex)
        {
            try
            {
                lock (Sync)
                {
                    if (!Directory.Exists(LogDir)) Directory.CreateDirectory(LogDir);

                    string file = Path.Combine(LogDir, "app-" + DateTime.Now.ToString("yyyyMMdd") + ".log");
                    var sb = new StringBuilder();
                    sb.Append(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"))
                      .Append(" [").Append(level).Append("] ")
                      .Append(message);
                    if (ex != null)
                    {
                        sb.AppendLine();
                        sb.Append(ex);
                    }
                    sb.AppendLine();

                    File.AppendAllText(file, sb.ToString(), new UTF8Encoding(false));
                }
            }
            catch
            {
                // 日志失败绝不能影响主流程
            }
        }

        /// <summary>清理过期日志。</summary>
        public static void Cleanup()
        {
            try
            {
                if (!Directory.Exists(LogDir)) return;
                var limit = DateTime.Now.AddDays(-KeepDays);
                foreach (string f in Directory.GetFiles(LogDir, "app-*.log"))
                {
                    try
                    {
                        if (File.GetLastWriteTime(f) < limit) File.Delete(f);
                    }
                    catch { }
                }
            }
            catch { }
        }

        /// <summary>在资源管理器中打开日志目录。</summary>
        public static void OpenLogFolder()
        {
            try
            {
                if (!Directory.Exists(LogDir)) Directory.CreateDirectory(LogDir);
                Process.Start("explorer.exe", "\"" + LogDir + "\"");
            }
            catch (Exception ex)
            {
                Error("打开日志目录失败", ex);
            }
        }
    }
}
