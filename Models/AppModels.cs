using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using Newtonsoft.Json;

namespace SalaryMail.Models
{
    /// <summary>单条工资记录的发送状态。</summary>
    public enum MailSendState
    {
        None = 0,
        Waiting,
        Running,
        Success,
        Warn,
        Error
    }

    /// <summary>表格列设置：是否显示在邮件正文 / 是否为收件人列。</summary>
    public class ColumnSetting
    {
        public string Name { get; set; }
        public bool Used { get; set; }
        /// <summary>仅作为抄送或密送收件人使用，不作为正文显示列。</summary>
        public bool IsRecipient { get; set; }
    }

    /// <summary>SMTP 与业务配置（整体序列化到 config.json）。</summary>
    public class SmtpConfig
    {
        // ---------- 服务器 ----------
        public string Host { get; set; } = string.Empty;
        public int Port { get; set; } = 465;
        public string FromName { get; set; } = "人事部";
        public string User { get; set; } = string.Empty;
        public string EncryptedPassword { get; set; } = string.Empty;
        public bool IgnoreSslErrors { get; set; } = false;
        public int SendTimeoutSeconds { get; set; } = 20;

        // ---------- 发送节流与重试 ----------
        public double IntervalSeconds { get; set; } = 1.5;
        public int RetryTimes { get; set; } = 2;
        public double RetryDelaySeconds { get; set; } = 5;
        /// <summary>每日发送上限，0 表示不限制。</summary>
        public int DailyQuota { get; set; } = 0;
        /// <summary>每发送多少封暂停一次，0 表示不分组。</summary>
        public int BatchSize { get; set; } = 0;
        public int BatchPauseSeconds { get; set; } = 60;

        // ---------- 数据列约定 ----------
        public string EmailColumn { get; set; } = "邮箱";
        public string NameColumn { get; set; } = "姓名";
        public string CcColumn { get; set; } = string.Empty;
        public bool UseBcc { get; set; } = false;
        public List<ColumnSetting> Cells { get; set; } = new List<ColumnSetting>();

        // ---------- 内容与行为 ----------
        public string SubjectTemplate { get; set; } = "{yyyy}年{M}月工资条";
        public bool PreviewBeforeSend { get; set; } = false;
        public bool SaveLog { get; set; } = true;
        public int LastSheetIndex { get; set; } = 0;

        /// <summary>DPAPI 解密失败时置位（不序列化），用于提示用户重新输入授权码。</summary>
        [JsonIgnore]
        public bool PasswordDecryptFailed { get; private set; }

        /// <summary>明文密码，仅存在于内存；落盘时始终是 DPAPI 密文。</summary>
        [JsonIgnore]
        public string Password
        {
            get
            {
                if (string.IsNullOrEmpty(EncryptedPassword)) return string.Empty;
                try
                {
                    byte[] raw = Convert.FromBase64String(EncryptedPassword);
                    byte[] dec = ProtectedData.Unprotect(raw, null, DataProtectionScope.CurrentUser);
                    return Encoding.UTF8.GetString(dec);
                }
                catch
                {
                    PasswordDecryptFailed = true;
                    return string.Empty;
                }
            }
            set
            {
                PasswordDecryptFailed = false;
                if (string.IsNullOrEmpty(value))
                {
                    EncryptedPassword = string.Empty;
                    return;
                }
                byte[] raw = Encoding.UTF8.GetBytes(value);
                byte[] enc = ProtectedData.Protect(raw, null, DataProtectionScope.CurrentUser);
                EncryptedPassword = Convert.ToBase64String(enc);
            }
        }
    }

    /// <summary>一行工资数据。</summary>
    public class EmployeeRecord
    {
        public int Index { get; set; }
        public MailSendState State { get; set; } = MailSendState.None;
        public string StatusMessage { get; set; } = string.Empty;
        public int RetryCount { get; set; }
        public string SentAt { get; set; } = string.Empty;
        public Dictionary<string, string> Fields { get; set; } = new Dictionary<string, string>();
    }

    /// <summary>断点续发缓存。</summary>
    public class CacheData
    {
        public string SourceFile { get; set; } = string.Empty;
        public string SheetName { get; set; } = string.Empty;
        public string CreatedAt { get; set; } = string.Empty;
        public string Subject { get; set; } = string.Empty;
        public string MailHead { get; set; } = string.Empty;
        public List<string> Columns { get; set; } = new List<string>();
        public List<EmployeeRecord> Employees { get; set; } = new List<EmployeeRecord>();
    }

    /// <summary>本地存储：配置 + 缓存 + 日志目录。</summary>
    public static class LocalStorage
    {
        public static readonly string AppDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "SalaryMail");

        public static string ConfigPath { get { return Path.Combine(AppDir, "config.json"); } }
        public static string CachePath { get { return Path.Combine(AppDir, "cache.json"); } }
        public static string LogDir { get { return Path.Combine(AppDir, "logs"); } }

        private static void EnsureDir()
        {
            if (!Directory.Exists(AppDir)) Directory.CreateDirectory(AppDir);
        }

        private static void EnsureDir(string dir)
        {
            if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
        }

        /// <summary>原子写：先写临时文件再替换，避免断电/崩溃写出半截 JSON。</summary>
        private static void WriteAllTextAtomic(string path, string content)
        {
            EnsureDir();
            string tmp = path + ".tmp";
            File.WriteAllText(tmp, content, new UTF8Encoding(false));
            if (File.Exists(path))
            {
                string bak = path + ".bak";
                try
                {
                    if (File.Exists(bak)) File.Delete(bak);
                    File.Replace(tmp, path, bak);
                }
                catch
                {
                    // 某些网络盘/只读介质不支持 Replace，退化为覆盖
                    File.Copy(tmp, path, true);
                    File.Delete(tmp);
                }
            }
            else
            {
                File.Move(tmp, path);
            }
        }

        private static string ReadAllTextSafe(string path)
        {
            if (!File.Exists(path)) return null;
            return File.ReadAllText(path, Encoding.UTF8);
        }

        public static SmtpConfig LoadConfig()
        {
            foreach (string path in new[] { ConfigPath, ConfigPath + ".bak" })
            {
                string json = null;
                try { json = ReadAllTextSafe(path); }
                catch { }
                if (string.IsNullOrWhiteSpace(json)) continue;

                try
                {
                    var cfg = JsonConvert.DeserializeObject<SmtpConfig>(json);
                    if (cfg != null)
                    {
                        if (cfg.Cells == null) cfg.Cells = new List<ColumnSetting>();
                        if (string.IsNullOrWhiteSpace(cfg.EmailColumn)) cfg.EmailColumn = "邮箱";
                        if (cfg.RetryTimes < 0) cfg.RetryTimes = 0;
                        if (cfg.Port <= 0) cfg.Port = 465;
                        return cfg;
                    }
                }
                catch (Exception ex)
                {
                    Utils.LogHelper.Warn("配置文件解析失败：" + path, ex);
                    // 损坏的配置留档，避免用户反复踩同一个坑
                    try { File.Copy(path, path + ".corrupt", true); } catch { }
                }
            }
            return new SmtpConfig();
        }

        public static bool SaveConfig(SmtpConfig cfg)
        {
            try
            {
                WriteAllTextAtomic(ConfigPath, JsonConvert.SerializeObject(cfg, Formatting.Indented));
                return true;
            }
            catch (Exception ex)
            {
                Utils.LogHelper.Error("保存配置失败", ex);
                return false;
            }
        }

        public static bool CacheExists()
        {
            return File.Exists(CachePath);
        }

        public static CacheData LoadCache()
        {
            foreach (string path in new[] { CachePath, CachePath + ".bak" })
            {
                try
                {
                    string json = ReadAllTextSafe(path);
                    if (string.IsNullOrWhiteSpace(json)) continue;
                    var data = JsonConvert.DeserializeObject<CacheData>(json);
                    if (data != null && data.Employees != null) return data;
                }
                catch (Exception ex)
                {
                    Utils.LogHelper.Warn("缓存解析失败：" + path, ex);
                }
            }
            return null;
        }

        public static bool SaveCache(CacheData data)
        {
            try
            {
                WriteAllTextAtomic(CachePath, JsonConvert.SerializeObject(data, Formatting.Indented));
                return true;
            }
            catch (Exception ex)
            {
                Utils.LogHelper.Error("保存缓存失败", ex);
                return false;
            }
        }

        public static void ClearCache()
        {
            try
            {
                if (File.Exists(CachePath)) File.Delete(CachePath);
                if (File.Exists(CachePath + ".bak")) File.Delete(CachePath + ".bak");
            }
            catch (Exception ex)
            {
                Utils.LogHelper.Warn("清除缓存失败", ex);
            }
        }
    }
}
