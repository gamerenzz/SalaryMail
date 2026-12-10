using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using Newtonsoft.Json;

namespace SalaryMail.Models
{
    public enum MailSendState
    {
        None,
        Waiting,
        Running,
        Success,
        Warn,
        Error
    }

    public class ColumnSetting
    {
        public string Name { get; set; }
        public bool Used { get; set; }
    }

    public class SmtpConfig
    {
        public string Host { get; set; } = string.Empty;
        public int Port { get; set; } = 465;
        public string FromName { get; set; } = "人事部";
        public string User { get; set; } = string.Empty;
        public string EncryptedPassword { get; set; } = string.Empty;
        public double IntervalSeconds { get; set; } = 1.5;
        public bool IgnoreSslErrors { get; set; } = false;
        public List<ColumnSetting> Cells { get; set; } = new List<ColumnSetting>();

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
                    return string.Empty;
                }
            }
            set
            {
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

    public class EmployeeRecord
    {
        public int Index { get; set; }
        public MailSendState State { get; set; } = MailSendState.None;
        public string StatusMessage { get; set; } = string.Empty;
        public Dictionary<string, string> Fields { get; set; } = new Dictionary<string, string>();
    }

    public class CacheData
    {
        public List<string> Columns { get; set; } = new List<string>();
        public List<EmployeeRecord> Employees { get; set; } = new List<EmployeeRecord>();
    }

    public static class LocalStorage
    {
        private static readonly string AppDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "SalaryMail");

        private static readonly string ConfigPath = Path.Combine(AppDir, "config.json");
        private static readonly string CachePath = Path.Combine(AppDir, "cache.json");

        private static void EnsureDir()
        {
            if (!Directory.Exists(AppDir))
            {
                Directory.CreateDirectory(AppDir);
            }
        }

        public static SmtpConfig LoadConfig()
        {
            try
            {
                if (File.Exists(ConfigPath))
                {
                    string json = File.ReadAllText(ConfigPath, Encoding.UTF8);
                    var cfg = JsonConvert.DeserializeObject<SmtpConfig>(json);
                    if (cfg != null)
                    {
                        if (cfg.Cells == null) cfg.Cells = new List<ColumnSetting>();
                        return cfg;
                    }
                }
            }
            catch { }
            return new SmtpConfig();
        }

        public static void SaveConfig(SmtpConfig cfg)
        {
            EnsureDir();
            string json = JsonConvert.SerializeObject(cfg, Formatting.Indented);
            File.WriteAllText(ConfigPath, json, Encoding.UTF8);
        }

        public static bool CacheExists()
        {
            return File.Exists(CachePath);
        }

        public static CacheData LoadCache()
        {
            try
            {
                if (File.Exists(CachePath))
                {
                    string json = File.ReadAllText(CachePath, Encoding.UTF8);
                    var data = JsonConvert.DeserializeObject<CacheData>(json);
                    if (data != null) return data;
                }
            }
            catch { }
            return null;
        }

        public static void SaveCache(CacheData data)
        {
            EnsureDir();
            string json = JsonConvert.SerializeObject(data, Formatting.Indented);
            File.WriteAllText(CachePath, json, Encoding.UTF8);
        }

        public static void ClearCache()
        {
            if (File.Exists(CachePath))
            {
                File.Delete(CachePath);
            }
        }
    }
}
