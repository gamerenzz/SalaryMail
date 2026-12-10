using System;
using System.IO;
using System.Text;
using Newtonsoft.Json;

namespace SalaryMail.Utils
{
    /// <summary>
    /// 每日发送计数（跨进程持久化）。
    /// QQ/163/企业邮箱普遍有"每天最多 200~500 封"的硬限制，
    /// 超额后会被服务端直接封禁，这里做本地软限流保护。
    /// </summary>
    public static class DailyQuota
    {
        private sealed class QuotaFile
        {
            public string Date { get; set; }
            public int Count { get; set; }
        }

        private static string Path_
        {
            get { return System.IO.Path.Combine(Models.LocalStorage.AppDir, "quota.json"); }
        }

        private static QuotaFile Load()
        {
            try
            {
                if (File.Exists(Path_))
                {
                    var q = JsonConvert.DeserializeObject<QuotaFile>(File.ReadAllText(Path_, Encoding.UTF8));
                    if (q != null && q.Date == DateTime.Now.ToString("yyyy-MM-dd")) return q;
                }
            }
            catch { }
            return new QuotaFile { Date = DateTime.Now.ToString("yyyy-MM-dd"), Count = 0 };
        }

        public static int TodayCount { get { return Load().Count; } }

        public static void Increment(int n = 1)
        {
            try
            {
                var q = Load();
                q.Count += n;
                Directory.CreateDirectory(System.IO.Path.GetDirectoryName(Path_));
                File.WriteAllText(Path_, JsonConvert.SerializeObject(q), new UTF8Encoding(false));
            }
            catch { }
        }
    }
}
