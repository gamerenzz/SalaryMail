using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Mail;

namespace SalaryMail.Utils
{
    /// <summary>邮箱与数据的轻量校验工具。</summary>
    public static class Validator
    {
        /// <summary>
        /// 校验邮箱。比 MailboxAddress.TryParse 更严格：
        /// 能挡掉 "张三 &lt;zhangsan@x.com&gt;" 这类显示名写法造成的群发事故。
        /// </summary>
        public static bool IsValidEmail(string email)
        {
            if (string.IsNullOrWhiteSpace(email)) return false;

            email = email.Trim();
            if (email.Length > 254) return false;
            if (email.IndexOf(' ') >= 0) return false;
            if (email.Count(c => c == '@') != 1) return false;

            int at = email.IndexOf('@');
            string local = email.Substring(0, at);
            string domain = email.Substring(at + 1);

            if (local.Length == 0 || local.Length > 64) return false;
            if (domain.Length == 0 || domain.IndexOf('.') < 0) return false;
            if (domain.StartsWith(".") || domain.EndsWith(".")) return false;

            try
            {
                var addr = new MailAddress(email);
                return string.Equals(addr.Address, email, StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        /// <summary>把一列里可能存在的多个邮箱（逗号/分号/空格分隔）拆开并去重。</summary>
        public static List<string> SplitEmails(string raw)
        {
            var result = new List<string>();
            if (string.IsNullOrWhiteSpace(raw)) return result;

            foreach (string part in raw.Split(new[] { ';', ',', ' ', '\r', '\n', '\t' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string e = part.Trim();
                if (e.Length == 0) continue;
                if (!result.Any(x => string.Equals(x, e, StringComparison.OrdinalIgnoreCase)))
                {
                    result.Add(e);
                }
            }
            return result;
        }

        /// <summary>为日志脱敏：zhangsan@example.com → z***n@example.com</summary>
        public static string MaskEmail(string email)
        {
            if (string.IsNullOrWhiteSpace(email)) return string.Empty;
            int at = email.IndexOf('@');
            if (at <= 0) return "***";
            string local = email.Substring(0, at);
            string domain = email.Substring(at);
            if (local.Length <= 2) return local.Substring(0, 1) + "***" + domain;
            return local.Substring(0, 1) + "***" + local.Substring(local.Length - 1) + domain;
        }
    }
}
