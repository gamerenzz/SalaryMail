using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Security.Authentication;
using AuthException = System.Security.Authentication.AuthenticationException;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using MailKit.Net.Smtp;
using MailKit.Security;
using MimeKit;
using SalaryMail.Models;
using SalaryMail.Utils;

namespace SalaryMail.Services
{
    public enum MailSendResult
    {
        Success,
        MissingAddress,
        InvalidAddress,
        Failed
    }

    public sealed class MailSendOutcome
    {
        public MailSendResult Result { get; set; }
        public string Message { get; set; }
        public int Attempts { get; set; }
    }

    /// <summary>
    /// 邮件正文模板：说明文字 + 表头只计算一次，逐条发送时只拼装数据行。
    /// 原版每封邮件都要重新遍历列、重新编码表头，几百封时纯属浪费。
    /// </summary>
    public sealed class MailTemplate
    {
        public string HeadHtml { get; set; }
        public string TitlesHtml { get; set; }
        public List<ColumnSetting> Columns { get; set; }
    }

    /// <summary>
    /// SMTP 连接包装：负责连接/认证复用，以及"断了能自愈"。
    /// 原版异常后只是 Disconnect，下一条又从头 Connect，遇到限流几乎必然连坐。
    /// </summary>
    internal sealed class SmtpConnection : IDisposable
    {
        private readonly SmtpConfig _cfg;
        private SmtpClient _client;

        public SmtpConnection(SmtpConfig cfg)
        {
            _cfg = cfg;
        }

        private static SecureSocketOptions GetSocketOptions(int port)
        {
            if (port == 465) return SecureSocketOptions.SslOnConnect;
            if (port == 587) return SecureSocketOptions.StartTls;
            return SecureSocketOptions.Auto;
        }

        private SmtpClient CreateClient()
        {
            var client = new SmtpClient
            {
                Timeout = Math.Max(5, _cfg.SendTimeoutSeconds) * 1000
            };
            if (_cfg.IgnoreSslErrors)
            {
                client.ServerCertificateValidationCallback = (s, c, h, e) => true;
            }
            return client;
        }

        public async Task EnsureConnectedAsync(CancellationToken token)
        {
            if (_client == null) _client = CreateClient();

            if (!_client.IsConnected)
            {
                await _client.ConnectAsync(_cfg.Host, _cfg.Port, GetSocketOptions(_cfg.Port), token).ConfigureAwait(false);
            }
            if (!_client.IsAuthenticated)
            {
                await _client.AuthenticateAsync(_cfg.User, _cfg.Password, token).ConfigureAwait(false);
            }
        }

        public async Task SendAsync(MimeMessage message, CancellationToken token)
        {
            await EnsureConnectedAsync(token).ConfigureAwait(false);
            await _client.SendAsync(message, token).ConfigureAwait(false);
        }

        public async Task DisconnectAsync()
        {
            try
            {
                if (_client != null && _client.IsConnected)
                {
                    await _client.DisconnectAsync(true).ConfigureAwait(false);
                }
            }
            catch { }
        }

        public void Dispose()
        {
            try { if (_client != null) _client.Dispose(); } catch { }
            _client = null;
        }
    }

    public static class MailService
    {
        // ---------------------------------------------------------------- 连接测试

        public static async Task VerifyAsync(SmtpConfig cfg, CancellationToken token = default(CancellationToken))
        {
            using (var conn = new SmtpConnection(cfg))
            {
                await conn.EnsureConnectedAsync(token).ConfigureAwait(false);
                await conn.DisconnectAsync().ConfigureAwait(false);
            }
        }

        // ---------------------------------------------------------------- 邮件正文

        /// <summary>构建一次模板，之后每条记录复用。</summary>
        public static MailTemplate BuildTemplate(string mailHead, List<ColumnSetting> columns)
        {
            var titles = new StringBuilder();
            var used = new List<ColumnSetting>();

            if (columns != null)
            {
                foreach (var col in columns)
                {
                    if (col == null || !col.Used) continue;
                    used.Add(col);

                    titles.Append(
                        "<td style=\"border:1px solid #808080;padding:6px 8px;background-color:#f5f5f5;font-weight:bold;\">" +
                        "<span style=\"color:#333333;font-family:'Microsoft YaHei',Arial,sans-serif;font-size:13px;white-space:nowrap;\">" +
                        WebUtility.HtmlEncode(col.Name ?? string.Empty) + "</span></td>");
                }
            }

            return new MailTemplate
            {
                HeadHtml = WebUtility.HtmlEncode(mailHead ?? string.Empty),
                TitlesHtml = titles.ToString(),
                Columns = used
            };
        }

        /// <summary>
        /// 生成完整 HTML 正文。
        /// 相对原版的改进：
        ///  1) 负数金额自动标红（扣款项一眼可见）；
        ///  2) 长文本列自动换行，不再被 nowrap 撑爆；
        ///  3) 增加 viewport，手机端查看不乱版。
        /// </summary>
        public static string BuildMailHtml(MailTemplate template, EmployeeRecord employee)
        {
            var cells = new StringBuilder();

            foreach (var col in template.Columns)
            {
                string rawVal = string.Empty;
                if (employee.Fields != null) employee.Fields.TryGetValue(col.Name, out rawVal);
                rawVal = rawVal ?? string.Empty;

                string color = IsNegativeNumber(rawVal) ? "#cc0000" : "#444444";

                cells.Append(
                    "<td style=\"border:1px solid #808080;padding:6px 8px;\">" +
                    "<span style=\"color:" + color + ";font-family:'Microsoft YaHei',Arial,sans-serif;font-size:13px;word-break:break-all;\">" +
                    WebUtility.HtmlEncode(rawVal) + "</span></td>");
            }

            return "<!DOCTYPE html><html lang=\"zh-cn\"><head><meta charset=\"utf-8\">" +
                   "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"></head><body style=\"margin:0;padding:12px;\">" +
                   "<div style=\"color:#cc0000;font-family:'Microsoft YaHei',Arial,sans-serif;font-size:13px;line-height:1.6;margin-bottom:12px;\">" +
                   "<pre style=\"font-family:inherit;white-space:pre-wrap;margin:0;\">" + template.HeadHtml + "</pre></div>" +
                   "<table cellspacing=\"0\" cellpadding=\"0\" style=\"width:100%;border-collapse:collapse;border:1px solid #808080;\">" +
                   "<tbody><tr>" + template.TitlesHtml + "</tr><tr>" + cells + "</tr></tbody></table>" +
                   "</body></html>";
        }

        /// <summary>兼容旧调用：直接从说明文字 + 列设置生成。</summary>
        public static string BuildMailHtml(string mailHead, EmployeeRecord employee, List<ColumnSetting> columns)
        {
            return BuildMailHtml(BuildTemplate(mailHead, columns), employee);
        }

        private static bool IsNegativeNumber(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            string t = text.Trim();
            if (!t.StartsWith("-")) return false;

            decimal d;
            return decimal.TryParse(t.TrimStart('-').TrimEnd('%'),
                System.Globalization.NumberStyles.Any,
                System.Globalization.CultureInfo.InvariantCulture, out d);
        }

        // ---------------------------------------------------------------- 预览

        public static async Task SendPreviewToSelfAsync(SmtpConfig cfg, string subject, string mailHead,
            EmployeeRecord sampleEmployee, CancellationToken token = default(CancellationToken))
        {
            var template = BuildTemplate(mailHead, cfg.Cells);

            using (var conn = new SmtpConnection(cfg))
            {
                var msg = new MimeMessage();
                msg.From.Add(new MailboxAddress(cfg.FromName ?? string.Empty, cfg.User));
                msg.To.Add(new MailboxAddress(cfg.FromName ?? string.Empty, cfg.User));
                msg.Subject = "[预览测试] " + (subject ?? string.Empty);
                msg.Body = new TextPart("html") { Text = BuildMailHtml(template, sampleEmployee) };

                await conn.SendAsync(msg, token).ConfigureAwait(false);
                await conn.DisconnectAsync().ConfigureAwait(false);
            }
        }

        // ---------------------------------------------------------------- 单封发送

        /// <summary>发送单封工资条，内置重试。返回结构化结果，由上层决定状态。</summary>
        internal static async Task<MailSendOutcome> SendOneAsync(
            SmtpConnection conn,
            SmtpConfig cfg,
            string subject,
            MailTemplate template,
            EmployeeRecord employee,
            string toEmail,
            CancellationToken token)
        {
            var outcome = new MailSendOutcome();

            MimeMessage msg;
            try
            {
                msg = BuildMessage(cfg, subject, template, employee, toEmail);
            }
            catch (Exception ex)
            {
                outcome.Result = MailSendResult.InvalidAddress;
                outcome.Message = "邮箱格式无效: " + ex.Message;
                return outcome;
            }

            int attempts = Math.Max(0, cfg.RetryTimes) + 1;
            for (int i = 1; i <= attempts; i++)
            {
                token.ThrowIfCancellationRequested();
                outcome.Attempts = i;

                try
                {
                    await conn.SendAsync(msg, token).ConfigureAwait(false);
                    outcome.Result = MailSendResult.Success;
                    outcome.Message = "发送成功";
                    return outcome;
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    // 永久性错误：重试没有意义，直接返回
                    if (IsPermanentFailure(ex))
                    {
                        outcome.Result = MailSendResult.Failed;
                        outcome.Message = Describe(ex);
                        return outcome;
                    }

                    if (i >= attempts)
                    {
                        outcome.Result = MailSendResult.Failed;
                        outcome.Message = Describe(ex) +
                            (attempts > 1 ? "（已重试 " + (attempts - 1) + " 次）" : string.Empty);
                        return outcome;
                    }

                    LogHelper.Warn("第 " + i + " 次发送失败，准备重试：" +
                        Validator.MaskEmail(toEmail) + " - " + Describe(ex));

                    // 断线重连
                    await conn.DisconnectAsync().ConfigureAwait(false);

                    int delayMs = (int)(Math.Max(1, cfg.RetryDelaySeconds) * 1000) * i;
                    await Task.Delay(delayMs, token).ConfigureAwait(false);
                }
            }

            outcome.Result = MailSendResult.Failed;
            outcome.Message = "发送失败";
            return outcome;
        }

        private static MimeMessage BuildMessage(SmtpConfig cfg, string subject, MailTemplate template,
            EmployeeRecord employee, string toEmail)
        {
            var msg = new MimeMessage();
            msg.From.Add(new MailboxAddress(cfg.FromName ?? string.Empty, cfg.User));
            msg.To.Add(new MailboxAddress(GetDisplayName(cfg, employee), toEmail));

            // 抄送列（可选）：同一单元格里多个邮箱用 ; 分隔
            if (!string.IsNullOrWhiteSpace(cfg.CcColumn) &&
                employee.Fields != null &&
                employee.Fields.ContainsKey(cfg.CcColumn))
            {
                foreach (string cc in Validator.SplitEmails(employee.Fields[cfg.CcColumn]))
                {
                    if (!Validator.IsValidEmail(cc)) continue;
                    if (cfg.UseBcc) msg.Bcc.Add(new MailboxAddress(string.Empty, cc));
                    else msg.Cc.Add(new MailboxAddress(string.Empty, cc));
                }
            }

            msg.Subject = subject ?? string.Empty;
            msg.Body = new TextPart("html") { Text = BuildMailHtml(template, employee) };
            msg.Priority = MessagePriority.Normal;

            return msg;
        }

        private static string GetDisplayName(SmtpConfig cfg, EmployeeRecord employee)
        {
            if (!string.IsNullOrWhiteSpace(cfg.NameColumn) &&
                employee.Fields != null &&
                employee.Fields.ContainsKey(cfg.NameColumn))
            {
                string name = (employee.Fields[cfg.NameColumn] ?? string.Empty).Trim();
                if (name.Length > 0) return name;
            }
            return string.Empty;
        }

        // ---------------------------------------------------------------- 错误翻译

        /// <summary>永久性错误（重试也不会成功）。</summary>
        private static bool IsPermanentFailure(Exception ex)
        {
            var cmdEx = ex as SmtpCommandException;
            if (cmdEx != null)
            {
                int code = (int)cmdEx.StatusCode;
                // 5xx 是永久失败，4xx 是临时失败（可重试）
                if (code >= 500 && code < 600) return true;
            }
            if (ex is FormatException) return true;
            return false;
        }

        /// <summary>把英文异常翻译成"人事能看懂"的提示。</summary>
        public static string Describe(Exception ex)
        {
            if (ex == null) return "未知错误";

            var cmdEx = ex as SmtpCommandException;
            if (cmdEx != null)
            {
                int code = (int)cmdEx.StatusCode;
                string hint;
                switch (code)
                {
                    case 421: hint = "服务器繁忙/连接数过多，请降低发送频率"; break;
                    case 450:
                    case 451:
                    case 452: hint = "服务器临时拒绝，稍后重试"; break;
                    case 534:
                    case 535: hint = "认证失败：授权码错误或未开启 SMTP 服务"; break;
                    case 550:
                    case 551:
                    case 553: hint = "收件人不存在或被服务器拒绝"; break;
                    case 552: hint = "邮箱容量已满"; break;
                    case 554: hint = "被服务器判定为垃圾邮件"; break;
                    default: hint = "服务器返回错误"; break;
                }
                return hint + " (" + code + ") " + cmdEx.Message;
            }

            if (ex is AuthException)
            {
                return "SSL/TLS 握手失败：端口或加密方式不匹配（465=SSL，587=STARTTLS）";
            }
            if (ex is SmtpProtocolException)
            {
                return "SMTP 协议错误：可能是端口被防火墙/杀软拦截";
            }
            if (ex is TimeoutException)
            {
                return "连接超时：网络不稳定或服务器限流";
            }
            if (ex is SocketException)
            {
                return "网络连接失败：" + ex.Message;
            }
            if (ex is IOException)
            {
                return "连接中断：" + ex.Message;
            }
            return ex.Message;
        }
    }
}
