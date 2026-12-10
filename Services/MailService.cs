using System;
using System.Collections.Generic;
using System.Net;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using MailKit.Net.Smtp;
using MailKit.Security;
using MimeKit;
using SalaryMail.Models;

namespace SalaryMail.Services
{
    public static class MailService
    {
        private static SecureSocketOptions GetSocketOptions(int port)
        {
            if (port == 465) return SecureSocketOptions.SslOnConnect;
            if (port == 587) return SecureSocketOptions.StartTls;
            return SecureSocketOptions.Auto;
        }

        public static async Task VerifyAsync(SmtpConfig cfg)
        {
            using (var client = new SmtpClient())
            {
                client.Timeout = 15000;
                if (cfg.IgnoreSslErrors)
                {
                    client.ServerCertificateValidationCallback = (s, c, h, e) => true;
                }

                await client.ConnectAsync(cfg.Host, cfg.Port, GetSocketOptions(cfg.Port));
                await client.AuthenticateAsync(cfg.User, cfg.Password);
                await client.DisconnectAsync(true);
            }
        }

        public static string BuildMailHtml(string mailHead, EmployeeRecord employee, List<ColumnSetting> columns)
        {
            var titlesHtml = new StringBuilder();
            var cellsHtml = new StringBuilder();

            foreach (var col in columns)
            {
                if (!col.Used) continue;
                string titleEnc = WebUtility.HtmlEncode(col.Name);
                string rawVal = employee.Fields.ContainsKey(col.Name) ? employee.Fields[col.Name] : string.Empty;
                string valEnc = WebUtility.HtmlEncode(rawVal);

                titlesHtml.Append(
                    "<td style=\"border:1px solid #808080;padding:6px 8px;background-color:#f5f5f5;font-weight:bold;white-space:nowrap;\">" +
                    "<span style=\"color:#333333;font-family:'Microsoft YaHei',Arial,sans-serif;font-size:13px;\">" +
                    titleEnc + "</span></td>");

                cellsHtml.Append(
                    "<td style=\"border:1px solid #808080;padding:6px 8px;white-space:nowrap;\">" +
                    "<span style=\"color:#444444;font-family:'Microsoft YaHei',Arial,sans-serif;font-size:13px;\">" +
                    valEnc + "</span></td>");
            }

            string headEnc = WebUtility.HtmlEncode(mailHead ?? string.Empty);

            return "<!DOCTYPE html><html lang=\"zh-cn\"><head><meta charset=\"utf-8\"></head><body>" +
                   "<div style=\"color:#cc0000;font-family:'Microsoft YaHei',Arial,sans-serif;font-size:13px;line-height:1.6;margin-bottom:12px;\">" +
                   "<pre style=\"font-family:inherit;white-space:pre-wrap;margin:0;\">" + headEnc + "</pre></div>" +
                   "<table cellspacing=\"0\" cellpadding=\"0\" style=\"width:100%;border-collapse:collapse;border:1px solid #808080;\">" +
                   "<tbody><tr>" + titlesHtml + "</tr><tr>" + cellsHtml + "</tr></tbody></table>" +
                   "</body></html>";
        }

        public static async Task SendPreviewToSelfAsync(SmtpConfig cfg, string subject, string mailHead, EmployeeRecord sampleEmployee)
        {
            using (var client = new SmtpClient())
            {
                client.Timeout = 20000;
                if (cfg.IgnoreSslErrors)
                {
                    client.ServerCertificateValidationCallback = (s, c, h, e) => true;
                }

                await client.ConnectAsync(cfg.Host, cfg.Port, GetSocketOptions(cfg.Port));
                await client.AuthenticateAsync(cfg.User, cfg.Password);

                var msg = new MimeMessage();
                msg.From.Add(new MailboxAddress(cfg.FromName ?? string.Empty, cfg.User));
                msg.To.Add(new MailboxAddress(cfg.FromName ?? string.Empty, cfg.User));
                msg.Subject = "[预览测试] " + (subject ?? string.Empty);
                msg.Body = new TextPart("html")
                {
                    Text = BuildMailHtml(mailHead, sampleEmployee, cfg.Cells)
                };

                await client.SendAsync(msg);
                await client.DisconnectAsync(true);
            }
        }

        public static async Task SendBatchAsync(
            SmtpConfig cfg,
            string subject,
            string mailHead,
            List<EmployeeRecord> pendingEmployees,
            Action<EmployeeRecord> onRowUpdated,
            CancellationToken token)
        {
            int delayMs = Math.Max(0, (int)(cfg.IntervalSeconds * 1000));

            using (var client = new SmtpClient())
            {
                client.Timeout = 20000;
                if (cfg.IgnoreSslErrors)
                {
                    client.ServerCertificateValidationCallback = (s, c, h, e) => true;
                }

                for (int i = 0; i < pendingEmployees.Count; i++)
                {
                    if (token.IsCancellationRequested) break;

                    var emp = pendingEmployees[i];

                    // 校验邮箱列与格式
                    string toEmail = emp.Fields.ContainsKey("邮箱") ? (emp.Fields["邮箱"] ?? string.Empty).Trim() : string.Empty;
                    if (string.IsNullOrEmpty(toEmail))
                    {
                        emp.State = MailSendState.Warn;
                        emp.StatusMessage = "缺少[邮箱]列或为空";
                        onRowUpdated(emp);
                        continue;
                    }

                    MailboxAddress toAddr;
                    if (!MailboxAddress.TryParse(toEmail, out toAddr))
                    {
                        emp.State = MailSendState.Error;
                        emp.StatusMessage = "邮箱格式无效: " + toEmail;
                        onRowUpdated(emp);
                        continue;
                    }

                    emp.State = MailSendState.Running;
                    emp.StatusMessage = "正在发送...";
                    onRowUpdated(emp);

                    try
                    {
                        // 复用连接；若中途被服务器断开则自动重连
                        if (!client.IsConnected)
                        {
                            await client.ConnectAsync(cfg.Host, cfg.Port, GetSocketOptions(cfg.Port), token);
                        }
                        if (!client.IsAuthenticated)
                        {
                            await client.AuthenticateAsync(cfg.User, cfg.Password, token);
                        }

                        var msg = new MimeMessage();
                        msg.From.Add(new MailboxAddress(cfg.FromName ?? string.Empty, cfg.User));
                        msg.To.Add(toAddr);
                        msg.Subject = subject ?? string.Empty;
                        msg.Body = new TextPart("html")
                        {
                            Text = BuildMailHtml(mailHead, emp, cfg.Cells)
                        };

                        await client.SendAsync(msg, token);

                        emp.State = MailSendState.Success;
                        emp.StatusMessage = "发送成功";
                    }
                    catch (OperationCanceledException)
                    {
                        emp.State = MailSendState.Waiting;
                        emp.StatusMessage = "已取消";
                        onRowUpdated(emp);
                        break;
                    }
                    catch (Exception ex)
                    {
                        emp.State = MailSendState.Error;
                        emp.StatusMessage = ex.Message;
                        // 若协议连接异常，主动断开以便下一条重连
                        try
                        {
                            if (client.IsConnected) await client.DisconnectAsync(false);
                        }
                        catch { }
                    }

                    onRowUpdated(emp);

                    // 发送间隔延时防限流
                    if (delayMs > 0 && i < pendingEmployees.Count - 1 && !token.IsCancellationRequested)
                    {
                        try
                        {
                            await Task.Delay(delayMs, token);
                        }
                        catch (OperationCanceledException)
                        {
                            break;
                        }
                    }
                }

                try
                {
                    if (client.IsConnected)
                    {
                        await client.DisconnectAsync(true);
                    }
                }
                catch { }
            }
        }
    }
}
