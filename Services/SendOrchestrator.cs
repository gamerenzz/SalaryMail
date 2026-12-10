using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using SalaryMail.Models;
using SalaryMail.Utils;

namespace SalaryMail.Services
{
    /// <summary>一次批量发送的进度快照。</summary>
    public sealed class SendProgress
    {
        public EmployeeRecord Employee { get; set; }
        public int Done { get; set; }
        public int Total { get; set; }
        public int Success { get; set; }
        public int Failed { get; set; }
        public int Pending { get; set; }
        public string Message { get; set; }
        public bool Finished { get; set; }
        public bool Canceled { get; set; }
    }

    /// <summary>
    /// 批量发送编排：节流、重试、每日配额、分组暂停、取消。
    /// 把"业务节奏"从 MailService（协议层）里拆出来，两边都好维护、好单测。
    /// </summary>
    public static class SendOrchestrator
    {
        public static async Task RunAsync(
            SmtpConfig cfg,
            string subject,
            string mailHead,
            List<EmployeeRecord> targets,
            IProgress<SendProgress> progress,
            CancellationToken token)
        {
            int total = targets.Count;
            int done = 0, success = 0, failed = 0;
            int sentThisRun = 0;

            // 正文模板只构建一次，逐条复用
            var template = MailService.BuildTemplate(mailHead, cfg.Cells);

            int quota = cfg.DailyQuota;
            if (quota > 0 && DailyQuota.TodayCount >= quota)
            {
                Report(progress, null, done, total, success, failed,
                    "今日已发送 " + DailyQuota.TodayCount + " 封，达到每日上限 " + quota + " 封，已停止。", true, false);
                return;
            }

            using (var conn = new SmtpConnection(cfg))
            {
                try
                {
                    for (int i = 0; i < total; i++)
                    {
                        if (token.IsCancellationRequested) break;

                        var emp = targets[i];

                        // ---- 取收件人 ----
                        string toEmail = string.Empty;
                        if (emp.Fields != null) emp.Fields.TryGetValue(cfg.EmailColumn, out toEmail);
                        toEmail = (toEmail ?? string.Empty).Trim();

                        if (toEmail.Length == 0)
                        {
                            emp.State = MailSendState.Warn;
                            emp.StatusMessage = "缺少[" + cfg.EmailColumn + "]列或为空";
                            failed++; done++;
                            Report(progress, emp, done, total, success, failed, emp.StatusMessage, false, false);
                            continue;
                        }

                        if (!Validator.IsValidEmail(toEmail))
                        {
                            emp.State = MailSendState.Error;
                            emp.StatusMessage = "邮箱格式无效: " + toEmail;
                            failed++; done++;
                            Report(progress, emp, done, total, success, failed, emp.StatusMessage, false, false);
                            continue;
                        }

                        // ---- 每日配额 ----
                        if (quota > 0 && DailyQuota.TodayCount >= quota)
                        {
                            emp.State = MailSendState.Waiting;
                            emp.StatusMessage = "已达每日发送上限，明日继续";
                            Report(progress, emp, done, total, success, failed,
                                "已达到每日上限 " + quota + " 封，已停止发送。", true, false);
                            return;
                        }

                        // ---- 分批暂停 ----
                        if (cfg.BatchSize > 0 && sentThisRun > 0 && sentThisRun % cfg.BatchSize == 0)
                        {
                            emp.State = MailSendState.Waiting;
                            emp.StatusMessage = "分批暂停中(" + cfg.BatchPauseSeconds + "秒)...";
                            Report(progress, emp, done, total, success, failed, emp.StatusMessage, false, false);

                            try
                            {
                                await Task.Delay(Math.Max(1, cfg.BatchPauseSeconds) * 1000, token).ConfigureAwait(false);
                            }
                            catch (OperationCanceledException)
                            {
                                emp.State = MailSendState.Waiting;
                                emp.StatusMessage = "已停止";
                                break;
                            }
                        }

                        // ---- 发送 ----
                        emp.State = MailSendState.Running;
                        emp.StatusMessage = "正在发送...";
                        Report(progress, emp, done, total, success, failed, emp.StatusMessage, false, false);

                        MailSendOutcome outcome;
                        try
                        {
                            outcome = await MailService.SendOneAsync(conn, cfg, subject, template, emp, toEmail, token)
                                .ConfigureAwait(false);
                        }
                        catch (OperationCanceledException)
                        {
                            emp.State = MailSendState.Waiting;
                            emp.StatusMessage = "已停止";
                            Report(progress, emp, done, total, success, failed, emp.StatusMessage, false, true);
                            break;
                        }

                        emp.RetryCount = Math.Max(0, outcome.Attempts - 1);

                        if (outcome.Result == MailSendResult.Success)
                        {
                            emp.State = MailSendState.Success;
                            emp.StatusMessage = "发送成功";
                            emp.SentAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                            success++;
                            sentThisRun++;
                            DailyQuota.Increment();
                        }
                        else
                        {
                            emp.State = outcome.Result == MailSendResult.MissingAddress
                                ? MailSendState.Warn
                                : MailSendState.Error;
                            emp.StatusMessage = outcome.Message;
                            failed++;
                        }

                        done++;
                        Report(progress, emp, done, total, success, failed, emp.StatusMessage, false, false);

                        // ---- 发送间隔 ----
                        if (i < total - 1 && !token.IsCancellationRequested)
                        {
                            int delayMs = (int)Math.Max(0, cfg.IntervalSeconds * 1000);
                            if (delayMs > 0)
                            {
                                try
                                {
                                    await Task.Delay(delayMs, token).ConfigureAwait(false);
                                }
                                catch (OperationCanceledException)
                                {
                                    break;
                                }
                            }
                        }
                    }
                }
                finally
                {
                    await conn.DisconnectAsync().ConfigureAwait(false);
                }
            }

            bool canceled = token.IsCancellationRequested;
            Report(progress, null, done, total, success, failed,
                canceled ? "已手动停止" : "发送结束", true, canceled);
        }

        private static void Report(IProgress<SendProgress> progress, EmployeeRecord emp,
            int done, int total, int success, int failed, string message, bool finished, bool canceled)
        {
            if (progress == null) return;
            progress.Report(new SendProgress
            {
                Employee = emp,
                Done = done,
                Total = total,
                Success = success,
                Failed = failed,
                Pending = Math.Max(0, total - done),
                Message = message,
                Finished = finished,
                Canceled = canceled
            });
        }
    }
}
