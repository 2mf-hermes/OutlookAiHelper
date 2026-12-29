using System;
using System.Collections.Generic;
using OutlookAiHelper.Adapters.Logging;
using OutlookAiHelper.Core.Abstractions;
using OutlookAiHelper.Core.Models;

namespace OutlookAiHelper.Application
{
    public sealed class ScanResultItem
    {
        public MailSummary Mail { get; set; }
    }

    public sealed class ScanOutcome
    {
        public ScanOutcome()
        {
            Items = new List<ScanResultItem>();
        }

        public IList<ScanResultItem> Items { get; private set; }
        public bool Cancelled { get; set; }
        public string ErrorKey { get; set; }
    }

    public sealed class ScanMailUseCase
    {
        private readonly IMailReader _reader;

        public ScanMailUseCase(IMailReader reader)
        {
            _reader = reader;
        }

        public ScanOutcome Run(MailScanScope scope, Action<int, int> progress, Func<bool> isCancelled, Action<ScanResultItem> onItem = null)
        {
            var outcome = new ScanOutcome();
            string reason;
            if (!_reader.IsAvailable(out reason))
            {
                outcome.ErrorKey = string.IsNullOrEmpty(reason) ? "error.outlook.not_detected" : reason;
                FileLogger.Info("Scan aborted, Outlook unavailable: " + outcome.ErrorKey);
                return outcome;
            }

            var seen = new HashSet<string>(StringComparer.Ordinal);

            try
            {
                foreach (var mail in _reader.Enumerate(scope, progress, isCancelled))
                {
                    if (isCancelled != null && isCancelled())
                    {
                        outcome.Cancelled = true;
                        break;
                    }

                    if (mail == null || (!string.IsNullOrEmpty(mail.EntryId) && !seen.Add((mail.StoreId ?? "") + "\0" + mail.EntryId)))
                    {
                        continue;
                    }

                    var item = new ScanResultItem
                    {
                        Mail = mail
                    };
                    outcome.Items.Add(item);
                    if (onItem != null) onItem(item);
                }
            }
            catch (InvalidOperationException ex)
            {
                FileLogger.Error("Scan reader failed", ex);
                outcome.ErrorKey = ex.Message != null && ex.Message.StartsWith("error.", StringComparison.Ordinal)
                    ? ex.Message
                    : "error.outlook.not_detected";
                return outcome;
            }
            catch (Exception ex)
            {
                FileLogger.Error("Scan enumerate failed", ex);
                outcome.ErrorKey = "error.scan.failed";
                return outcome;
            }

            if (isCancelled != null && isCancelled())
            {
                outcome.Cancelled = true;
            }

            return outcome;
        }
    }
}
