using System;
using System.Collections.Generic;
using OLS.Core;

namespace OLS.Storage
{
    public sealed class MailIndexRecord
    {
        public string? PolicyFingerprint { get; set; }
        public string StoreId { get; set; } = "";
        public string EntryId { get; set; } = "";
        // Empty means this location had no previous manual decision in the caller's snapshot.
        public string? DecisionVersion { get; set; }
        public string? ManualAllowFingerprint { get; set; }
        public bool RevokeManualAllow { get; set; }
        public string? PreviousDecisionVersion { get; set; }
        public string? PreviousStoreId { get; set; }
        public string? PreviousEntryId { get; set; }
        public bool ForceReindex { get; set; }
        public bool LocationVerified { get; set; }
        public byte[]? SearchKey { get; set; }
        public string? InternetMessageId { get; set; }
        public string FolderPath { get; set; } = "";
        public string Subject { get; set; } = "";
        public string BodyTop { get; set; } = "";
        public string BodyQuoted { get; set; } = "";
        public long ReceivedUtc { get; set; }
        public long SentUtc { get; set; }
        public string ClassificationState { get; set; } = "PENDING";
        public string IndexStatus { get; set; } = "OK";
        public MailPerson[] People { get; set; } = Array.Empty<MailPerson>();
        public MailAttachment[] Attachments { get; set; } = Array.Empty<MailAttachment>();
    }

    public sealed class MailPerson
    {
        public string Role { get; set; } = "";
        public string DisplayName { get; set; } = "";
        public string SmtpAddress { get; set; } = "";
    }

    public sealed class MailAttachment
    {
        public string Filename { get; set; } = "";
        public bool IsInline { get; set; }
    }

    public sealed class ContentVectorChunk
    {
        public int CharStart { get; set; }
        public int CharLength { get; set; }
        // 384 signed quantized values followed by a little-endian IEEE float32 scale.
        public byte[] Packed { get; set; } = Array.Empty<byte>();
    }

    public static class MailSortOrder
    {
        public const string Newest = "newest", Oldest = "oldest", Relevance = "relevance";
    }

    public sealed class MailSearchRequest
    {
        public string? SortOrder { get; set; }
        public int? InitialCount { get; set; }
        public string? Query { get; set; }
        public string? SubjectContains { get; set; }
        public string? From { get; set; }
        public string? To { get; set; }
        public string? Cc { get; set; }
        public string? Bcc { get; set; }
        public string[] FromAddresses { get; set; } = Array.Empty<string>();
        public string[] ToAddresses { get; set; } = Array.Empty<string>();
        public string[] CcAddresses { get; set; } = Array.Empty<string>();
        public string[] BccAddresses { get; set; } = Array.Empty<string>();
        public long? DateFromUtc { get; set; }
        public long? DateToUtc { get; set; } // Exclusive
        public string? StoreId { get; set; }
        public string[]? StoreIds { get; set; }
        public string? FolderPathExact { get; set; }
        public string? FolderPathPrefix { get; set; }
        public bool? HasRealAttachment { get; set; }
        public string? AttachmentName { get; set; }
        public bool IncludeQuoted { get; set; }
        public int PageSize { get; set; } = 20;
    }

    public sealed class MailSearchResult
    {
        internal MailSearchResult(long id, string store, string entry, string subject, double score,
            string reason, bool quoted, IReadOnlyList<MailSearchHit> hits, string snippet, int snippetStart, MailSearchField snippetField)
        {
            DocId = id; StoreId = store; EntryId = entry; Subject = subject; Score = score;
            Reason = reason; FromQuotedText = quoted; Highlights = hits; Snippet = snippet; SnippetStart = snippetStart; SnippetField = snippetField;
        }
        public long DocId { get; }
        public string StoreId { get; }
        public string EntryId { get; }
        public string Subject { get; }
        public long ReceivedUtc { get; internal set; }
        public string FolderPath { get; internal set; } = "";
        public string SenderDisplayName { get; internal set; } = "";
        public string SenderSmtp { get; internal set; } = "";
        public bool LocationPending { get; internal set; }
        public IReadOnlyList<string> AttachmentNames { get; internal set; } = Array.Empty<string>();
        public double Score { get; }
        public string Reason { get; }
        public bool FromQuotedText { get; }
        public IReadOnlyList<MailSearchHit> Highlights { get; }
        public int SnippetStart { get; }
        public MailSearchField SnippetField { get; }
        public string Snippet { get; }
    }

    public sealed class CentralFilterRequest
    {
        public MailSearchRequest Request { get; set; } = new MailSearchRequest();
        public int Limit { get; set; }
        public bool StopAfterLimit { get; set; }
    }

    public sealed class CentralFilterMatch
    {
        public string StoreId { get; set; } = "";
        public string EntryId { get; set; } = "";
        public string? InternetMessageId { get; set; }
        public long ReceivedUtc { get; set; }
        public string Subject { get; set; } = "";
        public bool LocationPending { get; set; }
    }

    public sealed class CentralFilterMatches
    {
        public CentralFilterMatch[] Items { get; set; } = Array.Empty<CentralFilterMatch>();
        // With StopAfterLimit, an overflowing result reports the confirmed lower bound Limit + 1.
        public long TotalCount { get; set; }
        public bool HasMore { get; set; }
        public double WorkerQueueMs { get; set; }
        public double SqlFirstRowMs { get; set; }
        public double SqlCandidateReadMs { get; set; }
        public double SqlConfirmMs { get; set; }
    }
}
