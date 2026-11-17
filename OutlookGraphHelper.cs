using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.Identity.Client;

namespace RickyLabelPrintApp
{
    public sealed class GraphMailPdfItem
    {
        public string MessageId { get; set; } = "";
        public DateTime ReceivedTime { get; set; }
        public bool IsUnread { get; set; }
        public string FileName { get; set; } = "";
        public byte[] PdfBytes { get; set; } = Array.Empty<byte>();
    }

    public static class OutlookGraphHelper
    {
        // Replace with your Bosch Entra ID App Registration Client ID
        private const string ClientId = "YOUR-ENTRA-APP-CLIENT-ID";
        private const string TenantId = "organizations";
        private static readonly string[] Scopes = { "Mail.ReadWrite" };

        private static IPublicClientApplication? _pca;
        private static readonly HttpClient _http = new();

        private static IPublicClientApplication GetApp()
        {
            if (_pca != null) return _pca;

            _pca = PublicClientApplicationBuilder
                .Create(ClientId)
                .WithAuthority(AzureCloudInstance.AzurePublic, TenantId)
                .WithDefaultRedirectUri()
                .Build();

            return _pca;
        }

        public static async Task<string> GetAccessTokenAsync(bool allowInteractive)
        {
            var app = GetApp();
            var accounts = await app.GetAccountsAsync().ConfigureAwait(false);
            try
            {
                var silent = await app.AcquireTokenSilent(Scopes, accounts.FirstOrDefault())
                    .ExecuteAsync().ConfigureAwait(false);
                return silent.AccessToken;
            }
            catch (MsalUiRequiredException)
            {
                if (!allowInteractive)
                    throw new InvalidOperationException("New Outlook sign-in required. Click 'Download PDFs Now' once to sign in.");

                var interactive = await app.AcquireTokenInteractive(Scopes)
                    .ExecuteAsync().ConfigureAwait(false);
                return interactive.AccessToken;
            }
        }

        public static async Task<string?> FindFolderIdAsync(string token, string folderName)
        {
            _http.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

            // 1. Check top-level folders (and Inbox children)
            string[] endpoints =
            {
                "https://graph.microsoft.com/v1.0/me/mailFolders/inbox/childFolders?$top=100",
                "https://graph.microsoft.com/v1.0/me/mailFolders?$top=100"
            };

            foreach (var url in endpoints)
            {
                var resp = await _http.GetAsync(url).ConfigureAwait(false);
                if (!resp.IsSuccessStatusCode) continue;

                using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync().ConfigureAwait(false));
                foreach (var f in doc.RootElement.GetProperty("value").EnumerateArray())
                {
                    string name = f.GetProperty("displayName").GetString() ?? "";
                    if (string.Equals(name.Trim(), folderName.Trim(), StringComparison.OrdinalIgnoreCase))
                        return f.GetProperty("id").GetString();
                }
            }
            return null;
        }

        public static async Task<List<GraphMailPdfItem>> FetchPdfEmailsAsync(
            string token, string folderId, bool onlyUnread, int maxCount = 50)
        {
            _http.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
            string filter = onlyUnread ? "&$filter=isRead eq false" : "";
            string url = $"https://graph.microsoft.com/v1.0/me/mailFolders/{folderId}/messages" +
                         $"?$top={maxCount}&$orderby=receivedDateTime desc&$select=id,receivedDateTime,isRead,hasAttachments{filter}";

            var resp = await _http.GetAsync(url).ConfigureAwait(false);
            resp.EnsureSuccessStatusCode();

            var results = new List<GraphMailPdfItem>();
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync().ConfigureAwait(false));

            foreach (var msg in doc.RootElement.GetProperty("value").EnumerateArray())
            {
                if (!msg.GetProperty("hasAttachments").GetBoolean()) continue;

                string msgId = msg.GetProperty("id").GetString() ?? "";
                DateTime rxTime = msg.GetProperty("receivedDateTime").GetDateTime().ToLocalTime();
                bool isUnread = msg.GetProperty("isRead").GetBoolean();

                string attUrl = $"https://graph.microsoft.com/v1.0/me/messages/{msgId}/attachments";
                var attResp = await _http.GetAsync(attUrl).ConfigureAwait(false);
                if (!attResp.IsSuccessStatusCode) continue;

                using var attDoc = JsonDocument.Parse(await attResp.Content.ReadAsStringAsync().ConfigureAwait(false));
                foreach (var att in attDoc.RootElement.GetProperty("value").EnumerateArray())
                {
                    string fileName = att.TryGetProperty("name", out var n) ? (n.GetString() ?? "") : "";
                    if (!fileName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) continue;
                    if (!att.TryGetProperty("contentBytes", out var cb)) continue;

                    results.Add(new GraphMailPdfItem
                    {
                        MessageId = msgId,
                        ReceivedTime = rxTime,
                        IsUnread = isUnread,
                        FileName = fileName,
                        PdfBytes = Convert.FromBase64String(cb.GetString() ?? "")
                    });
                }
            }
            return results;
        }

        public static async Task MarkAsReadAsync(string token, string messageId)
        {
            _http.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
            var body = new StringContent("{\"isRead\":true}", Encoding.UTF8, "application/json");
            await _http.PatchAsync($"https://graph.microsoft.com/v1.0/me/messages/{messageId}", body)
                .ConfigureAwait(false);
        }
    }
}
