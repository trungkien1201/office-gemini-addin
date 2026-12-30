using System;

namespace AiOffice.Core.Bridge
{
    public static class OfficePaneBoundary
    {
        public static bool IsInternalPage(string? source) =>
            Uri.TryCreate(source, UriKind.Absolute, out var uri) &&
            uri.Scheme == Uri.UriSchemeHttps && uri.IdnHost == "app.local" &&
            uri.IsDefaultPort && uri.UserInfo.Length == 0 &&
            (uri.AbsolutePath == "/taskpane.html" || uri.AbsolutePath == "/teacher/index.html");

        public static bool IsLocalPreview(string? source) =>
            source == "about:blank" || (source != null &&
                source.StartsWith("blob:https://app.local/", StringComparison.Ordinal) &&
                Guid.TryParse(source.Substring("blob:https://app.local/".Length), out _));

        public static bool IsLegacyChatKey(string? key) =>
            string.Equals(key?.Trim(), "gemini_chat_history", StringComparison.OrdinalIgnoreCase);
    }

    public sealed class OfficePaneEvent
    {
        public string PaneId { get; set; } = "";
        public string RunId { get; set; } = "";
        public string Event { get; set; } = "";
        public object? Data { get; set; }
    }
}
