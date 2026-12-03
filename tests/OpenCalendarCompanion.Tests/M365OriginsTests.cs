using Companion;
using Xunit;

namespace OpenCalendarCompanion.Tests;

public class M365OriginsTests
{
    [Theory]
    [InlineData("https://outlook.office.com/api/v2.0/me/calendarview")]
    [InlineData("https://outlook.office365.com/api/v2.0/me")]
    [InlineData("https://outlook.cloud.microsoft/search/api/v1/suggestions")]
    [InlineData("https://mail.outlook.office.com/owa/service.svc")]
    [InlineData("HTTPS://outlook.office.com/api/v2.0/me")] // Uri lowercases the scheme
    public void AcceptsKnownOutlookOrigins(string url) =>
        Assert.True(M365Origins.IsApiOrigin(new Uri(url)));

    [Theory]
    // A suffix that merely starts with the real host.
    [InlineData("https://outlook.office.com.evil.test/api")]
    // A prefix that merely ends with the real host.
    [InlineData("https://notoutlook.office.com/api")]
    // The real host only somewhere inside the URL.
    [InlineData("https://evil.test/?next=https://outlook.office.com/")]
    // Credentials make evil.test the actual host.
    [InlineData("https://outlook.office.com@evil.test/api")]
    // Never take a token over plain http.
    [InlineData("http://outlook.office.com/api/v2.0/me")]
    [InlineData("https://graph.microsoft.com.evil.test/v1.0/me")]
    [InlineData("https://evil.test/presence.teams.microsoft.com")]
    public void RejectsOtherOrigins(string url)
    {
        Assert.False(M365Origins.IsApiOrigin(new Uri(url)));
        Assert.False(M365Origins.IsGraphOrigin(new Uri(url)));
        Assert.False(M365Origins.IsPresenceOrigin(new Uri(url)));
        Assert.Null(M365Origins.Classify(new Uri(url)));
    }

    [Theory]
    [InlineData("https://outlook.office.com/api/v2.0/me", TokenResource.Outlook)]
    [InlineData("https://graph.microsoft.com/v1.0/me", TokenResource.Graph)]
    [InlineData("https://presence.teams.microsoft.com/v1/me/presence", TokenResource.Presence)]
    public void ClassifiesKnownOrigins(string url, string expected) =>
        Assert.Equal(expected, M365Origins.Classify(new Uri(url)));

    [Fact]
    public void ClassifiesAnUnknownOriginAsNothing() =>
        Assert.Null(M365Origins.Classify(new Uri("https://login.example.org/common/oauth2/token")));

    [Fact]
    public void ApiBaseIsTheOriginWithoutPathOrQuery() =>
        Assert.Equal("https://outlook.office.com",
            M365Origins.ApiBaseFor(new Uri("https://outlook.office.com/api/v2.0/me/calendarview?startDateTime=2026-05-04T00:00:00")));

    [Fact]
    public void ApiBaseIsRefusedForAnUnknownOrigin() =>
        Assert.Null(M365Origins.ApiBaseFor(new Uri("https://outlook.office.com.evil.test/api/v2.0/me")));

    [Theory]
    // The app's own entry points.
    [InlineData("https://outlook.office.com/calendar/view/day", true)]
    [InlineData("https://outlook.office365.com/people/", true)]
    [InlineData("https://outlook.cloud.microsoft/calendar/view/day", true)]
    // Sign-in has to be reachable or MFA and conditional access can never complete.
    [InlineData("https://login.microsoftonline.com/common/oauth2/authorize", true)]
    [InlineData("https://login.windows.net/common/oauth2/authorize", true)]
    [InlineData("https://login.microsoftonline.com/tenant-id/saml2", true)]
    // What we navigate to ourselves to release Outlook's memory.
    [InlineData("about:blank", true)]
    // Everything else stays put, including schemes that carry no host.
    [InlineData("https://evil.test/", false)]
    [InlineData("https://outlook.office.com.evil.test/", false)]
    [InlineData("https://login.microsoftonline.com.evil.test/", false)]
    [InlineData("http://outlook.office.com/calendar/", false)]
    [InlineData("file:///C:/Users/you/x.html", false)]
    [InlineData("data:text/html,<script>alert(1)</script>", false)]
    [InlineData("javascript:alert(1)", false)]
    public void SignInWindowNavigatesOnlyWhereWeAllowIt(string url, bool allowed) =>
        Assert.Equal(allowed, M365Origins.MayNavigate(new Uri(url)));
}
