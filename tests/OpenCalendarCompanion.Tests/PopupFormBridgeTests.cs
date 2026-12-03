using Companion;
using Xunit;

namespace OpenCalendarCompanion.Tests;

public class PopupFormBridgeTests
{
    const string Host = "app.openpeoplecompanion";

    [Theory]
    [InlineData("https://app.openpeoplecompanion/index.html")]
    [InlineData("https://app.openpeoplecompanion/")]
    [InlineData("HTTPS://app.openpeoplecompanion/index.html")]
    public void TheDocumentWeServeMayDriveTheApp(string url) => Assert.True(PopupForm.IsOwnDocument(url, Host));

    [Theory]
    // A subdomain-looking host that is not ours.
    [InlineData("https://app.openpeoplecompanion.evil.test/index.html")]
    [InlineData("https://notapp.openpeoplecompanion/index.html")]
    // Credentials make evil.test the real host.
    [InlineData("https://app.openpeoplecompanion@evil.test/index.html")]
    // Not our scheme: http could be answered by something else, about:blank is what is left between loads.
    [InlineData("http://app.openpeoplecompanion/index.html")]
    [InlineData("about:blank")]
    [InlineData("data:text/html,<script>post()</script>")]
    // A real site is not our document either, whatever it renders.
    [InlineData("https://outlook.office.com/calendar/")]
    [InlineData("")]
    [InlineData(null)]
    public void NothingElseMayDriveTheApp(string? url) => Assert.False(PopupForm.IsOwnDocument(url, Host));
}
