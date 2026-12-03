using System.Net;
using Companion;
using OpenPeopleCompanion;
using Xunit;

namespace OpenCalendarCompanion.Tests;

// A directory key gets quoted into an OData string literal, so one Replace("'", "''") is the only thing
// between a contact lookup and a filter chosen by whoever typed into the search box. The escape lives in
// PeopleSource.GetUserAsync; this is the proof that it happens.
public class GraphFilterTests
{
    // Reaching the $filter branch takes a 404 from the direct lookup and an address-shaped key: that
    // fallback exists for email addresses, so the crafted value has to look like one.
    const string CraftedKey = "ada' or mail eq 'someone@contoso.test";

    [Fact]
    public async Task AQuoteInTheKeyStaysInsideTheStringLiteral()
    {
        var handler = new DirectoryHandler();
        using var client = new HttpClient(handler);
        var source = new PeopleSource(new StubTokens(), client);

        await source.OrgAsync(CraftedKey);

        // Every quote the caller supplied has been doubled, so the literal still runs from the first quote
        // the template writes to the last one and the injected text is data, not a second term.
        Assert.Equal("mail eq 'ada'' or mail eq ''someone@contoso.test'", Assert.Single(handler.Filters));
    }

    // The control: escaping must not mangle an address that needs none.
    [Fact]
    public async Task AnOrdinaryAddressIsQuotedAsItStands()
    {
        var handler = new DirectoryHandler();
        using var client = new HttpClient(handler);
        var source = new PeopleSource(new StubTokens(), client);

        await source.OrgAsync("ada@contoso.test");

        Assert.Equal("mail eq 'ada@contoso.test'", Assert.Single(handler.Filters));
    }

    sealed class DirectoryHandler : HttpMessageHandler
    {
        public List<string> Filters { get; } = [];

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var uri = request.RequestUri!;
            // The value is escaped as a whole by the code under test, so it cannot contain a raw &.
            var encoded = uri.Query.TrimStart('?').Split('&').FirstOrDefault(p => p.StartsWith("$filter=", StringComparison.Ordinal));
            if (encoded != null) Filters.Add(Uri.UnescapeDataString(encoded["$filter=".Length..]));

            var filtered = uri.AbsolutePath.EndsWith("/users", StringComparison.Ordinal);
            var paged = uri.AbsolutePath.Contains("/directReports", StringComparison.Ordinal);
            var json = filtered
                ? """{"value":[{"id":"ada-1","displayName":"Ada Lovelace","mail":"ada@contoso.test"}]}"""
                : """{"value":[]}""";
            // Everything that is neither the $filter query nor a listing answers 404: that is the direct
            // lookup by key missing, which is what sends the code down the $filter path, and the manager
            // missing, which stops the chain walk after one step.
            return Task.FromResult(new HttpResponseMessage(filtered || paged ? HttpStatusCode.OK : HttpStatusCode.NotFound)
            {
                Content = new StringContent(json, System.Text.Encoding.UTF8, "application/json"),
            });
        }
    }

    sealed class StubTokens : ITokenProvider
    {
        public string Host => "https://outlook.office.com";
        public Task<string> GetTokenAsync(string resource = TokenResource.Graph) => Task.FromResult("Bearer test-token");
        public void Invalidate(string resource = TokenResource.Outlook) { }
    }
}
