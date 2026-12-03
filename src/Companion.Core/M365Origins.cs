namespace Companion;

// The Microsoft 365 origins this app is willing to talk to, and the only origins its sign-in
// WebView is allowed to load.
//
// We read the Authorization headers that Outlook on the web sends to its own services, but the
// WebView that sends them can load more than Outlook: sign-in redirects, third-party add-ins, and
// anything the user clicks in the sign-in window. Before this list existed, every request that
// carried a bearer token was taken as an Outlook token and its origin became the base URL for all
// later calendar, people and photo requests - so one unrelated origin could redirect the signed-in
// user's data to itself. Anything not listed here is ignored, not guessed at.
public static class M365Origins
{
    // Outlook on the web is moving from outlook.office.com to outlook.cloud.microsoft; both are in
    // use today, and the tests pin both. outlook.office365.com covers tenants that only use it.
    static readonly string[] Outlook = ["outlook.office.com", "outlook.office365.com", "outlook.cloud.microsoft"];

    static readonly string[] Graph = ["graph.microsoft.com"];

    static readonly string[] Presence = ["presence.teams.microsoft.com"];

    // Microsoft sign-in hosts. The hidden WebView has to reach these, or a tenant that needs MFA, a
    // consent prompt or a conditional-access hop can never finish signing in. Short on purpose, and
    // every entry needs a real sign-in flow behind it: a page loaded from here is a page we will
    // later trust, so this list is the root of that trust.
    static readonly string[] SignIn =
    [
        "login.microsoftonline.com",
        "login.windows.net",
        "login.microsoft.com",
        "guest.login.microsoft.com",
        "account.live.com",
    ];

    // TODO(security-hardening 1.1): non-commercial clouds are deliberately absent. GCC, GCC High,
    // DoD and 21Vianet use different Outlook and Graph hosts and must be confirmed against a live
    // tenant before being added - a wrong guess here is either a hole or a cloud that can't sign in.
    // Until then those tenants see the "that service isn't available" state, and OCC_DEVTOOLS=1
    // traces the origin we rejected so the host can be reported.

    public static bool IsApiOrigin(Uri uri) => On(uri, Outlook);

    public static bool IsGraphOrigin(Uri uri) => On(uri, Graph);

    public static bool IsPresenceOrigin(Uri uri) => On(uri, Presence);

    // What the sign-in WebView may load. Cancelling everything else is what makes "trust the origin
    // of the page we loaded" a safe rule further down: if the page cannot leave this set, no
    // third-party document can ever become that origin. Only about: is allowed outside the list,
    // because we navigate the view there ourselves to release Outlook's memory. Every other scheme
    // - file:, data:, javascript: - is cancelled rather than reasoned about.
    public static bool MayNavigate(Uri uri) => uri.Scheme == "about" || On(uri, Outlook) || On(uri, SignIn);

    // The resource a request is carrying a token for, or null for an origin we don't know. The null
    // case is the point: callers must ignore the request rather than assume it was meant for us.
    public static string? Classify(Uri uri) =>
        IsGraphOrigin(uri) ? TokenResource.Graph :
        IsPresenceOrigin(uri) ? TokenResource.Presence :
        IsApiOrigin(uri) ? TokenResource.Outlook :
        null;

    // The authority to use as the API base URL, or null when the origin isn't one we'll talk to.
    public static string? ApiBaseFor(Uri uri) => IsApiOrigin(uri) ? uri.GetLeftPart(UriPartial.Authority) : null;

    // Exact host, or a subdomain of a listed host. The dot is required, so "outlook.office.com"
    // matches "mail.outlook.office.com" but never "outlook.office.com.evil.test" or
    // "notoutlook.office.com". Only https: a bearer token never travels in clear. Uri normalises
    // the scheme to lowercase, so "HTTPS://..." is covered too.
    static bool On(Uri uri, string[] hosts) =>
        uri.Scheme == "https" && hosts.Any(h =>
            uri.Host.Equals(h, StringComparison.OrdinalIgnoreCase) ||
            uri.Host.EndsWith("." + h, StringComparison.OrdinalIgnoreCase));
}
