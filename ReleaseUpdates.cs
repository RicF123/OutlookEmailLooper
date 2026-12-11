using System;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Reflection;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

static class ReleaseUpdates
{
    const string Repository = "RicF123/OutlookEmailLooper";
    internal const string ReleasesPage = "https://github.com/" + Repository + "/releases/latest";
    const string Asset = "OutlookEmailLooper.exe";
    static readonly Version Installed = Assembly.GetExecutingAssembly().GetName().Version;

    internal static void ConfigureTransport()
    {
        AppContext.SetSwitch("Switch.System.Net.DontEnableSchUseStrongCrypto", false);
        AppContext.SetSwitch("Switch.System.Net.DontEnableSystemDefaultTlsVersions", false);
    }

    internal static async Task<Uri> FindUpdate()
    {
        using (var client = new HttpClient { Timeout = TimeSpan.FromSeconds(15) })
        {
            client.DefaultRequestHeaders.UserAgent.ParseAdd("OutlookEmailLooper/" + Installed);
            client.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");
            using (var response = await client.GetAsync("https://api.github.com/repos/" + Repository + "/releases/latest"))
            {
                if (response.StatusCode == HttpStatusCode.NotFound)
                    throw new InvalidOperationException("Das Repository ist nicht erreichbar oder hat noch kein öffentliches Release.");
                response.EnsureSuccessStatusCode();
                return NewerAsset(await response.Content.ReadAsStringAsync(), Installed);
            }
        }
    }

    internal static Uri NewerAsset(string json, Version installed)
    {
        var release = new JavaScriptSerializer().Deserialize<Release>(json);
        Version published;
        if (release == null || release.draft || release.prerelease ||
            !Version.TryParse((release.tag_name ?? "").TrimStart('v'), out published))
            return null;

        var normalized = new Version(published.Major, published.Minor, Math.Max(0, published.Build), Math.Max(0, published.Revision));
        if (normalized <= installed) return null;

        var asset = (release.assets ?? new ReleaseAsset[0]).FirstOrDefault(candidate => candidate.name == Asset);
        if (asset == null)
            throw new InvalidOperationException("Das neuere Release enthält keine Windows-EXE.");

        string expected = "https://github.com/" + Repository + "/releases/download/" +
            Uri.EscapeDataString(release.tag_name) + "/" + Asset;
        if (asset.browser_download_url != expected)
            throw new InvalidOperationException("Der Download-Link passt nicht zum konfigurierten Repository.");
        return new Uri(expected);
    }

    sealed class Release
    {
        public string tag_name { get; set; }
        public bool draft { get; set; }
        public bool prerelease { get; set; }
        public ReleaseAsset[] assets { get; set; }
    }

    sealed class ReleaseAsset
    {
        public string name { get; set; }
        public string browser_download_url { get; set; }
    }
}
