using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;

namespace InstaReader
{
    /// <summary>
    /// Opens Chrome with Selenium (reusing your logged-in profile),
    /// navigates to a page, reads its content, and stores the extracted
    /// information into a text (Notepad) file.
    /// </summary>
    public class PageReader
    {
        private readonly bool _headless;
        private readonly string _userDataDir;
        private readonly string _profileDirectory;

        /// <param name="headless">Run without a visible window.</param>
        /// <param name="userDataDir">
        /// Path to a Chrome "User Data" folder. Pass null to use a temporary profile.
        /// e.g. C:\Users\Omkar\AppData\Local\Google\Chrome\User Data
        /// </param>
        /// <param name="profileDirectory">
        /// Which profile inside User Data to use, e.g. "Default" or "Profile 1".
        /// </param>
        public PageReader(bool headless = false,
                          string userDataDir = null,
                          string profileDirectory = "Default")
        {
            _headless = headless;
            _userDataDir = userDataDir;
            _profileDirectory = profileDirectory;
        }

        /// <summary>
        /// Opens the given URL in Chrome, extracts the page title and body text,
        /// and writes it to the specified output file.
        /// </summary>
        /// <param name="url">The web page to browse.</param>
        /// <param name="outputFile">Path of the .txt file to create/overwrite.</param>
        /// <param name="username">Optional Instagram username to log in with.</param>
        /// <param name="password">Optional Instagram password to log in with.</param>
        /// <param name="searchTerm">
        /// Optional name to type into Instagram's search box after login. When
        /// set, the app searches for it and opens the matching profile instead
        /// of navigating directly to <paramref name="url"/>.
        /// </param>
        public void ReadAndSave(string url, string outputFile,
                                string username = null, string password = null,
                                string searchTerm = null)
        {
            if (string.IsNullOrWhiteSpace(url) && string.IsNullOrWhiteSpace(searchTerm))
                throw new ArgumentException("Provide either a URL or a searchTerm.");
            if (string.IsNullOrWhiteSpace(outputFile))
                throw new ArgumentException("Output file path must not be empty.", nameof(outputFile));

            var options = new ChromeOptions();

            // Reuse your existing, already-logged-in Chrome profile.
            // NOTE: Chrome must be fully closed first, or Chrome will report
            // "user data directory is already in use".
            if (!string.IsNullOrWhiteSpace(_userDataDir))
            {
                options.AddArgument("--user-data-dir=" + _userDataDir);
                if (!string.IsNullOrWhiteSpace(_profileDirectory))
                    options.AddArgument("--profile-directory=" + _profileDirectory);
            }

            if (_headless)
                options.AddArgument("--headless=new");
            options.AddArgument("--start-maximized");
            options.AddArgument("--disable-gpu");

            // Reduce the obvious "I am automation" signals so Instagram doesn't
            // immediately block the login. This hides navigator.webdriver and
            // removes the "Chrome is being controlled by automated software" bar.
            options.AddArgument("--disable-blink-features=AutomationControlled");
            options.AddExcludedArgument("enable-automation");
            options.AddAdditionalOption("useAutomationExtension", false);

            // Stop Chrome's native "Save password?" / "Update password?" bubble
            // (and the password-leak warning) from ever appearing. That popup is
            // a browser UI element outside the page, so Selenium can't click it —
            // the reliable fix is to turn the offer off at the profile level.
            options.AddUserProfilePreference("credentials_enable_service", false);
            options.AddUserProfilePreference("profile.password_manager_enabled", false);
            options.AddUserProfilePreference("password_manager_leak_detection", false);
            // Newer Chrome shows the save prompt via these features; disable them
            // too so nothing interrupts an unattended run.
            options.AddArgument("--disable-features=PasswordManagerEnabled," +
                                "PasswordLeakDetection,AutofillServerCommunication");
            // Also suppress site notification / "make Chrome default" nags.
            options.AddArgument("--disable-notifications");
            options.AddUserProfilePreference("profile.default_content_setting_values.notifications", 2);

            // ChromeDriver is auto-managed by Selenium Manager (Selenium 4.6+).
            // Raise the command timeout well above the 60s default, because
            // fetching every post's engagement runs a long async script and the
            // C# side would otherwise abort the request at 60 seconds.
            var service = ChromeDriverService.CreateDefaultService();
            service.HideCommandPromptWindow = true;
            using (IWebDriver driver = new ChromeDriver(service, options, TimeSpan.FromSeconds(300)))
            {
                try
                {
                    // For the Instagram search flow, always make sure we're logged
                    // in. Login() skips itself if the profile is already logged in,
                    // auto-fills when credentials are provided, and otherwise waits
                    // for you to log in by hand in the window.
                    if (!string.IsNullOrWhiteSpace(searchTerm))
                    {
                        Login(driver, username, password);
                    }
                    else if (!string.IsNullOrWhiteSpace(username) &&
                             !string.IsNullOrWhiteSpace(password))
                    {
                        Login(driver, username, password);
                    }

                    var wait = new WebDriverWait(driver, TimeSpan.FromSeconds(30));

                    if (!string.IsNullOrWhiteSpace(searchTerm))
                    {
                        // Use Instagram's own search box to reach the profile.
                        // The search UI is the most fragile part of the flow, so
                        // if it fails for any reason, fall back to navigating
                        // straight to the profile URL — which is reliable when
                        // logged in and keeps an unattended daily run from crashing.
                        try
                        {
                            SearchAndOpen(driver, searchTerm);
                        }
                        catch (WebDriverException ex)
                        {
                            Console.WriteLine("Search flow failed (" + ex.Message +
                                "). Navigating directly to the profile instead.");
                            driver.Navigate().GoToUrl(
                                "https://www.instagram.com/" + searchTerm.Trim().ToLower() + "/");
                        }
                    }
                    else
                    {
                        // Open the requested page directly.
                        driver.Navigate().GoToUrl(url);
                    }

                    // Wait until the document is fully loaded.
                    wait.Until(d => ((IJavaScriptExecutor)d)
                        .ExecuteScript("return document.readyState")
                        .ToString() == "complete");

                    // Read the information we care about.
                    string title = driver.Title;
                    string bodyText = driver.FindElement(By.TagName("body")).Text;

                    // The exact new-activity counts (likes / comments / follow
                    // requests) are NOT in the visible text — they're in an
                    // embedded JSON blob "activity_badge_counts". Parse the page
                    // source for them.
                    string activitySummary = ExtractActivityCounts(driver.PageSource);

                    // Build the text to store. Use the URL we actually landed on
                    // (in search mode there was no starting url).
                    var sb = new StringBuilder();
                    sb.AppendLine("==================================================");
                    sb.AppendLine("URL      : " + driver.Url);
                    sb.AppendLine("Title    : " + title);
                    sb.AppendLine("Captured : " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                    sb.AppendLine("==================================================");
                    sb.AppendLine();
                    sb.AppendLine("---- New activity (notification badge) ----");
                    sb.AppendLine(activitySummary);
                    sb.AppendLine("-------------------------------------------");
                    sb.AppendLine();
                    sb.AppendLine(bodyText);

                    // Also print the counts to the console for a quick look.
                    Console.WriteLine();
                    Console.WriteLine("New activity for this session:");
                    Console.WriteLine(activitySummary);

                    // Store the content into the Notepad (.txt) file.
                    File.WriteAllText(outputFile, sb.ToString(), Encoding.UTF8);

                    Console.WriteLine("Saved page content to: " + Path.GetFullPath(outputFile));

                    // Per-post likes/comments for ERP analysis. Figure out which
                    // profile we're on (the search term, or parsed from the URL),
                    // then pull EVERY post's engagement and save it as an Excel
                    // workbook (with a dated file name and a summary sheet).
                    string profileUser = !string.IsNullOrWhiteSpace(searchTerm)
                        ? searchTerm.Trim().ToLower()
                        : ExtractUsernameFromUrl(driver.Url);

                    if (!string.IsNullOrWhiteSpace(profileUser))
                    {
                        var engagement = FetchPostEngagement(driver, profileUser);
                        if (engagement.Ok && engagement.Rows.Count > 0)
                        {
                            // e.g. taste_of_24_posts_2026-08-04_1015.xlsx next to
                            // the .txt, so each run is kept (not overwritten).
                            string dir = Path.GetDirectoryName(Path.GetFullPath(outputFile));
                            string stamp = DateTime.Now.ToString("yyyy-MM-dd_HHmm");
                            string xlsxPath = Path.Combine(
                                dir, profileUser + "_posts_" + stamp + ".xlsx");

                            SavePostsXlsx(xlsxPath, profileUser, engagement);
                            Console.WriteLine("Saved per-post engagement Excel to: " + xlsxPath);

                            if (engagement.Expected > 0 &&
                                engagement.Rows.Count < engagement.Expected)
                            {
                                Console.WriteLine("NOTE: fetched " + engagement.Rows.Count +
                                    " of " + engagement.Expected + " posts Instagram reports " +
                                    "for this profile (the rest may be throttled/hidden).");
                            }
                        }
                        else
                        {
                            Console.WriteLine("WARNING: could not fetch per-post engagement data. " +
                                (engagement.Error ?? ""));
                        }
                    }
                }
                finally
                {
                    driver.Quit();
                }
            }
        }

        /// <summary>
        /// Parses Instagram's embedded "activity_badge_counts" JSON out of the
        /// page source and returns a readable summary of new likes, comments,
        /// follow requests (relationships), tags and the total badge count.
        /// A count that Instagram reports as null means zero.
        /// </summary>
        private string ExtractActivityCounts(string html)
        {
            // Matches: "total_count":5,"activity_badge_counts":{ ...counts... }
            var m = Regex.Match(html,
                "\"total_count\"\\s*:\\s*(\\d+)\\s*,\\s*\"activity_badge_counts\"\\s*:\\s*\\{([^}]*)\\}");

            if (!m.Success)
                return "Likes: n/a   Comments: n/a   (activity badge not found on page)";

            int total = int.Parse(m.Groups[1].Value);
            string inner = m.Groups[2].Value;

            int likes = ParseBadgeCount(inner, "likes");
            int comments = ParseBadgeCount(inner, "comments");
            int relationships = ParseBadgeCount(inner, "relationships");
            int usertags = ParseBadgeCount(inner, "usertags");

            return
                "Likes         : " + likes + "\r\n" +
                "New comments  : " + comments + "\r\n" +
                "Follow reqs   : " + relationships + "\r\n" +
                "Tags          : " + usertags + "\r\n" +
                "TOTAL badge   : " + total;
        }

        /// <summary>
        /// Reads a single count from the activity_badge_counts JSON fragment.
        /// Returns 0 when the value is null or missing.
        /// </summary>
        private int ParseBadgeCount(string inner, string key)
        {
            var m = Regex.Match(inner, "\"" + key + "\"\\s*:\\s*(\\d+)");
            return m.Success ? int.Parse(m.Groups[1].Value) : 0;
        }

        /// <summary>
        /// Pulls the username out of an Instagram profile URL, e.g.
        /// https://www.instagram.com/taste_of_24/ -> "taste_of_24".
        /// </summary>
        private string ExtractUsernameFromUrl(string url)
        {
            var m = Regex.Match(url ?? "",
                @"instagram\.com/([A-Za-z0-9._]+)/?");
            return m.Success ? m.Groups[1].Value.ToLower() : null;
        }

        /// <summary>
        /// One post's engagement, as pulled from Instagram's private web API.
        /// </summary>
        private class PostRow
        {
            public string Code;
            public string Url;
            public DateTime? PostedLocal;
            public long? Likes;    // null when Instagram hides the like count (-1)
            public long? Comments;
            public string Caption;
        }

        /// <summary>
        /// The result of fetching a profile's post engagement: the rows plus how
        /// many posts Instagram claims the profile has (so we can tell whether we
        /// got them all).
        /// </summary>
        private class EngagementResult
        {
            public bool Ok;
            public string Error;
            public long Expected;              // total posts reported by the profile
            public List<PostRow> Rows = new List<PostRow>();
        }

        /// <summary>
        /// Fetches EVERY post's likes and comments for the given profile — WITHOUT
        /// the Graph API. It runs JavaScript inside the already-logged-in page,
        /// calling the same private web endpoints Instagram's own site uses
        /// (cookies come along automatically):
        ///   1. /api/v1/users/web_profile_info/  -> user id + total post count
        ///   2. /api/v1/feed/user/{id}/          -> paginated posts with exact
        ///      like_count and comment_count for each one.
        ///
        /// Robustness vs. the old version (which stopped at the first hiccup):
        ///   • each page fetch is retried with backoff, so a throttle/429 no
        ///     longer silently truncates the run;
        ///   • posts are de-duplicated by shortcode (pinned posts repeat);
        ///   • it keeps paging while a next cursor exists, and reports the
        ///     profile's expected total so callers can flag a short read.
        /// The JS returns structured data (not CSV) so C# can type the columns.
        /// </summary>
        private EngagementResult FetchPostEngagement(IWebDriver driver, string username)
        {
            // Allow plenty of time — a big account paginates many pages. Keep
            // this under the driver's command timeout (300s) set at startup.
            driver.Manage().Timeouts().AsynchronousJavaScript = TimeSpan.FromSeconds(280);

            const string appId = "936619743392459"; // Instagram web app id (public)

            string js = @"
const done = arguments[arguments.length - 1];
const username = arguments[0];
const appId = arguments[1];
const headers = { 'X-IG-App-ID': appId };
const sleep = (ms) => new Promise(r => setTimeout(r, ms));

// Fetch JSON with retries. Instagram throttles bursts with HTTP 429/5xx or a
// 200 body of {status:'fail'}; on any of those we back off and try again
// instead of giving up (which is what dropped posts before).
async function fetchJson(url, tries) {
  tries = tries || 5;
  for (let i = 0; i < tries; i++) {
    try {
      const r = await fetch(url, { headers });
      if (r.status === 429 || r.status >= 500) { await sleep(2500 * (i + 1)); continue; }
      const j = await r.json();
      if (j && j.status === 'fail') { await sleep(2500 * (i + 1)); continue; }
      return j;
    } catch (e) {
      await sleep(1500 * (i + 1));
    }
  }
  return null;
}

(async () => {
  try {
    // 1) username -> user id (+ how many posts the profile says it has)
    const prof = await fetchJson('/api/v1/users/web_profile_info/?username=' +
        encodeURIComponent(username));
    const user = prof && prof.data && prof.data.user;
    if (!user) { done({ ok: false, error: 'profile not found or not logged in' }); return; }
    const userId = user.id;
    let expected = 0;
    try { expected = user.edge_owner_to_timeline_media.count || 0; } catch (e) {}

    // 2) paginate posts, de-duplicating by shortcode
    const rows = [];
    const seen = {};
    // guard is only a safety ceiling (400 pages * 33 = ~13200 posts).
    let maxId = null, more = true, guard = 0;
    while (more && guard < 400) {
      guard++;
      const url = '/api/v1/feed/user/' + userId + '/?count=33' +
                  (maxId ? '&max_id=' + encodeURIComponent(maxId) : '');
      const j = await fetchJson(url);
      // Null only after all retries failed — stop rather than loop forever, but
      // everything gathered so far is still returned.
      if (!j) break;
      const items = j.items || [];
      for (const it of items) {
        const code = it.code || '';
        if (!code || seen[code]) continue;
        seen[code] = 1;
        rows.push({
          code: code,
          url: 'https://www.instagram.com/p/' + code + '/',
          taken_at: it.taken_at || 0,
          likes: (it.like_count != null ? it.like_count : null),
          comments: (it.comment_count != null ? it.comment_count : null),
          caption: (it.caption && it.caption.text) ? it.caption.text : ''
        });
      }
      maxId = j.next_max_id || null;
      more = !!maxId;          // keep going as long as there's a next cursor
      if (more) await sleep(1000);
    }

    done({ ok: true, expected: expected, rows: rows });
  } catch (e) {
    done({ ok: false, error: (e && e.message ? e.message : String(e)) });
  }
})();
";

            var result = new EngagementResult();
            object raw = ((IJavaScriptExecutor)driver)
                .ExecuteAsyncScript(js, username, appId);

            var map = raw as Dictionary<string, object>;
            if (map == null)
            {
                result.Error = "unexpected response from Instagram.";
                return result;
            }

            if (!(map.TryGetValue("ok", out object okObj) && okObj is bool ok && ok))
            {
                result.Error = map.TryGetValue("error", out object err) ? err?.ToString() : "unknown error.";
                return result;
            }

            result.Ok = true;
            result.Expected = ToLong(map.TryGetValue("expected", out object exp) ? exp : null) ?? 0;

            if (map.TryGetValue("rows", out object rowsObj) &&
                rowsObj is System.Collections.IEnumerable rowsEnum)
            {
                foreach (var item in rowsEnum)
                {
                    if (!(item is Dictionary<string, object> r))
                        continue;

                    long likes = ToLong(r.TryGetValue("likes", out object lk) ? lk : null) ?? -1;
                    long comments = ToLong(r.TryGetValue("comments", out object cm) ? cm : null) ?? -1;
                    long takenAt = ToLong(r.TryGetValue("taken_at", out object ta) ? ta : null) ?? 0;

                    result.Rows.Add(new PostRow
                    {
                        Code = r.TryGetValue("code", out object c) ? c?.ToString() : "",
                        Url = r.TryGetValue("url", out object u) ? u?.ToString() : "",
                        PostedLocal = takenAt > 0
                            ? DateTimeOffset.FromUnixTimeSeconds(takenAt).ToLocalTime().DateTime
                            : (DateTime?)null,
                        Likes = likes >= 0 ? likes : (long?)null,
                        Comments = comments >= 0 ? comments : (long?)null,
                        Caption = r.TryGetValue("caption", out object cap) ? cap?.ToString() : ""
                    });
                }
            }

            Console.WriteLine("Fetched engagement for " + result.Rows.Count + " posts" +
                (result.Expected > 0 ? " (profile reports " + result.Expected + ")." : "."));
            return result;
        }

        /// <summary>
        /// Converts a value returned from JavaScript (which Selenium hands back as
        /// long, double, or string) into a long. Returns null when it can't.
        /// </summary>
        private static long? ToLong(object o)
        {
            if (o == null) return null;
            if (o is long l) return l;
            if (o is int i) return i;
            if (o is double d) return (long)d;
            return long.TryParse(o.ToString(), out long p) ? p : (long?)null;
        }

        /// <summary>
        /// Writes the fetched posts into an Excel workbook with two sheets:
        ///   • "Summary" — page name, capture date, totals and averages.
        ///   • "Posts"   — one row per post with typed Likes/Comments numbers and
        ///                 a real date column, newest first.
        /// </summary>
        private void SavePostsXlsx(string path, string username, EngagementResult data)
        {
            var rows = data.Rows.OrderByDescending(r => r.PostedLocal ?? DateTime.MinValue).ToList();

            long totalLikes = rows.Where(r => r.Likes.HasValue).Sum(r => r.Likes.Value);
            long totalComments = rows.Where(r => r.Comments.HasValue).Sum(r => r.Comments.Value);
            int likedPosts = rows.Count(r => r.Likes.HasValue);
            int commentedPosts = rows.Count(r => r.Comments.HasValue);

            using (var wb = new XLWorkbook())
            {
                // ---- Summary sheet ----
                var s = wb.AddWorksheet("Summary");
                s.Cell(1, 1).Value = "Instagram page";
                s.Cell(1, 2).Value = "@" + username;
                s.Cell(2, 1).Value = "Captured on";
                s.Cell(2, 2).Value = DateTime.Now;
                s.Cell(2, 2).Style.DateFormat.Format = "yyyy-mm-dd hh:mm";
                s.Cell(3, 1).Value = "Posts fetched";
                s.Cell(3, 2).Value = rows.Count;
                s.Cell(4, 1).Value = "Posts reported by profile";
                s.Cell(4, 2).Value = data.Expected;
                s.Cell(5, 1).Value = "Total likes";
                s.Cell(5, 2).Value = totalLikes;
                s.Cell(6, 1).Value = "Total comments";
                s.Cell(6, 2).Value = totalComments;
                s.Cell(7, 1).Value = "Average likes / post";
                s.Cell(7, 2).Value = likedPosts > 0 ? Math.Round((double)totalLikes / likedPosts, 1) : 0;
                s.Cell(8, 1).Value = "Average comments / post";
                s.Cell(8, 2).Value = commentedPosts > 0 ? Math.Round((double)totalComments / commentedPosts, 1) : 0;
                s.Range(1, 1, 8, 1).Style.Font.Bold = true;
                s.Columns().AdjustToContents();

                // ---- Posts sheet ----
                var p = wb.AddWorksheet("Posts");
                string[] headersRow = { "#", "Posted", "Likes", "Comments", "Shortcode", "URL", "Caption" };
                for (int c = 0; c < headersRow.Length; c++)
                    p.Cell(1, c + 1).Value = headersRow[c];
                p.Row(1).Style.Font.Bold = true;

                int row = 2;
                foreach (var r in rows)
                {
                    p.Cell(row, 1).Value = row - 1;
                    if (r.PostedLocal.HasValue)
                    {
                        p.Cell(row, 2).Value = r.PostedLocal.Value;
                        p.Cell(row, 2).Style.DateFormat.Format = "yyyy-mm-dd hh:mm";
                    }
                    if (r.Likes.HasValue) p.Cell(row, 3).Value = r.Likes.Value;
                    else p.Cell(row, 3).Value = "hidden";
                    if (r.Comments.HasValue) p.Cell(row, 4).Value = r.Comments.Value;
                    else p.Cell(row, 4).Value = "hidden";
                    p.Cell(row, 5).Value = r.Code;
                    p.Cell(row, 6).Value = r.Url;
                    p.Cell(row, 7).Value = r.Caption;
                    row++;
                }

                p.SheetView.FreezeRows(1);
                p.Columns(1, 6).AdjustToContents();
                p.Column(7).Width = 60;   // caption — keep readable, don't over-stretch

                wb.SaveAs(path);
            }
        }

        /// <summary>
        /// Ensures we end up logged into Instagram.
        /// 1. If the (persistent) profile is already logged in, does nothing.
        /// 2. Otherwise fills and submits the login form.
        /// 3. Then waits up to 2 minutes for the real 'sessionid' cookie to
        ///    appear — which is the only reliable proof of a successful login.
        ///    During that window you can finish any 2FA / checkpoint / CAPTCHA,
        ///    or simply log in by hand in the browser; either way it's detected.
        /// </summary>
        private void Login(IWebDriver driver, string username, string password)
        {
            // Single navigation straight to the login page (going to home first
            // made Instagram's "Log in as ..." screen appear twice). Cookies are
            // readable here because we're already on the instagram.com domain.
            driver.Navigate().GoToUrl("https://www.instagram.com/accounts/login/");
            System.Threading.Thread.Sleep(3000);

            if (IsLoggedIn(driver))
            {
                Console.WriteLine("Already logged in (session cookie present) — skipping login form.");
                return;
            }

            var wait = new WebDriverWait(driver, TimeSpan.FromSeconds(30));

            // Cookie consent banner may appear first (region-dependent).
            TryClickByText(driver, "Allow all cookies");
            TryClickByText(driver, "Only allow essential cookies");
            TryClickByText(driver, "Allow essential and optional cookies");

            // Instagram may show a saved-account tile ("Log in as <name>" /
            // "Continue as <name>") instead of the form. If the email field isn't
            // there but such a tile is, reveal the real form via "Log into another
            // account" / "Switch accounts" so we can type the credentials.
            if (FindFirstByName(driver, "email", "username") == null)
            {
                TryClickByText(driver, "Log into another account");
                TryClickByText(driver, "Switch accounts");
                TryClickByText(driver, "Log In");
                System.Threading.Thread.Sleep(2000);
            }

            bool hasCredentials = !string.IsNullOrWhiteSpace(username) &&
                                  !string.IsNullOrWhiteSpace(password);

            if (hasCredentials)
                Console.WriteLine("Logging in as " + username + " ...");
            else
                Console.WriteLine("No credentials set (IG_USER / IG_PASS). " +
                                  "Please log in by hand in the browser window...");

            // Field names vary by Instagram login variant:
            //   plain HTML page -> "email" / "pass"  (submit is <input type=submit>)
            //   React app       -> "username" / "password" (submit is <button>)
            IWebElement userField = null, passField = null;
            if (hasCredentials)
            {
                try
                {
                    wait.Until(d => FindFirstByName(d, "email", "username") != null);
                    userField = FindFirstByName(driver, "email", "username");
                    passField = FindFirstByName(driver, "pass", "password");
                }
                catch (WebDriverTimeoutException)
                {
                    // Fall through to the manual-login wait below.
                }
            }

            if (hasCredentials && userField != null && passField != null)
            {
                // Fill reliably (verified), then submit.
                FillField(driver, userField, username);
                FillField(driver, passField, password);

                // Submit. Instagram's CAA/React login form's clickable control is
                // a <div role="button" aria-label="Log In"> — the real
                // <input type=submit> is hidden+disabled, and a raw form.submit()
                // won't work because JS must encrypt the password first. So we click
                // the aria-label button (verified against the live page). Fall back
                // to other variants / the text just in case.
                bool submitted =
                    TryClick(driver, By.CssSelector("div[role='button'][aria-label='Log In']")) ||
                    TryClick(driver, By.CssSelector("[aria-label='Log In']")) ||
                    TryClick(driver, By.CssSelector("button[type='submit']")) ||
                    TryClick(driver, By.XPath(
                        "//div[@role='button'][.//span[normalize-space(text())='Log in' " +
                        "or normalize-space(text())='Log In']]"));

                if (!submitted)
                    Console.WriteLine("WARNING: could not find the Log In button to click.");
            }
            else if (hasCredentials)
            {
                Console.WriteLine("Could not find the login fields. Log in manually in the window...");
            }

            // Wait for the REAL signal of success: the sessionid cookie. This
            // window (up to 2 min) is your chance to clear any 2FA / checkpoint /
            // CAPTCHA — or log in by hand if the auto-fill was rejected.
            Console.WriteLine("Waiting for login to complete " +
                              "(finish any 2FA / checkpoint in the browser window)...");
            bool ok = WaitForLogin(driver, TimeSpan.FromSeconds(120));

            // Dismiss common post-login dialogs (best-effort).
            TryClickByText(driver, "Not now");
            TryClickByText(driver, "Not Now");
            TryClickByText(driver, "Save info");

            if (ok)
                Console.WriteLine("Login successful (session cookie present).");
            else
                Console.WriteLine("WARNING: still not logged in after waiting. " +
                                  "Content will be the logged-out view.");
        }

        /// <summary>
        /// True when Instagram's authenticated 'sessionid' cookie is present —
        /// the reliable indicator that we are logged in.
        /// </summary>
        private bool IsLoggedIn(IWebDriver driver)
        {
            try
            {
                var c = driver.Manage().Cookies.GetCookieNamed("sessionid");
                return c != null && !string.IsNullOrEmpty(c.Value);
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// Polls until the sessionid cookie appears or the timeout elapses.
        /// Lets a human finish 2FA / checkpoints in the meantime.
        /// </summary>
        private bool WaitForLogin(IWebDriver driver, TimeSpan timeout)
        {
            DateTime end = DateTime.UtcNow + timeout;
            while (DateTime.UtcNow < end)
            {
                if (IsLoggedIn(driver))
                    return true;
                System.Threading.Thread.Sleep(2000);
            }
            return IsLoggedIn(driver);
        }

        /// <summary>
        /// Reliably sets a text field's value and verifies it. SendKeys can drop
        /// characters on Instagram's inputs, so after typing we check the actual
        /// value and, if it doesn't match, set it via JavaScript and fire the
        /// input/change events the form's handlers listen for.
        /// </summary>
        private void FillField(IWebDriver driver, IWebElement field, string value)
        {
            // Focus and clear whatever is there.
            field.Click();
            try
            {
                field.SendKeys(Keys.Control + "a");
                field.SendKeys(Keys.Delete);
            }
            catch (WebDriverException) { /* some inputs reject select-all; ignore */ }

            // First attempt: normal typing (fires real key events).
            field.SendKeys(value);
            System.Threading.Thread.Sleep(300);

            // Verify — did every character land?
            string current = field.GetAttribute("value") ?? "";
            if (current == value)
                return;

            Console.WriteLine("Field typing was incomplete ('" + current +
                              "') — correcting via JavaScript.");

            // Fallback: set the value directly and dispatch the events frameworks
            // (React) require so they register the change.
            ((IJavaScriptExecutor)driver).ExecuteScript(
                "var el = arguments[0], v = arguments[1];" +
                "el.value = v;" +
                "el.dispatchEvent(new Event('input',  { bubbles: true }));" +
                "el.dispatchEvent(new Event('change', { bubbles: true }));",
                field, value);
            System.Threading.Thread.Sleep(300);
        }

        /// <summary>
        /// Types the given term into Instagram's search box, waits for the
        /// results dropdown, and clicks the profile result that matches.
        /// </summary>
        private void SearchAndOpen(IWebDriver driver, string term)
        {
            Console.WriteLine("Searching Instagram for: " + term);
            driver.Navigate().GoToUrl("https://www.instagram.com/");

            var wait = new WebDriverWait(driver, TimeSpan.FromSeconds(30));
            System.Threading.Thread.Sleep(3000); // let the home UI settle

            // The search input isn't always visible until the "Search" nav is
            // clicked. Try to find it; if missing, open the Search panel first.
            IWebElement searchInput = FindSearchInput(driver);
            if (searchInput == null)
            {
                TryClick(driver, By.XPath(
                    "//a[@aria-label='Search'] | //*[@aria-label='Search'] | " +
                    "//span[normalize-space(text())='Search']"));
                System.Threading.Thread.Sleep(1500);
                searchInput = wait.Until(d => FindSearchInput(d));
            }

            if (searchInput == null)
                throw new NoSuchElementException("Could not find Instagram's search input.");

            searchInput.Clear();
            searchInput.SendKeys(term);

            // Wait for the results dropdown to populate, then click the profile
            // whose href matches the term (e.g. /taste_of_24/). Fall back to the
            // first result link if an exact href isn't found.
            System.Threading.Thread.Sleep(3500);

            var exact = By.CssSelector("a[href='/" + term.Trim().ToLower() + "/']");
            if (!TryClick(driver, exact))
            {
                Console.WriteLine("Exact match not found — clicking the first result.");
                var firstResult = By.XPath(
                    "//a[contains(@href,'/') and .//img] | //a[starts-with(@href,'/')]");
                if (!TryClick(driver, firstResult))
                    throw new NoSuchElementException(
                        "No search results were clickable for '" + term + "'.");
            }

            // Let the profile page load after the SPA navigation.
            System.Threading.Thread.Sleep(3000);
        }

        /// <summary>
        /// Finds Instagram's search text box across its markup variants.
        /// Returns null if it isn't currently on the page.
        /// </summary>
        private IWebElement FindSearchInput(IWebDriver driver)
        {
            By[] candidates =
            {
                By.CssSelector("input[aria-label='Search input']"),
                By.CssSelector("input[placeholder='Search']"),
                By.CssSelector("input[aria-label='Search']"),
                By.CssSelector("input[type='text']")
            };

            foreach (var by in candidates)
            {
                var matches = driver.FindElements(by);
                foreach (var el in matches)
                {
                    if (el.Displayed && el.Enabled)
                        return el;
                }
            }
            return null;
        }

        /// <summary>
        /// Returns the first element matching any of the given name attributes,
        /// or null if none are present. Lets us support multiple field-name
        /// variants (e.g. "email" vs "username").
        /// </summary>
        private IWebElement FindFirstByName(IWebDriver driver, params string[] names)
        {
            foreach (string name in names)
            {
                var matches = driver.FindElements(By.Name(name));
                if (matches.Count > 0)
                    return matches[0];
            }
            return null;
        }

        /// <summary>
        /// Clicks the first element containing the given text if present.
        /// Returns quietly if it isn't found — used for optional popups.
        /// </summary>
        private void TryClickByText(IWebDriver driver, string text)
        {
            TryClick(driver, By.XPath("//*[normalize-space(text())='" + text + "']"));
        }

        /// <summary>
        /// Attempts to click the first element matched by <paramref name="by"/>.
        /// Returns true if a click happened, false if nothing matched or it
        /// wasn't clickable. Never throws — used for best-effort UI actions.
        /// </summary>
        private bool TryClick(IWebDriver driver, By by)
        {
            try
            {
                var matches = driver.FindElements(by);
                if (matches.Count == 0)
                    return false;

                matches[0].Click();
                System.Threading.Thread.Sleep(1500);
                return true;
            }
            catch (WebDriverException)
            {
                // Not clickable / stale / detached — treat as "couldn't click".
                return false;
            }
        }
    }

    /// <summary>
    /// One Instagram page to read, as listed on the "Pages" sheet of the
    /// accounts workbook. Either <see cref="SearchTerm"/> or <see cref="PageUrl"/>
    /// identifies the page; <see cref="OutputFile"/> is optional.
    /// </summary>
    public class PageEntry
    {
        public string SearchTerm { get; set; }
        public string PageUrl { get; set; }
        public string OutputFile { get; set; }
    }

    /// <summary>
    /// The single shared login plus the list of pages to read, loaded from the
    /// Excel workbook that sits next to the program.
    /// </summary>
    public class AccountsConfig
    {
        public string Username { get; set; }
        public string Password { get; set; }
        public List<PageEntry> Pages { get; } = new List<PageEntry>();
    }

    /// <summary>
    /// Entry point so the project runs directly (F5) instead of Visual Studio
    /// asking to attach to a process.
    ///
    /// Credentials and the list of Instagram pages now live in an Excel file
    /// ("accounts.xlsx") that sits in the SAME FOLDER as this program, so you can
    /// add as many pages as you like without touching the code or rebuilding.
    /// The workbook has two sheets:
    ///   • "Login" — one shared IG_Username / IG_Password used for every page.
    ///   • "Pages" — one row per page: SearchTerm, PageURL, OutputFile.
    /// If the file doesn't exist yet, the program creates a ready-to-edit
    /// template (pre-filled with the previous account) and then exits so you can
    /// review it.
    /// </summary>
    public static class Program
    {
        // Name of the workbook the program looks for next to itself.
        private const string AccountsFileName = "accounts.xlsx";

        public static void Main(string[] args)
        {
            // Locate accounts.xlsx next to the running program (the .exe folder),
            // unless a different .xlsx path is passed as the first argument.
            string accountsPath = Path.Combine(AppContext.BaseDirectory, AccountsFileName);
            if (args.Length > 0 && args[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                accountsPath = Path.GetFullPath(args[0]);

            // First run: drop a template the user can fill in, then stop.
            if (!File.Exists(accountsPath))
            {
                CreateTemplate(accountsPath);
                Console.WriteLine("No accounts file was found, so a template was created:");
                Console.WriteLine("  " + accountsPath);
                Console.WriteLine();
                Console.WriteLine("Open it in Excel, fill in your login on the 'Login' sheet and");
                Console.WriteLine("add one row per Instagram page on the 'Pages' sheet, then run again.");
                return;
            }

            AccountsConfig config;
            try
            {
                config = ReadAccounts(accountsPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("ERROR: could not read '" + accountsPath + "': " + ex.Message);
                return;
            }

            if (config.Pages.Count == 0)
            {
                Console.WriteLine("No pages listed on the 'Pages' sheet of " + accountsPath + ".");
                Console.WriteLine("Add at least one SearchTerm or PageURL row and run again.");
                return;
            }

            // All outputs are written next to the accounts file so everything for
            // this run stays together.
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(accountsPath));

            // Dedicated, persistent automation profile (NOT your live Chrome
            // profile — Chrome 136+ forbids automating that, and copied cookies
            // can't be decrypted anyway). It starts empty; you log into Instagram
            // ONCE in the window, and this folder remembers the session for every
            // future run. No cloning, no decrypt errors.
            //
            // The profile lives in a "ChromeProfile" folder next to the program
            // itself, so nothing depends on a machine-specific absolute path and
            // the whole app stays self-contained/portable. Set the IG_PROFILE_DIR
            // environment variable to override the location if you ever need to.
            string automationUserData =
                Environment.GetEnvironmentVariable("IG_PROFILE_DIR");
            if (string.IsNullOrWhiteSpace(automationUserData))
                automationUserData = Path.Combine(AppContext.BaseDirectory, "ChromeProfile");
            automationUserData = Path.GetFullPath(automationUserData);
            Directory.CreateDirectory(automationUserData);
            Console.WriteLine("Using dedicated Chrome profile at: " + automationUserData);
            Console.WriteLine("Loaded " + config.Pages.Count + " page(s) from " + accountsPath);

            var reader = new PageReader(
                headless: false,
                userDataDir: automationUserData,
                profileDirectory: "Default");

            // Read every page listed in the workbook, one after another. The
            // shared login is only actually typed on the first page that needs
            // it — after that the profile stays logged in, so later pages reuse
            // the session automatically. One page failing must not stop the rest.
            int index = 0;
            foreach (var page in config.Pages)
            {
                index++;
                string label = !string.IsNullOrWhiteSpace(page.SearchTerm)
                    ? page.SearchTerm
                    : page.PageUrl;

                Console.WriteLine();
                Console.WriteLine("=== Page " + index + " of " + config.Pages.Count +
                                  ": " + label + " ===");

                // Work out where to save this page's .txt. Use the OutputFile from
                // the sheet if given, otherwise derive a sensible name from the
                // page. Relative names land in the accounts-file folder.
                string outputFile = ResolveOutputFile(page, outputDir);

                try
                {
                    reader.ReadAndSave(
                        url: string.IsNullOrWhiteSpace(page.SearchTerm) ? page.PageUrl : null,
                        outputFile: outputFile,
                        username: config.Username,
                        password: config.Password,
                        searchTerm: string.IsNullOrWhiteSpace(page.SearchTerm) ? null : page.SearchTerm);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("ERROR reading '" + label + "': " + ex.Message);
                    Console.WriteLine("Continuing with the next page...");
                }
            }

            Console.WriteLine();
            Console.WriteLine("Done. Processed " + config.Pages.Count + " page(s).");
        }

        /// <summary>
        /// Decides the output .txt path for a page. Priority:
        ///   1. The OutputFile cell from the sheet (relative -> next to accounts).
        ///   2. "&lt;searchterm&gt;.txt" when searching by name.
        ///   3. "&lt;username-from-url&gt;.txt" when a profile URL is given.
        ///   4. "output.txt" as a last resort.
        /// </summary>
        private static string ResolveOutputFile(PageEntry page, string outputDir)
        {
            string name = page.OutputFile;

            if (string.IsNullOrWhiteSpace(name))
            {
                if (!string.IsNullOrWhiteSpace(page.SearchTerm))
                    name = page.SearchTerm.Trim().ToLower();
                else
                {
                    var m = Regex.Match(page.PageUrl ?? "", @"instagram\.com/([A-Za-z0-9._]+)/?");
                    name = m.Success ? m.Groups[1].Value.ToLower() : "output";
                }
            }

            if (!name.EndsWith(".txt", StringComparison.OrdinalIgnoreCase))
                name += ".txt";

            // Keep bare file names inside the accounts folder; honour any path the
            // user typed in the cell.
            return Path.IsPathRooted(name) ? name : Path.Combine(outputDir, name);
        }

        /// <summary>
        /// Reads the shared login and the page list from the Excel workbook.
        /// The "Login" sheet is a two-column key/value list (IG_Username /
        /// IG_Password). The "Pages" sheet has a header row followed by one row
        /// per page (SearchTerm, PageURL, OutputFile). Columns are matched by
        /// header name, so their order doesn't matter and extra columns are OK.
        /// </summary>
        private static AccountsConfig ReadAccounts(string path)
        {
            var config = new AccountsConfig();

            using (var wb = new XLWorkbook(path))
            {
                // ---- Login sheet: key/value pairs in the first two columns ----
                var login = wb.Worksheets.FirstOrDefault(w =>
                    w.Name.Equals("Login", StringComparison.OrdinalIgnoreCase));
                if (login != null)
                {
                    foreach (var row in login.RowsUsed())
                    {
                        string key = row.Cell(1).GetString().Trim();
                        string val = row.Cell(2).GetString().Trim();
                        if (key.Equals("IG_Username", StringComparison.OrdinalIgnoreCase))
                            config.Username = val;
                        else if (key.Equals("IG_Password", StringComparison.OrdinalIgnoreCase))
                            config.Password = val;
                    }
                }

                // ---- Pages sheet: header row + one row per page ----
                var pages = wb.Worksheets.FirstOrDefault(w =>
                    w.Name.Equals("Pages", StringComparison.OrdinalIgnoreCase))
                    ?? wb.Worksheets.FirstOrDefault(w =>
                        !w.Name.Equals("Login", StringComparison.OrdinalIgnoreCase));

                if (pages != null)
                {
                    var used = pages.RowsUsed().ToList();
                    if (used.Count > 0)
                    {
                        // Map header name -> column number (case-insensitive).
                        var cols = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                        foreach (var cell in used[0].CellsUsed())
                            cols[cell.GetString().Trim()] = cell.Address.ColumnNumber;

                        string Get(IXLRow row, string header) =>
                            cols.TryGetValue(header, out int c) ? row.Cell(c).GetString().Trim() : "";

                        foreach (var row in used.Skip(1))
                        {
                            var entry = new PageEntry
                            {
                                SearchTerm = Get(row, "SearchTerm"),
                                PageUrl = Get(row, "PageURL"),
                                OutputFile = Get(row, "OutputFile")
                            };

                            // Skip blank rows.
                            if (string.IsNullOrWhiteSpace(entry.SearchTerm) &&
                                string.IsNullOrWhiteSpace(entry.PageUrl))
                                continue;

                            config.Pages.Add(entry);
                        }
                    }
                }
            }

            return config;
        }

        /// <summary>
        /// Creates a ready-to-edit accounts.xlsx with a "Login" sheet and a
        /// "Pages" sheet, pre-filled with the account this program shipped with
        /// so the very first run works without extra typing.
        /// </summary>
        private static void CreateTemplate(string path)
        {
            using (var wb = new XLWorkbook())
            {
                // Login sheet — one shared account for every page. Left BLANK on
                // purpose: no credentials are baked into the program. Type your
                // Instagram login into the value cells (column B) once.
                var login = wb.AddWorksheet("Login");
                login.Cell(1, 1).Value = "IG_Username";
                login.Cell(2, 1).Value = "IG_Password";
                login.Column(1).Style.Font.Bold = true;
                login.Columns().AdjustToContents();

                // Pages sheet — one row per Instagram page to read.
                var pages = wb.AddWorksheet("Pages");
                pages.Cell(1, 1).Value = "SearchTerm";
                pages.Cell(1, 2).Value = "PageURL";
                pages.Cell(1, 3).Value = "OutputFile";
                pages.Row(1).Style.Font.Bold = true;

                // One example row (edit or add more). Fill SearchTerm to search by
                // name, OR PageURL for a direct profile link — not both.
                pages.Cell(2, 1).Value = "taste_of_24";
                pages.Cell(2, 3).Value = "taste_of_24.txt";
                pages.Columns().AdjustToContents();

                wb.SaveAs(path);
            }
        }
    }
}
