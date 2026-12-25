using System.Globalization;
using System.Net;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Hosting.Server;
using Microsoft.AspNetCore.Hosting.Server.Features;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using OfficeOpenXml;
using Xunit;

namespace BiddingApp.Tests;

public sealed class BiddingTests : IAsyncLifetime
{
    private readonly DirectoryInfo _root = Directory.CreateTempSubdirectory("BiddingAppTests-");
    private readonly HttpClient _client = new(new HttpClientHandler { AllowAutoRedirect = false, UseProxy = false });
    private IHost _host = null!;
    private string Workbook => Path.Combine(_root.FullName, "Players.xlsx");

    public async Task InitializeAsync()
    {
        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
        using (var package = new ExcelPackage())
        {
            var sheet = package.Workbook.Worksheets.Add("Players");
            sheet.Cells["A1"].LoadFromArrays(new object[][]
            {
                ["Id", "Name", "Category", "Skill", "ImagePath", "Status", "Team", "SoldPrice"],
                [1, "First player", "Grade A", "Batting", "", "Pending", "", 0],
                [2, "Second player", "Grade A", "Bowling", "", "Pending", "", 0],
                [3, "Third player", "Grade B", "Bowling", "", "Pending", "", 0]
            });
            var teams = package.Workbook.Worksheets.Add("Teams");
            teams.Cells["A1"].LoadFromArrays(new object[][]
            {
                ["Team", "TotalPoints", "PlayersBought", "PointsSpent", "RemainingPoints"]
            });
            for (int i = 1; i <= 8; i++)
                teams.Cells[i + 1, 1].LoadFromArrays(new object[][] { [$"Team {i}", 1000, 0, 0, 1000] });
            package.SaveAs(new FileInfo(Workbook));
        }

        _host = Program.CreateHostBuilder(["--urls", "http://127.0.0.1:0"])
            .UseContentRoot(_root.FullName)
            .Build();
        Assert.Equal(_root.FullName, _host.Services.GetRequiredService<IWebHostEnvironment>().ContentRootPath);
        await _host.StartAsync();
        var server = _host.Services.GetRequiredService<IServer>();
        _client.BaseAddress = new Uri(server.Features.Get<IServerAddressesFeature>()!.Addresses.Single());
    }

    [Fact]
    public async Task WelcomeAndCategoryNavigationLeaveWorkbookUnchanged()
    {
        var original = File.ReadAllBytes(Workbook);
        var welcome = await _client.GetStringAsync("/");
        var text = PageText(Regex.Match(welcome, @"<body\b.*?</body>", RegexOptions.Singleline).Value);
        Assert.Contains("Welcome to", text);
        Assert.Contains("APL Bidding", text);
        Assert.Contains("February 6 & 7", text);
        Assert.Contains("Durgamba Public Ground", text);
        Assert.Contains("Alankar", text);
        var welcomeContent = Regex.Match(welcome, @"<main\b.*?</main>", RegexOptions.Singleline).Value;
        Assert.Matches(@"<img\b[^>]*\bsrc=""/images/APL\.jpg[?""]", welcomeContent);
        Assert.Matches(@"<img\b[^>]*\bsrc=""/images/SSA\.jpg[?""]", welcomeContent);
        var start = Regex.Match(welcome, @"<a\b[^>]*\bhref=""/Player/Play""[^>]*>.*?</a>", RegexOptions.Singleline);
        Assert.Contains("Start Bidding", PageText(start.Value));

        var categories = await _client.GetStringAsync("/Player/Categories");
        Assert.Matches(@"<a\b[^>]*\bhref=""/""", categories);
        Assert.Matches(@"<form\b[^>]*\baction=""/Player/Play""", categories);
        foreach (var grade in new[] { "Grade A", "Grade B", "Grade C" })
            Assert.Matches($@"<option\b[^>]*>\s*{grade}\s*</option>", categories);

        var bidding = await _client.GetStringAsync("/Player/Play?category=Grade%20B");
        var header = Regex.Match(bidding, @"<header\b.*?</header>", RegexOptions.Singleline).Value;
        Assert.Contains("APL Auction", PageText(header));
        Assert.Matches(@"<img\b[^>]*\bsrc=""/images/APL\.jpg[?""]", header);
        Assert.Contains("| APL Auction</title>", bidding);
        Assert.Contains("Third player", bidding);
        Assert.Matches(@"<input\b(?=[^>]*\bname=""category"")[^>]*\bvalue=""Grade B""", bidding);
        Assert.Matches(@"<a\b[^>]*\bhref=""/Player/Categories""", bidding);
        Assert.Equal(original, File.ReadAllBytes(Workbook));
    }

    [Fact]
    public async Task DefaultPlayDrawsEachPlayerAcrossGradesUntilAuctionIsComplete()
    {
        var page = await _client.GetStringAsync("/Player/Play");
        var pending = new HashSet<string> { "1", "2", "3" };
        string? unsold = null;
        foreach (var action in new[] { "Sold", "Unsold", "Sold" })
        {
            Assert.Matches(@"<a\b[^>]*\bhref=""/""", page);
            Assert.DoesNotContain(@"name=""category""", page);
            var id = AssertDraw(page, unsoldCount: 0);
            Assert.True(pending.Remove(id), $"Unexpected player or duplicate draw: {id}");
            Assert.Contains(id == "3" ? "Grade B" : "Grade A", page);
            if (action == "Unsold") unsold = id;

            using var response = await _client.PostAsync($"/Player/{action}", action == "Sold"
                ? Form("Team 8", "100", id, category: null)
                : Form(id: id, category: null));
            Assert.Equal(HttpStatusCode.Redirect, response.StatusCode);
            var location = response.Headers.Location!.OriginalString;
            Assert.Matches(@"^/Player/Play(?:\?|$)", location);
            Assert.DoesNotContain("category=", location, StringComparison.OrdinalIgnoreCase);
            page = await _client.GetStringAsync(location);
        }

        var retryId = AssertDraw(page, unsoldCount: 1);
        Assert.Equal(unsold, retryId);
        Assert.DoesNotContain(@"name=""category""", page);
        AssertProgress(page, sold: 2, unsold: 1, toBid: 1);
        AssertTeam(8, 2, 200m, 800m);
        page = await Sell(Form("Team 8", "100", retryId, category: null, unsoldCount: 1));
        Assert.Contains("Auction complete", page);
        Assert.Matches(@"<a\b[^>]*\bhref=""/""", page);
        AssertProgress(page, sold: 3, unsold: 0);
        AssertTeam(8, 3, 300m, 700m);
        using var package = new ExcelPackage(new FileInfo(Workbook));
        Assert.Equal("Grade B", package.Workbook.Worksheets["Players"].Cells["C4"].Text);
    }

    [Fact]
    public async Task EveryUnsoldPlayerGetsOneAttemptPerRound()
    {
        var page = await _client.GetStringAsync("/Player/Play");
        for (int count = 0; count < 2; count++)
        {
            var remaining = new HashSet<string> { "1", "2", "3" };
            while (remaining.Count > 0)
            {
                var id = AssertDraw(page, count);
                Assert.True(remaining.Remove(id), $"Repeated player {id} in round {count + 1}");
                page = await Submit("Unsold", Form(id: id, category: null, unsoldCount: count));
                int? toBid = remaining.Count == 0 ? 3 : count == 0 ? null : remaining.Count;
                AssertProgress(page, sold: 0, unsold: count == 0 ? 3 - remaining.Count : 3, toBid: toBid);
            }
        }
        AssertDraw(page, unsoldCount: 2);
        AssertScoreboard(page, winner: null);
        using var package = new ExcelPackage(new FileInfo(Workbook));
        var cells = package.Workbook.Worksheets["Players"].Cells;
        Assert.Equal("UnsoldCount", cells["I1"].Text);
        for (int row = 2; row <= 4; row++)
        {
            Assert.Equal("Unsold", cells[row, 6].Text);
            Assert.Equal(2, cells[row, 9].GetValue<int>());
        }
    }

    [Fact]
    public async Task CannotBidOnAnUnsoldPlayerWhileOthersAreWaitingForTheirFirstTurn()
    {
        await Submit("Unsold", Form(id: "1", category: null));
        var saved = File.ReadAllBytes(Workbook);
        using var early = await _client.PostAsync("/Player/Sold",
            Form("Team 3", "25", "1", category: null, unsoldCount: 1));
        Assert.Contains("no longer pending", await early.Content.ReadAsStringAsync());
        Assert.Equal(saved, File.ReadAllBytes(Workbook));
        AssertTeam(3, 0, 0m, 1000m);
    }

    [Theory]
    [InlineData("Skipped", 1, "Players!F4")]
    [InlineData("Unsold", -1, "UnsoldCount")]
    public async Task InvalidRoundDataCannotCauseFalseCompletion(string status, int count, string issue)
    {
        using (var package = new ExcelPackage(new FileInfo(Workbook)))
        {
            var cells = package.Workbook.Worksheets["Players"].Cells;
            cells["F4"].Value = status;
            cells["I1"].Value = "UnsoldCount";
            cells["I4"].Value = count;
            package.Save();
        }
        var original = File.ReadAllBytes(Workbook);
        var page = await _client.GetStringAsync("/Player/Play?category=Grade%20B");
        Assert.Contains(issue, page);
        Assert.DoesNotContain("Category complete", page);
        Assert.Equal(original, File.ReadAllBytes(Workbook));
    }

    [Fact]
    public async Task LegacyUnsoldPlayerStartsAtRoundTwoAndStaleFormsCannotChangeRoundThree()
    {
        using (var package = new ExcelPackage(new FileInfo(Workbook)))
        {
            var cells = package.Workbook.Worksheets["Players"].Cells;
            cells["F4"].Value = " unsold ";
            cells["I1"].Value = "Notes";
            cells["I4"].Value = "Keep this note";
            package.Save();
        }
        const string grade = "Grade B";
        var page = await _client.GetStringAsync("/Player/Play?category=Grade%20B");
        Assert.Equal("3", AssertDraw(page, unsoldCount: 1));
        page = await Submit("Unsold", Form(id: "3", category: grade, unsoldCount: 1));
        Assert.Equal("3", AssertDraw(page, unsoldCount: 2));
        AssertProgress(page, sold: 0, unsold: 1, toBid: 1);

        var original = File.ReadAllBytes(Workbook);
        foreach (var action in new[] { "Sold", "Unsold" })
        {
            using var stale = await _client.PostAsync($"/Player/{action}", Form("Team 2", "10", "3", grade, 1));
            Assert.Contains("no longer pending", await stale.Content.ReadAsStringAsync());
            Assert.Equal(original, File.ReadAllBytes(Workbook));
        }
        var complete = await Sell(Form("Team 2", "10", "3", grade, 2));
        Assert.Contains("Category complete", complete);
        AssertProgress(complete, sold: 1, unsold: 0);
        using var saved = new ExcelPackage(new FileInfo(Workbook));
        var players = saved.Workbook.Worksheets["Players"].Cells;
        Assert.Equal("Sold", players["F4"].Text);
        Assert.Equal("Notes", players["I1"].Text);
        Assert.Equal("Keep this note", players["I4"].Text);
        Assert.Equal("UnsoldCount", players["J1"].Text);
    }

    [Fact]
    public async Task DefaultSaleValidationKeepsThePlayerWithoutAddingAGradeFilter()
    {
        var original = File.ReadAllBytes(Workbook);
        using var response = await _client.PostAsync("/Player/Sold", Form("Team 1", "-50", "3", category: null));
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var page = await response.Content.ReadAsStringAsync();
        Assert.Contains("validation-summary-errors", page);
        Assert.Contains("Third player", page);
        Assert.Contains("Grade B", page);
        Assert.DoesNotContain(@"name=""category""", page);
        Assert.Equal(original, File.ReadAllBytes(Workbook));
    }

    [Theory]
    [InlineData("Sold")]
    [InlineData("Unsold")]
    public async Task ResultPersistsAndRedirectsToNextPlayer(string action)
    {
        using var response = await _client.PostAsync($"/Player/{action}",
            action == "Sold" ? Form("Team 2", "125") : Form());

        Assert.Equal(HttpStatusCode.Redirect, response.StatusCode);
        var next = await _client.GetStringAsync(response.Headers.Location);
        Assert.Contains("Second player", next);
        AssertProgress(next, sold: action == "Sold" ? 1 : 0, unsold: action == "Unsold" ? 1 : 0);
        if (action == "Unsold") AssertScoreboard(next, winner: null);
        using var package = new ExcelPackage(new FileInfo(Workbook));
        var cells = package.Workbook.Worksheets[0].Cells;
        Assert.Equal(action, cells["F2"].Text);
        Assert.Equal(action == "Sold" ? "Team 2" : "", cells["G2"].Text);
        Assert.Equal(action == "Sold" ? 125m : 0m, cells["H2"].GetValue<decimal>());
    }

    [Theory]
    [InlineData("Team 1", "-50")]
    [InlineData("Team 1", "invalid")]
    [InlineData("Team 1", "")]
    [InlineData("Team 1", null)]
    [InlineData("Unknown", "125")]
    [InlineData(null, "125")]
    public async Task InvalidSaleShowsErrorForSamePlayerAndLeavesWorkbookUntouched(string? team, string? price)
    {
        var original = File.ReadAllBytes(Workbook);
        using var response = await _client.PostAsync("/Player/Sold", Form(team, price));

        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var page = await response.Content.ReadAsStringAsync();
        Assert.Contains("validation-summary-errors", page);
        Assert.Contains("First player", page);
        AssertProgress(page, sold: 0, unsold: 0);
        AssertScoreboard(page, winner: null);
        Assert.Equal(original, File.ReadAllBytes(Workbook));
    }

    [Fact]
    public async Task FilteredAuctionRetriesItsUnsoldPlayerBeforeShowingCategoryComplete()
    {
        using var sale = await _client.PostAsync("/Player/Sold", Form("Team 6", "125"));
        Assert.Equal(HttpStatusCode.Redirect, sale.StatusCode);
        using var last = await _client.PostAsync("/Player/Unsold", Form(id: "2"));
        Assert.Equal(HttpStatusCode.Redirect, last.StatusCode);
        var page = await _client.GetStringAsync(last.Headers.Location);
        Assert.Equal("2", AssertDraw(page, unsoldCount: 1));
        AssertProgress(page, sold: 1, unsold: 1, toBid: 1);
        AssertSummary(page, "First player", "Team 6", "125");
        AssertScoreboard(page, "Team 6", (6, "Team 6", 1, 875m));
        AssertTeam(6, 1, 125m, 875m);

        using var invalid = await _client.PostAsync("/Player/Sold", Form("Team 6", "-1", "2", unsoldCount: 1));
        var error = await invalid.Content.ReadAsStringAsync();
        Assert.Contains("validation-summary-errors", error);
        Assert.Equal("2", AssertDraw(error, unsoldCount: 1));
        Assert.Contains(@"name=""category"" value=""Grade A""", error);

        var complete = await Sell(Form("Team 6", "75", "2", unsoldCount: 1));
        Assert.Contains("Category complete", complete);
        AssertProgress(complete, sold: 2, unsold: 0);
        AssertTeam(6, 2, 200m, 800m);
    }

    [Fact]
    public async Task EighthTeamAccumulatesPurchasesAcrossCategoriesAndReportsLastSale()
    {
        var page = await _client.GetStringAsync("/Player/Play?category=Grade%20A");
        Assert.Matches(@"<option[^>]*>\s*Team 7\b", page);
        Assert.Matches(@"<option[^>]*>\s*Team 8\b", page);
        Assert.DoesNotContain("sale-summary", page);
        AssertScoreboard(page, winner: null);
        AssertProgress(page, sold: 0, unsold: 0);

        var first = await Sell(Form("Team 8", "125.5"));
        Assert.Contains("Second player", first);
        AssertSummary(first, "First player", "Team 8", "125.5");
        AssertScoreboard(first, "Team 8", (8, "Team 8", 1, 874.5m));
        AssertTeam(8, 1, 125.5m, 874.5m);

        var last = await Sell(Form("Team 8", "74.5", "3", "Grade B"));
        Assert.Contains("Category complete", last);
        AssertSummary(last, "Third player", "Team 8", "74.5");
        AssertProgress(last, sold: 2, unsold: 0);
        AssertScoreboard(last, "Team 8", (8, "Team 8", 2, 800m));
        AssertTeam(8, 2, 200m, 800m);
        AssertTeam(7, 0, 0m, 1000m);

        var final = await Sell(Form("Team 3", "350", "2"));
        AssertSummary(final, "Second player", "Team 3", "350");
        AssertScoreboard(final, "Team 3", (3, "Team 3", 1, 650m), (8, "Team 8", 2, 800m));
        AssertProgress(final, sold: 3, unsold: 0);
    }

    [Fact]
    public async Task WorkbookTeamCanSpendExactlyItsRemainingBudgetButNoMore()
    {
        using (var package = new ExcelPackage(new FileInfo(Workbook)))
        {
            var teams = package.Workbook.Worksheets["Teams"].Cells;
            teams["A3"].Value = "Falcons";
            teams["B3"].Value = 250;
            package.Save();
        }

        var page = await Sell(Form("Falcons", "100"));
        Assert.Matches(@"<option[^>]*>\s*Falcons\b", page);
        AssertScoreboard(page, "Falcons", (2, "Falcons", 1, 150m));
        var before = File.ReadAllBytes(Workbook);
        using var rejected = await _client.PostAsync("/Player/Sold", Form("Falcons", "150.01", "2"));
        Assert.Equal(HttpStatusCode.OK, rejected.StatusCode);
        var error = await rejected.Content.ReadAsStringAsync();
        Assert.Contains("validation-summary-errors", error);
        Assert.Contains("Second player", error);
        AssertProgress(error, sold: 1, unsold: 0);
        AssertSummary(error, "First player", "Falcons", "100");
        AssertScoreboard(error, "Falcons", (2, "Falcons", 1, 150m));
        Assert.Equal(before, File.ReadAllBytes(Workbook));

        var last = await Sell(Form("Falcons", "150", "2"));
        AssertSummary(last, "Second player", "Falcons", "150");
        AssertScoreboard(last, "Falcons", (2, "Falcons", 2, 0m));
        AssertTeam(2, 2, 250m, 0m);
    }

    [Fact]
    public async Task EditingAnAllocationAfterASalePreservesTheRecordedSpending()
    {
        await Sell(Form("Team 7", "500"));
        using (var package = new ExcelPackage(new FileInfo(Workbook)))
        {
            var sheet = package.Workbook.Worksheets["Teams"];
            sheet.Cells["B8"].Value = 20000;
            sheet.Cells["C8"].Value = 99;
            sheet.Cells["D8"].Value = 0;
            package.Save();
        }

        var page = await Sell(Form("Team 7", "1000", "2"));
        AssertSummary(page, "Second player", "Team 7", "1,000");
        AssertScoreboard(page, "Team 7", (7, "Team 7", 2, 18500m));
        AssertTeam(7, 2, 1500m, 18500m);
    }

    [Fact]
    public async Task TwelfthPurchaseFillsTheTeamAndBlocksEvenAFreeRebid()
    {
        SeedElevenPurchases();
        var page = await Sell(Form("Team 1", "500"));
        Assert.Contains("12 / 14", PageText(page));
        AssertScoreboard(page, "Team 1", (1, "Team 1", 12, 8500m));
        Assert.Matches(@"<option\b[^>]*\bdisabled\b[^>]*>\s*Team 1\b", page);
        Assert.Matches(@"<option\b(?![^>]*\bdisabled\b)[^>]*>\s*Team 2\b", page);
        AssertTeam(1, 12, 11500m, 8500m);
        using (var package = new ExcelPackage(new FileInfo(Workbook)))
        {
            var teams = package.Workbook.Worksheets["Teams"].Cells;
            Assert.Equal("StartingPlayers", teams["F1"].Text);
            Assert.Equal("MaxPurchases", teams["G1"].Text);
            Assert.Equal("TotalPlayers", teams["H1"].Text);
            for (int row = 2; row <= 9; row++)
            {
                Assert.Equal(1, teams[row, 6].GetValue<int>());
                Assert.Equal(12, teams[row, 7].GetValue<int>());
                Assert.Equal(row == 2 ? 13 : 1, teams[row, 8].GetValue<int>());
            }
        }

        await Submit("Unsold", Form(id: "2"));
        var original = File.ReadAllBytes(Workbook);
        using var rejected = await _client.PostAsync("/Player/Sold", Form("Team 1", "0", "2", unsoldCount: 1));
        Assert.Equal(HttpStatusCode.OK, rejected.StatusCode);
        var error = await rejected.Content.ReadAsStringAsync();
        Assert.Contains("is full", error);
        Assert.Equal("2", AssertDraw(error, unsoldCount: 1));
        Assert.Equal(original, File.ReadAllBytes(Workbook));

        var next = await Sell(Form("Team 2", "50", "2", unsoldCount: 1));
        AssertScoreboard(next, "Team 2", (1, "Team 1", 12, 8500m), (2, "Team 2", 1, 950m));
    }

    [Fact]
    public async Task SimultaneousSalesCannotTakeTheSameLastRosterSlot()
    {
        SeedElevenPurchases();
        var requests = await Task.WhenAll(
            _client.PostAsync("/Player/Sold", Form("Team 1", "500", "1")),
            _client.PostAsync("/Player/Sold", Form("Team 1", "500", "2")));
        Assert.Single(requests, r => r.StatusCode == HttpStatusCode.Redirect);
        var rejected = Assert.Single(requests, r => r.StatusCode == HttpStatusCode.OK);
        Assert.Contains("is full", await rejected.Content.ReadAsStringAsync());
        AssertTeam(1, 12, 11500m, 8500m);
        foreach (var response in requests) response.Dispose();
    }

    private void SeedElevenPurchases()
    {
        using var package = new ExcelPackage(new FileInfo(Workbook));
        package.Workbook.Worksheets["Teams"].Cells["B2"].Value = 20000;
        var players = package.Workbook.Worksheets["Players"].Cells;
        for (int id = 4; id <= 14; id++)
            players[id + 1, 1].LoadFromArrays(new object[][] { [id, $"Player {id}", "Grade B", "", "", "Sold", "Team 1", 1000] });
        package.Save();
    }

    [Fact]
    public async Task FullTeamsDoNotEndAnAuctionWithPlayersStillWaiting()
    {
        using (var package = new ExcelPackage(new FileInfo(Workbook)))
        {
            var teams = package.Workbook.Worksheets["Teams"].Cells;
            var players = package.Workbook.Worksheets["Players"].Cells;
            teams["F1"].Value = "StartingPlayers";
            teams["G1"].Value = "MaxPurchases";
            for (int team = 1; team <= 8; team++)
            {
                teams[team + 1, 6].Value = 1;
                teams[team + 1, 7].Value = 1;
                int id = team + 3;
                players[id + 1, 1].LoadFromArrays(new object[][] { [id, $"Player {id}", "Grade B", "", "", "Sold", $"Team {team}", 100] });
            }
            package.Save();
        }

        var page = await _client.GetStringAsync("/Player/Play");
        Assert.Contains("All teams are full", page);
        Assert.DoesNotContain("Auction complete", page);
        Assert.DoesNotContain(@"action=""/Player/Sold""", page);
        Assert.DoesNotContain(@"action=""/Player/Unsold""", page);
        var before = File.ReadAllBytes(Workbook);
        foreach (var action in new[] { "Sold", "Unsold" })
        {
            using var rejected = await _client.PostAsync($"/Player/{action}", Form("Team 1", "0", category: null));
            Assert.Contains("All teams are full", await rejected.Content.ReadAsStringAsync());
        }
        Assert.Equal(before, File.ReadAllBytes(Workbook));
    }

    [Fact]
    public async Task SimultaneousSalesCannotSpendTheSamePointsTwice()
    {
        var requests = await Task.WhenAll(
            _client.PostAsync("/Player/Sold", Form("Team 8", "600", "1")),
            _client.PostAsync("/Player/Sold", Form("Team 8", "600", "2")));
        Assert.Single(requests, r => r.StatusCode == HttpStatusCode.Redirect);
        var rejected = Assert.Single(requests, r => r.StatusCode == HttpStatusCode.OK);
        Assert.Contains("400 points remaining", await rejected.Content.ReadAsStringAsync());
        AssertTeam(8, 1, 600m, 400m);
        foreach (var response in requests) response.Dispose();
    }

    [Theory]
    [InlineData("A3", "Team 1")]
    [InlineData("B3", "invalid")]
    [InlineData("F3", "-1")]
    [InlineData("G3", "2.5")]
    public async Task InvalidTeamConfigurationLeavesTheWorkbookUntouched(string cell, string value)
    {
        using (var package = new ExcelPackage(new FileInfo(Workbook)))
        {
            var teams = package.Workbook.Worksheets["Teams"].Cells;
            teams["F1"].Value = "StartingPlayers";
            teams["G1"].Value = "MaxPurchases";
            teams[cell].Value = value;
            package.Save();
        }
        var original = File.ReadAllBytes(Workbook);
        using var response = await _client.PostAsync("/Player/Sold", Form("Team 8", "500"));
        var page = await response.Content.ReadAsStringAsync();
        Assert.Contains($"Teams!{cell}", page);
        Assert.DoesNotContain("sale-summary", page);
        Assert.Equal(original, File.ReadAllBytes(Workbook));
    }

    [Theory]
    [InlineData("Grade A", "/Player/Play?category=Grade%20A")]
    [InlineData(null, "/Player/Play")]
    public async Task LockedWorkbookRetryPreservesTheCategoryFilter(string? category, string playUrl)
    {
        using (File.Open(Workbook, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            var page = await _client.GetStringAsync(playUrl);
            Assert.Contains("Players.xlsx", page);
            Assert.Matches("(?i)retry|try again", page);
            Assert.Contains($"href=\"{playUrl}\"", page);
            Assert.Equal(category != null, page.Contains("/Player/Categories"));

            using var response = await _client.PostAsync("/Player/Play", Form(category: category));
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);
            Assert.Contains("Players.xlsx", await response.Content.ReadAsStringAsync());
        }

        var recovered = await _client.GetStringAsync(playUrl);
        Assert.Matches(category == null ? "(First|Second|Third) player" : "(First|Second) player", recovered);
    }

    [Theory]
    [InlineData("Grade A", 0)]
    [InlineData(null, 0)]
    [InlineData("Grade A", 1)]
    public async Task LockedSaleKeepsDetailsAndOnlySavesAfterRetry(string? category, int unsoldCount)
    {
        if (unsoldCount == 1)
        {
            await Sell(Form("Team 2", "10", "2"));
            await Submit("Unsold", Form());
        }
        FormUrlEncodedContent Sale() => Form("Team 4", "20.5", category: category, unsoldCount: unsoldCount);
        var original = File.ReadAllBytes(Workbook);
        // Windows can allow reads but deny replacement of an open file.
        var share = OperatingSystem.IsWindows() ? FileShare.Read : FileShare.None;
        using (File.Open(Workbook, FileMode.Open, FileAccess.Read, share))
        {
            using var response = await _client.PostAsync("/Player/Sold", Sale());
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);
            var page = await response.Content.ReadAsStringAsync();
            Assert.Contains("Retry Sold", page);
            Assert.Matches("name=\"team\"[^>]*value=\"Team 4\"", page);
            Assert.Matches("name=\"price\"[^>]*value=\"20.5\"", page);
            if (unsoldCount > 0) Assert.Matches(@"name=""unsoldCount""[^>]*value=""1""", page);
            Assert.Equal(category != null, page.Contains(@"name=""category"""));
        }
        Assert.Equal(original, File.ReadAllBytes(Workbook));
        Assert.Empty(_root.GetFiles("*.tmp"));

        using var retry = await _client.PostAsync("/Player/Sold", Sale());
        Assert.True(retry.StatusCode == HttpStatusCode.Redirect, await retry.Content.ReadAsStringAsync());
        Assert.Equal(category != null, retry.Headers.Location!.OriginalString.Contains("category="));
        using var package = new ExcelPackage(new FileInfo(Workbook));
        Assert.Equal(20.5m, package.Workbook.Worksheets[0].Cells["H2"].GetValue<decimal>());
    }

    [Theory]
    [InlineData("Grade A", "/Player/Play?category=Grade%20A")]
    [InlineData(null, "/Player/Play")]
    public async Task StaleRetryCannotOverwriteARecordedResult(string? category, string playUrl)
    {
        using var sale = await _client.PostAsync("/Player/Sold", Form("Team 1", "0", category: category));
        Assert.Equal(HttpStatusCode.Redirect, sale.StatusCode);
        var sold = File.ReadAllBytes(Workbook);
        using var stale = await _client.PostAsync("/Player/Unsold", Form(category: category));
        var page = await stale.Content.ReadAsStringAsync();
        Assert.Contains("no longer pending", page);
        Assert.Contains($"href=\"{playUrl}\"", page);
        Assert.DoesNotContain("/Player/Categories", page);
        Assert.Equal(sold, File.ReadAllBytes(Workbook));
    }

    private Task<string> Sell(FormUrlEncodedContent form) => Submit("Sold", form);

    private async Task<string> Submit(string action, FormUrlEncodedContent form)
    {
        using var result = await _client.PostAsync($"/Player/{action}", form);
        Assert.True(result.StatusCode == HttpStatusCode.Redirect, await result.Content.ReadAsStringAsync());
        return await _client.GetStringAsync(result.Headers.Location);
    }

    private static string PageText(string page) =>
        Regex.Replace(WebUtility.HtmlDecode(Regex.Replace(page, "<[^>]+>", " ")), @"\s+", " ");

    private static string AssertDraw(string page, int unsoldCount)
    {
        if (unsoldCount > 0) Assert.Contains($"Round {unsoldCount + 1}", PageText(page));
        string PlayerId(string action)
        {
            var form = Regex.Match(page, $@"<form\b[^>]*action=""/Player/{action}""[^>]*>.*?</form>", RegexOptions.Singleline).Value;
            Assert.Matches($@"<input\b(?=[^>]*name=""unsoldCount"")[^>]*value=""{unsoldCount}""", form);
            var field = Regex.Match(form, @"<input\b(?=[^>]*name=""id"")[^>]*value=""(\d+)""");
            Assert.True(field.Success);
            return field.Groups[1].Value;
        }
        var id = PlayerId("Sold");
        Assert.Equal(id, PlayerId("Unsold"));
        return id;
    }

    private static void AssertProgress(string page, int sold, int unsold, int? toBid = null)
    {
        var text = PageText(page);
        Assert.Contains($"{sold} sold", text);
        Assert.Contains($"{unsold} unsold", text);
        Assert.Contains(toBid.HasValue ? $"{toBid} to bid" : $"{3 - sold - unsold} pending", text);
        Assert.Contains($"{sold} / 3", text);
    }

    private static void AssertSummary(string page, string player, string team, string price)
    {
        var summary = Regex.Match(page, @"<(\w+)[^>]*class=""sale-summary""[^>]*>.*?</\1>", RegexOptions.Singleline);
        Assert.Contains(player, summary.Value);
        Assert.Contains(team, summary.Value);
        Assert.Contains(price, summary.Value);
    }

    private static void AssertScoreboard(string page, string? winner,
        params (int Column, string Team, int Count, decimal Remaining)[] purchases)
    {
        var table = Regex.Match(page, @"<table[^>]*class=""scoreboard""[^>]*>.*?</table>", RegexOptions.Singleline);
        Assert.True(table.Success);
        var rows = XElement.Parse(table.Value).Descendants("tr").Select(r => r.Elements().ToArray()).ToArray();
        Assert.Equal(3, rows.Length);
        Assert.All(rows, row =>
        {
            Assert.Equal(9, row.Length);
            Assert.Equal("th", row[0].Name.LocalName);
        });

        var expected = Enumerable.Range(1, 8).ToDictionary(i => i, i => (Team: $"Team {i}", Count: 0, Remaining: 1000m));
        foreach (var (column, team, count, remaining) in purchases) expected[column] = (team, count, remaining);
        foreach (var (column, (team, count, remaining)) in expected)
        {
            foreach (var row in rows)
            {
                Assert.Equal(team, (string?)row[column].Attribute("data-team"));
                var classes = (string?)row[column].Attribute("class") ?? "";
                Assert.Equal(winner == team, classes.Split(' ').Contains("winner"));
            }
            Assert.Equal("th", rows[0][column].Name.LocalName);
            Assert.Equal(team, rows[0][column].Value.Trim());
            Assert.Equal("td", rows[1][column].Name.LocalName);
            Assert.Equal("td", rows[2][column].Name.LocalName);
            Assert.Contains("player-count", (string?)rows[1][column].Attribute("class") ?? "");
            Assert.Contains("remaining-points", (string?)rows[2][column].Attribute("class") ?? "");
            Assert.Equal((count + 1).ToString(), rows[1][column].Value.Trim());
            Assert.Equal(remaining, decimal.Parse(rows[2][column].Value, CultureInfo.InvariantCulture));
        }
    }

    private void AssertTeam(int number, int count, decimal spent, decimal remaining)
    {
        using var package = new ExcelPackage(new FileInfo(Workbook));
        var cells = package.Workbook.Worksheets["Teams"].Cells;
        Assert.Equal(count, cells[number + 1, 3].GetValue<int>());
        Assert.Equal(spent, cells[number + 1, 4].GetValue<decimal>());
        Assert.Equal(remaining, cells[number + 1, 5].GetValue<decimal>());
    }

    private static FormUrlEncodedContent Form(string? team = null, string? price = null, string id = "1",
        string? category = "Grade A", int? unsoldCount = null)
    {
        var fields = new Dictionary<string, string> { ["id"] = id };
        if (category != null) fields["category"] = category;
        if (team != null) fields["team"] = team;
        if (price != null) fields["price"] = price;
        if (unsoldCount.HasValue) fields["unsoldCount"] = unsoldCount.Value.ToString(CultureInfo.InvariantCulture);
        return new FormUrlEncodedContent(fields);
    }

    public async Task DisposeAsync()
    {
        _client.Dispose();
        await _host.StopAsync();
        _host.Dispose();
        _root.Delete(recursive: true);
    }
}
