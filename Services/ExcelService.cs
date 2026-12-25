using System.Globalization;
using BiddingApp.Models;
using OfficeOpenXml;

namespace BiddingApp.Services
{
    public class ExcelService
    {
        private const int TeamCount = 8;
        private const int FirstExtraTeamColumn = 6;
        private const int FirstExtraPlayerColumn = 9;
        private const string UnsoldCountHeader = "UnsoldCount";
        private readonly string _filePath;
        private readonly object _workbookLock = new();

        public ExcelService(IWebHostEnvironment env)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            _filePath = Path.Combine(env.ContentRootPath, "Players.xlsx");
        }

        public (List<Player> Players, Team[] Teams) LoadAuction()
        {
            lock (_workbookLock)
            {
                using var package = new ExcelPackage();
                var (playersSheet, teamsSheet) = LoadSheets(package);
                var players = ReadPlayers(playersSheet).Select(entry => entry.Player).ToList();
                return (players, ReadTeams(teamsSheet, players));
            }
        }

        public UpdateResult TryUpdatePlayer(BidResult result)
        {
            lock (_workbookLock)
            {
                for (int attempt = 0; ; attempt++)
                {
                    try
                    {
                        return UpdateWorkbook(result);
                    }
                    catch (IOException ex) when (attempt < 2 && (ex.HResult & 0xffff) is 32 or 33 or 1175)
                    {
                        // Windows can briefly block a read (32/33) or replacement (1175).
                        // Reload to recheck the player and balance on each attempt.
                        Thread.Sleep(40 * (attempt + 1));
                    }
                }
            }
        }

        private UpdateResult UpdateWorkbook(BidResult result)
        {
            using var package = new ExcelPackage();
            var (sheet, teamsSheet) = LoadSheets(package);
            var rows = ReadPlayers(sheet).ToList();
            var players = rows.Select(entry => entry.Player);
            // Recheck the round under the write lock. A delayed form for the same
            // player must not submit a second result after a new round starts.
            var player = new AuctionRound(players, result.CategoryFilter).Find(result);
            if (player == null) return UpdateResult.NotPending;
            var row = rows.First(entry => entry.Player == player).Row;

            // Check both capacity and points across all grades inside the save lock.
            var teams = ReadTeams(teamsSheet, players);
            if (teams.All(t => t.IsFull)) return UpdateResult.TeamFull;
            if (result.Status == "Sold")
            {
                int index = Array.FindIndex(teams, t => t.Name == result.Team);
                if (index < 0) return UpdateResult.UnknownTeam;
                if (teams[index].IsFull) return UpdateResult.TeamFull;
                if (result.SoldPrice > teams[index].RemainingPoints)
                    return UpdateResult.InsufficientPoints;
                teams[index] = teams[index].WithPurchase(result.SoldPrice);
            }
            else if (result.Status == "Unsold")
            {
                if (player.UnsoldCount == int.MaxValue)
                    throw new InvalidDataException($"Check UnsoldCount in Players row {row}.");

                var column = GetOrAddColumn(sheet, FirstExtraPlayerColumn, UnsoldCountHeader);
                sheet.Cells[row, column].Value = player.UnsoldCount + 1;
            }

            sheet.Cells[row, 6].Value = result.Status;
            sheet.Cells[row, 7].Value = result.Team;
            sheet.Cells[row, 8].Value = result.SoldPrice;
            WriteTeamTotals(teamsSheet, teams);
            SaveWorkbook(package);
            return UpdateResult.Saved;
        }

        private (ExcelWorksheet Players, ExcelWorksheet Teams) LoadSheets(ExcelPackage package)
        {
            using var input = File.OpenRead(_filePath);
            package.Load(input);
            var sheets = package.Workbook.Worksheets;
            return (sheets["Players"] ?? throw new InvalidDataException("The Players sheet is missing."),
                    sheets["Teams"] ?? throw new InvalidDataException("The Teams sheet is missing."));
        }

        private static Team[] ReadTeams(ExcelWorksheet sheet, IEnumerable<Player> players)
        {
            var teams = new Team[TeamCount];
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var starters = FindColumn(sheet, FirstExtraTeamColumn, nameof(Team.StartingPlayers));
            var limit = FindColumn(sheet, FirstExtraTeamColumn, nameof(Team.MaxPurchases));
            for (int i = 0; i < TeamCount; i++)
            {
                int row = i + 2;
                var name = sheet.Cells[row, 1].Text.Trim();
                var points = Convert.ToString(sheet.Cells[row, 2].Value, CultureInfo.InvariantCulture);
                if (name.Length == 0 || !names.Add(name))
                    throw new InvalidDataException($"Enter a unique team name in Teams!A{row}.");
                if (!decimal.TryParse(points, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture,
                    out var total) || total < 0)
                    throw new InvalidDataException($"Enter a non-negative number of points in Teams!B{row}.");

                teams[i] = new Team(name, total,
                    ReadTeamSetting(sheet, row, starters, fallback: 1),
                    ReadTeamSetting(sheet, row, limit, fallback: 12));
            }

            // Starter slots never count as purchases, spending, or auction progress.
            foreach (var player in players.Where(p => p.Status == "Sold"))
            {
                int index = Array.FindIndex(teams, t =>
                    string.Equals(t.Name, player.Team, StringComparison.OrdinalIgnoreCase));
                if (index < 0)
                    throw new InvalidDataException($"The team for sold player {player.Id} is missing from Teams.");
                if (player.SoldPrice < 0)
                    throw new InvalidDataException($"Check the points recorded for sold player {player.Id}.");
                teams[index] = teams[index].WithPurchase(player.SoldPrice);
            }
            return teams;
        }

        private static int ReadTeamSetting(ExcelWorksheet sheet, int row, int? column, int fallback)
        {
            if (!column.HasValue) return fallback;
            var cell = sheet.Cells[row, column.Value];
            var text = Convert.ToString(cell.Value, CultureInfo.InvariantCulture);
            if (string.IsNullOrWhiteSpace(text)) return fallback;
            if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) && value >= 0)
                return value;
            throw new InvalidDataException($"Enter a non-negative whole number in Teams!{cell.Address}.");
        }

        private static void WriteTeamTotals(ExcelWorksheet sheet, Team[] teams)
        {
            int starters = GetOrAddColumn(sheet, FirstExtraTeamColumn, nameof(Team.StartingPlayers));
            int limit = GetOrAddColumn(sheet, FirstExtraTeamColumn, nameof(Team.MaxPurchases));
            int total = GetOrAddColumn(sheet, FirstExtraTeamColumn, nameof(Team.TotalPlayers));
            for (int i = 0; i < teams.Length; i++)
            {
                int row = i + 2;
                sheet.Cells[row, 3].Value = teams[i].PlayersBought;
                sheet.Cells[row, 4].Value = teams[i].PointsSpent;
                sheet.Cells[row, 5].Formula = $"B{row}-D{row}";
                sheet.Cells[row, starters].Value ??= teams[i].StartingPlayers;
                sheet.Cells[row, limit].Value ??= teams[i].MaxPurchases;
                sheet.Cells[row, total].Formula = $"{sheet.Cells[row, starters].Address}+C{row}";
            }
            // Keep report formulas current for Excel and readers of cached values.
            sheet.Cells[2, 5, teams.Length + 1, 5].Calculate();
            sheet.Cells[2, total, teams.Length + 1, total].Calculate();
        }

        private static int? FindColumn(ExcelWorksheet sheet, int firstColumn, string header)
        {
            int lastColumn = sheet.Dimension?.End.Column ?? 0;
            for (int column = firstColumn; column <= lastColumn; column++)
            {
                if (string.Equals(sheet.Cells[1, column].Text.Trim(), header, StringComparison.OrdinalIgnoreCase))
                    return column;
            }
            return null;
        }

        private static int GetOrAddColumn(ExcelWorksheet sheet, int firstColumn, string header)
        {
            if (FindColumn(sheet, firstColumn, header) is int existing) return existing;
            // Keep any additional columns maintained by the organizer.
            int column = Math.Max(firstColumn, sheet.Dimension.End.Column + 1);
            if (column > ExcelPackage.MaxColumns)
                throw new InvalidDataException($"Make room for a {header} column in {sheet.Name}.");
            sheet.Cells[1, column].Value = header;
            sheet.Cells[1, column].StyleID = sheet.Cells[1, 3].StyleID;
            sheet.Column(column).Width = header.Length + 5;
            return column;
        }

        private static int ReadUnsoldCount(ExcelWorksheet sheet, int row, int? column)
        {
            // Older workbooks record the Unsold status without a round count.
            var value = column.HasValue ? sheet.Cells[row, column.Value].Value : null;
            var text = Convert.ToString(value, CultureInfo.InvariantCulture);
            if (string.IsNullOrWhiteSpace(text)) return 1;
            if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int count) && count > 0)
                return count;
            throw new InvalidDataException($"Enter a positive whole number for UnsoldCount in Players row {row}.");
        }

        private static IEnumerable<(int Row, Player Player)> ReadPlayers(ExcelWorksheet sheet)
        {
            int lastRow = sheet.Dimension?.End.Row ?? 0;
            int? countColumn = FindColumn(sheet, FirstExtraPlayerColumn, UnsoldCountHeader);
            for (int row = 2; row <= lastRow; row++)
            {
                var id = sheet.Cells[row, 1].Value;
                if (id == null) continue;
                var status = sheet.Cells[row, 6].GetValue<string>()?.Trim().ToUpperInvariant() switch
                {
                    null or "" or "PENDING" => "Pending",
                    "UNSOLD" => "Unsold",
                    "SOLD" => "Sold",
                    _ => throw new InvalidDataException($"Enter Pending, Sold or Unsold in Players!F{row}.")
                };
                yield return (row, new Player
                {
                    Id = Convert.ToInt32(id),
                    Name = sheet.Cells[row, 2].GetValue<string>() ?? string.Empty,
                    Category = sheet.Cells[row, 3].GetValue<string>() ?? string.Empty,
                    Skill = sheet.Cells[row, 4].GetValue<string>() ?? string.Empty,
                    ImagePath = sheet.Cells[row, 5].GetValue<string>() ?? string.Empty,
                    Status = status,
                    UnsoldCount = status == "Unsold" ? ReadUnsoldCount(sheet, row, countColumn) : 0,
                    Team = sheet.Cells[row, 7].GetValue<string>(),
                    SoldPrice = sheet.Cells[row, 8].GetValue<decimal>()
                });
            }
        }

        private void SaveWorkbook(ExcelPackage package)
        {
            // Keep the original intact if Excel has locked it or serialization fails.
            var temporaryPath = _filePath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var output = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write))
                {
                    package.SaveAs(output);
                }
                File.Replace(temporaryPath, _filePath, null);
            }
            finally
            {
                File.Delete(temporaryPath);
            }
        }
    }
}
