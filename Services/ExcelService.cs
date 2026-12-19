using System.Globalization;
using BiddingApp.Models;
using OfficeOpenXml;

namespace BiddingApp.Services
{
    public class ExcelService
    {
        private const int TeamCount = 8;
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
            var (row, player) = rows.FirstOrDefault(entry => entry.Player.Id == result.Id);
            if (player == null || !player.IsPendingIn(result.CategoryFilter))
                return UpdateResult.NotPending;

            // Recheck the balance against all grades inside the same lock as the save.
            var teams = ReadTeams(teamsSheet, rows.Select(entry => entry.Player));
            if (result.Status == "Sold")
            {
                int index = Array.FindIndex(teams, t => t.Name == result.Team);
                if (index < 0) return UpdateResult.UnknownTeam;
                if (result.SoldPrice > teams[index].RemainingPoints)
                    return UpdateResult.InsufficientPoints;
                teams[index] = teams[index].WithPurchase(result.SoldPrice);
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

                teams[i] = new Team(name, total);
            }

            // Columns C:E are a report. Only recorded sales determine spending.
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

        private static void WriteTeamTotals(ExcelWorksheet sheet, Team[] teams)
        {
            for (int i = 0; i < teams.Length; i++)
            {
                int row = i + 2;
                sheet.Cells[row, 3].Value = teams[i].PlayersBought;
                sheet.Cells[row, 4].Value = teams[i].PointsSpent;
                sheet.Cells[row, 5].Formula = $"B{row}-D{row}";
            }
            // Keep balances current both in Excel after allocation edits and for readers of cached values.
            sheet.Cells[2, 5, teams.Length + 1, 5].Calculate();
        }

        private static IEnumerable<(int Row, Player Player)> ReadPlayers(ExcelWorksheet sheet)
        {
            int lastRow = sheet.Dimension?.End.Row ?? 0;
            for (int row = 2; row <= lastRow; row++)
            {
                var id = sheet.Cells[row, 1].Value;
                if (id == null) continue;
                yield return (row, new Player
                {
                    Id = Convert.ToInt32(id),
                    Name = sheet.Cells[row, 2].GetValue<string>() ?? string.Empty,
                    Category = sheet.Cells[row, 3].GetValue<string>() ?? string.Empty,
                    Skill = sheet.Cells[row, 4].GetValue<string>() ?? string.Empty,
                    ImagePath = sheet.Cells[row, 5].GetValue<string>() ?? string.Empty,
                    Status = sheet.Cells[row, 6].GetValue<string>() ?? "Pending",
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
