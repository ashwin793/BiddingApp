using BiddingApp.Models;

namespace BiddingApp.Services
{
    public class PlayerService
    {
        private readonly ExcelService _excel;

        public PlayerService(ExcelService excel)
        {
            _excel = excel;
        }

        public PlayViewModel GetPlayView(string? category, BidResult? retry = null, int? soldId = null)
        {
            var (players, teams) = _excel.LoadAuction();
            var round = new AuctionRound(players, category);
            var player = retry == null ? round.Draw() : round.Find(retry);
            var progress = new AuctionProgress(
                teams.Sum(t => t.PlayersBought),
                players.Count(p => p.Status == "Unsold"),
                players.Count(p => p.Status == "Pending"),
                round.Number, round.Remaining);

            SaleSummary? lastSale = null;
            if (soldId.HasValue)
            {
                var sold = players.FirstOrDefault(p => p.Id == soldId && p.Status == "Sold");
                if (sold != null)
                {
                    var buyer = teams.Single(t => string.Equals(t.Name, sold.Team, StringComparison.OrdinalIgnoreCase));
                    lastSale = new SaleSummary(sold.Name, sold.SoldPrice, buyer);
                }
            }

            return new PlayViewModel(player, teams, progress, lastSale, category);
        }

        public UpdateResult TryUpdate(BidResult result) => _excel.TryUpdatePlayer(result);
    }
}
