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

        public PlayViewModel GetPlayView(string? category, int? pendingId = null, int? soldId = null)
        {
            var (players, teams) = _excel.LoadAuction();
            var progress = new AuctionProgress(
                teams.Sum(t => t.PlayersBought),
                players.Count(p => p.Status == "Unsold"),
                players.Count(p => p.Status == "Pending"));

            var pending = players.Where(p => p.IsPendingIn(category)).ToList();
            var player = pendingId.HasValue
                ? pending.FirstOrDefault(p => p.Id == pendingId)
                : pending.Count == 0 ? null : pending[Random.Shared.Next(pending.Count)];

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
