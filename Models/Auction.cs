namespace BiddingApp.Models;

public record Team(string Name, decimal TotalPoints, int PlayersBought = 0, decimal PointsSpent = 0)
{
    public decimal RemainingPoints => TotalPoints - PointsSpent;

    public Team WithPurchase(decimal points) => this with
    {
        PlayersBought = PlayersBought + 1,
        PointsSpent = PointsSpent + points
    };
}

public record SaleSummary(string PlayerName, decimal Points, Team Team);

public record AuctionProgress(int Sold, int Unsold, int Pending)
{
    public int Completed => Sold + Unsold;
    public int Total => Completed + Pending;
}

public record PlayViewModel(Player? Player, IReadOnlyList<Team> Teams, AuctionProgress Progress,
    SaleSummary? LastSale, string? CategoryFilter);

public record BidResult(int Id, string? CategoryFilter, string Status, string? Team = null, decimal SoldPrice = 0);

public enum UpdateResult { Saved, NotPending, UnknownTeam, InsufficientPoints }
