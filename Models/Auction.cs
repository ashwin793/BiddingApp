namespace BiddingApp.Models;

public record Team(string Name, decimal TotalPoints, int StartingPlayers, int MaxPurchases,
    int PlayersBought = 0, decimal PointsSpent = 0)
{
    public long TotalPlayers => (long)StartingPlayers + PlayersBought;
    public bool IsFull => PlayersBought >= MaxPurchases;
    public decimal RemainingPoints => TotalPoints - PointsSpent;

    public Team WithPurchase(decimal points) => this with
    {
        PlayersBought = PlayersBought + 1,
        PointsSpent = PointsSpent + points
    };
}

public record SaleSummary(string PlayerName, decimal Points, Team Team);

public record AuctionProgress(int Sold, int Unsold, int Pending, long Round, int LeftInRound)
{
    public int Total => Sold + Unsold + Pending;
}

public record PlayViewModel(Player? Player, IReadOnlyList<Team> Teams, AuctionProgress Progress,
    SaleSummary? LastSale, string? CategoryFilter);

public record BidResult(int Id, string? CategoryFilter, string Status, int UnsoldCount,
    string? Team = null, decimal SoldPrice = 0);

internal sealed class AuctionRound
{
    private readonly List<Player> _players;
    public int Remaining => _players.Count;
    public long Number => Remaining == 0 ? 0 : _players[0].UnsoldCount + 1L;

    public AuctionRound(IEnumerable<Player> players, string? category)
    {
        // A pass through the roster must finish before anyone gets another turn.
        // Pending players start at zero. Each Unsold moves just that player ahead one round.
        _players = players
            .Where(p => p.Status != "Sold" && (string.IsNullOrWhiteSpace(category) ||
                string.Equals(p.Category, category, StringComparison.OrdinalIgnoreCase)))
            .GroupBy(p => p.UnsoldCount)
            .MinBy(group => group.Key)?.ToList() ?? [];
    }

    public Player? Draw() => Remaining == 0 ? null : _players[Random.Shared.Next(Remaining)];

    public Player? Find(BidResult bid) =>
        _players.FirstOrDefault(p => p.Id == bid.Id && p.UnsoldCount == bid.UnsoldCount);
}

public enum UpdateResult { Saved, NotPending, UnknownTeam, TeamFull, InsufficientPoints }
