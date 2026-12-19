namespace BiddingApp.Models
{
    public class Player
    {
        public int Id { get; set; }
        public string Name { get; set; } = string.Empty;
        public string Category { get; set; } = string.Empty;
        public string Skill { get; set; } = string.Empty;
        public string ImagePath { get; set; } = string.Empty; // relative to wwwroot, e.g. images/player1.jpg
        public string Status { get; set; } = "Pending"; // Pending / Sold / Unsold
        public string? Team { get; set; }
        public decimal SoldPrice { get; set; }

        public bool IsPendingIn(string? categoryFilter) =>
            Status == "Pending" && (string.IsNullOrWhiteSpace(categoryFilter) ||
                string.Equals(Category, categoryFilter, StringComparison.OrdinalIgnoreCase));
    }
}
