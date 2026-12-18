using System;
using System.Linq;
using BiddingApp.Models;
using System.Collections.Generic;

namespace BiddingApp.Services
{
    public class PlayerService
    {
        private readonly ExcelService _excel;

        public PlayerService(ExcelService excel)
        {
            _excel = excel;
        }

        public Player? GetRandomPendingPlayer(string category)
        {
            var players = _excel.LoadPlayers()
                .Where(x => string.Equals(x.Category, category, StringComparison.OrdinalIgnoreCase) && x.Status == "Pending")
                .OrderBy(x => Guid.NewGuid())
                .ToList();

            return players.FirstOrDefault();
        }

        public void Update(Player p) => _excel.UpdatePlayer(p);

        // helper to check if any pending players left in category
        public bool HasPending(string category)
        {
            return _excel.LoadPlayers()
                .Any(x => string.Equals(x.Category, category, StringComparison.OrdinalIgnoreCase) && x.Status == "Pending");
        }
    }
}
