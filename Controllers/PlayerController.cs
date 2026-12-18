using Microsoft.AspNetCore.Mvc;
using BiddingApp.Services;
using BiddingApp.Models;

namespace BiddingApp.Controllers
{
    public class PlayerController : Controller
    {
        private readonly PlayerService _service;

        public PlayerController(PlayerService service)
        {
            _service = service;
        }

        public IActionResult Index()
        {
            return View();
        }

        [HttpPost]
        public IActionResult Play(string category)
        {
            if(string.IsNullOrWhiteSpace(category)) return RedirectToAction("Index");
            var player = _service.GetRandomPendingPlayer(category);
            return View("Play", player);
        }

        [HttpPost]
        public IActionResult Sold(int id, string team, decimal price, string category)
        {
            var playerList = _service.GetRandomPendingPlayer(category);
            // Note: We fetched the player fresh to ensure existence; better approach is to load by id.
            // For simplicity, we'll load all players and find by id.
            var all = new ExcelService(this.HttpContext.RequestServices.GetService(typeof(Microsoft.AspNetCore.Hosting.IWebHostEnvironment)) as Microsoft.AspNetCore.Hosting.IWebHostEnvironment);
           // var excel = new ExcelService(all is null ? null : all);
            // Instead, we'll recreate a Player and update by id using PlayerService's ExcelService via reflection.
            // Simpler: load players from PlayerService's excel indirectly by creating new ExcelService instance:
            var env = (Microsoft.AspNetCore.Hosting.IWebHostEnvironment)HttpContext.RequestServices.GetService(typeof(Microsoft.AspNetCore.Hosting.IWebHostEnvironment));
            var excelSvc = new ExcelService(env);
            var players = excelSvc.LoadPlayers();
            var p = players.FirstOrDefault(x => x.Id == id);
            if(p == null) return RedirectToAction("Index");
            p.Status = "Sold";
            p.Team = team;
            p.SoldPrice = price;
            excelSvc.UpdatePlayer(p);
            return RedirectToAction("Play", new { category });
        }

        [HttpPost]
        public IActionResult Unsold(int id, string category)
        {
            var env = (Microsoft.AspNetCore.Hosting.IWebHostEnvironment)HttpContext.RequestServices.GetService(typeof(Microsoft.AspNetCore.Hosting.IWebHostEnvironment));
            var excelSvc = new ExcelService(env);
            var players = excelSvc.LoadPlayers();
            var p = players.FirstOrDefault(x => x.Id == id);
            if(p == null) return RedirectToAction("Index");
            p.Status = "Unsold";
            excelSvc.UpdatePlayer(p);
            return RedirectToAction("Play", new { category });
        }
    }
}
