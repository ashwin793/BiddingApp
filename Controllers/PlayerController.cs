using System.Globalization;
using BiddingApp.Models;
using BiddingApp.Services;
using Microsoft.AspNetCore.Mvc;

namespace BiddingApp.Controllers
{
    public class PlayerController : Controller
    {
        private readonly PlayerService _service;
        private readonly ILogger<PlayerController> _logger;
        private int? LastSoldId => TempData.Peek("LastSoldId") as int?;

        public PlayerController(PlayerService service, ILogger<PlayerController> logger)
        {
            _service = service;
            _logger = logger;
        }

        [HttpGet]
        public IActionResult Index() => View();

        [HttpGet]
        public IActionResult Categories() => View();

        [AcceptVerbs("GET", "POST")]
        public IActionResult Play(string? category, int? soldId)
        {
            try
            {
                return View(_service.GetPlayView(category, soldId: LastSoldId ?? soldId));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException)
            {
                return WorkbookUnavailable(ex, category);
            }
        }

        [HttpPost]
        public IActionResult Sold(int id, string? category, string? team, string? price, int unsoldCount = 0)
        {
            const NumberStyles format = NumberStyles.AllowDecimalPoint | NumberStyles.AllowLeadingSign;
            if (!decimal.TryParse(price, format, CultureInfo.InvariantCulture, out var amount) || amount < 0)
                ModelState.AddModelError(nameof(price), "Enter zero or more points.");

            return RecordResult(new BidResult(id, category, "Sold", unsoldCount, team, amount));
        }

        [HttpPost]
        public IActionResult Unsold(int id, string? category, int unsoldCount = 0)
        {
            return RecordResult(new BidResult(id, category, "Unsold", unsoldCount));
        }

        private IActionResult RecordResult(BidResult result)
        {
            try
            {
                UpdateResult? outcome = ModelState.IsValid ? _service.TryUpdate(result) : null;
                if (outcome == UpdateResult.Saved)
                {
                    int? soldId = result.Status == "Sold" ? result.Id : null;
                    if (soldId.HasValue) TempData["LastSoldId"] = soldId.Value;
                    return RedirectToAction(nameof(Play), new { category = result.CategoryFilter, soldId });
                }

                if (outcome != UpdateResult.NotPending)
                {
                    var view = _service.GetPlayView(result.CategoryFilter, retry: result, soldId: LastSoldId);
                    if (view.Player != null)
                    {
                        if (outcome == UpdateResult.UnknownTeam)
                            ModelState.AddModelError("team", "Select a team from the list.");
                        if (outcome == UpdateResult.TeamFull)
                            ModelState.AddModelError("team", $"{result.Team} is full. Choose another team.");
                        if (outcome == UpdateResult.InsufficientPoints)
                        {
                            var buyer = view.Teams.FirstOrDefault(t => t.Name == result.Team);
                            ModelState.AddModelError("price", buyer == null
                                ? "Check the team and its available points."
                                : $"{buyer.Name} has {buyer.RemainingPoints:#,0.############################} points remaining.");
                        }
                        return View(nameof(Play), view);
                    }
                }

                return View("PlayerUnavailable", result);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException)
            {
                return WorkbookUnavailable(ex, result.CategoryFilter, result);
            }
        }

        private IActionResult WorkbookUnavailable(Exception ex, string? category, BidResult? result = null)
        {
            _logger.LogWarning(ex, "Could not access Players.xlsx for {Category}", category ?? "all players");
            ViewData["Category"] = category;
            if (ex is InvalidDataException) ViewData["WorkbookIssue"] = ex.Message;
            return View("WorkbookUnavailable", result);
        }
    }
}
