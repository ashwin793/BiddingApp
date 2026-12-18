using System;
using System.Collections.Generic;
using System.IO;
using BiddingApp.Models;
using Microsoft.AspNetCore.Hosting;
using OfficeOpenXml;

namespace BiddingApp.Services
{
    public class ExcelService
    {
        private readonly string _filePath;
        public ExcelService(IWebHostEnvironment env)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            _filePath = Path.Combine(env.ContentRootPath, "Players.xlsx");
        }

        public List<Player> LoadPlayers()
        {
            var players = new List<Player>();
            if (!File.Exists(_filePath)) return players;

            using (var package = new ExcelPackage(new FileInfo(_filePath)))
            {
                var sheet = package.Workbook.Worksheets[0];
                if (sheet.Dimension == null) return players;

                for (int row = 2; row <= sheet.Dimension.End.Row; row++)
                {
                    var idVal = sheet.Cells[row,1].Value;
                    if (idVal == null) continue;
                    var p = new Player
                    {
                        Id = Convert.ToInt32(idVal),
                        Name = sheet.Cells[row,2].GetValue<string>() ?? string.Empty,
                        Category = sheet.Cells[row,3].GetValue<string>() ?? string.Empty,
                        Skill = sheet.Cells[row,4].GetValue<string>() ?? string.Empty,
                        ImagePath = sheet.Cells[row,5].GetValue<string>() ?? string.Empty,
                        Status = sheet.Cells[row,6].GetValue<string>() ?? "Pending",
                        Team = sheet.Cells[row,7].GetValue<string>(),
                        SoldPrice = sheet.Cells[row,8].GetValue<decimal>()
                    };
                    players.Add(p);
                }
            }
            return players;
        }

        public void UpdatePlayer(Player p)
        {
            if (!File.Exists(_filePath)) return;

            using (var package = new ExcelPackage(new FileInfo(_filePath)))
            {
                var sheet = package.Workbook.Worksheets[0];
                if (sheet.Dimension == null) return;

                for (int row = 2; row <= sheet.Dimension.End.Row; row++)
                {
                    var idVal = sheet.Cells[row,1].Value;
                    if (idVal == null) continue;
                    if (Convert.ToInt32(idVal) == p.Id)
                    {
                        sheet.Cells[row,6].Value = p.Status;
                        sheet.Cells[row,7].Value = p.Team;
                        sheet.Cells[row,8].Value = p.SoldPrice;
                        break;
                    }
                }
                package.Save();
            }
        }
    }
}
