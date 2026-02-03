using System;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using OpenQA.Selenium;
using OpenQA.Selenium.Support.UI;
using ClosedXML.Excel;

namespace SeleniumFutbol
{
    internal class VeriKaydediciSummaryExcel
    {
        private readonly List<string> basliklar = new()
        {
            "Team", "Player", "G", "A", "RC", "YC", "Crn", "S", "SOnT", "BS", "P", "C", "Tk", "O", "FC", "FW", "SAV"
        };

        public void VerileriKaydetExcel(IWebDriver driver, string dosyaYolu, string sheetAdi, bool evSahibiMi)
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(40));
                var allRows = driver.FindElements(By.CssSelector("tbody tr[role='row']"));

                string homeTeamName = driver.FindElement(By.CssSelector("td.Opta-Team.Opta-Home.Opta-Team-Left.Opta-TeamName")).Text.Trim();
                string awayTeamName = driver.FindElement(By.CssSelector("td.Opta-Team.Opta-Away.Opta-Team-Right.Opta-TeamName")).Text.Trim();
                string aktifTakim = evSahibiMi ? homeTeamName : awayTeamName;

                List<(string TeamName, string PlayerName, List<string> Stats)> oyuncular = new();

                foreach (var row in allRows)
                {
                    try
                    {
                        var playerCell = row.FindElement(By.CssSelector("th.Opta-Player"));
                        string playerName;

                        try
                        {
                            var nameSpan = playerCell.FindElement(By.CssSelector(".playername"));
                            playerName = nameSpan.Text.Trim();
                        }
                        catch
                        {
                            playerName = playerCell.Text.Trim();
                        }

                        if (string.IsNullOrWhiteSpace(playerName)) continue;

                        var statCells = row.FindElements(By.CssSelector("td.Opta-Stat"));
                        var stats = statCells.Select(td =>
                        {
                            var val = td.GetAttribute("data-srt");
                            return string.IsNullOrWhiteSpace(val) ? td.Text.Trim() : val;
                        }).ToList();

                        oyuncular.Add((aktifTakim, playerName, stats));
                    }
                    catch
                    {
                        continue;
                    }
                }

                if (oyuncular.Count == 0)
                {
                    Console.WriteLine(">> Uyarı: Oyuncu bulunamadı, kayıt yapılmadı.");
                    return;
                }

                // Sırala oyuncuları isme göre
                var siraliOyuncular = oyuncular.OrderBy(o => o.PlayerName).ToList();

                XLWorkbook workbook;
                IXLWorksheet worksheet;

                if (File.Exists(dosyaYolu))
                {
                    workbook = new XLWorkbook(dosyaYolu);
                    worksheet = workbook.Worksheet(sheetAdi);
                }
                else
                {
                    workbook = new XLWorkbook();
                    worksheet = workbook.Worksheets.Add(sheetAdi);
                }

                int startRow = worksheet.LastRowUsed() != null
                    ? worksheet.LastRowUsed().RowNumber() + 1
                    : 1;

                string season = new SelectElement(driver.FindElement(By.Id("season-select"))).SelectedOption.Text.Trim();
                string dateTimeText = driver.FindElement(By.ClassName("Opta-Date")).Text.Trim();
                string[] dateTimeParts = dateTimeText.Split(' ');
                string date = $"{dateTimeParts[0]} {dateTimeParts[1]} {dateTimeParts[2]}";  // 12 August 2024
                string time = dateTimeParts.Length >= 4 ? dateTimeParts[3] : "";             // 21:00
                string venue = "", attendance = "", referee = "";
                var matchDataBlocks = driver.FindElements(By.CssSelector("div.Opta-Matchdata dl"));
                foreach (var block in matchDataBlocks)
                {
                    var label = block.FindElement(By.TagName("dt")).Text.Trim();
                    var value = block.FindElement(By.TagName("dd")).Text.Trim();

                    if (label == "Venue") venue = value;
                    else if (label == "Attendance") attendance = value;
                    else if (label == "Referee") referee = value;
                }
                string homeScore = driver.FindElement(By.CssSelector("td.Opta-Score.Opta-Home span")).Text.Trim();
                string awayScore = driver.FindElement(By.CssSelector("td.Opta-Score.Opta-Away span")).Text.Trim();
                string score = $"{homeScore}-{awayScore}";
                string homeTeam = driver.FindElement(By.CssSelector("td.Opta-Team.Opta-Home.Opta-TeamName")).Text.Trim();
                string awayTeam = driver.FindElement(By.CssSelector("td.Opta-Team.Opta-Away.Opta-TeamName")).Text.Trim();


                // Eğer ev sahibi takım verisi ekleniyorsa başlık ve summary satırı yaz


                if (evSahibiMi)
                {
                    startRow++;
                    // Üst Bilgi Başlıkları (çizgisiz)
                    worksheet.Cell(startRow, 1).Value = "Season";
                    worksheet.Cell(startRow + 1, 1).Value = "Date";
                    worksheet.Cell(startRow + 2, 1).Value = "Time";
                    worksheet.Cell(startRow + 3, 1).Value = "Venue";
                    worksheet.Cell(startRow + 4, 1).Value = "Home";
                    worksheet.Cell(startRow + 5, 1).Value = "Away";
                    worksheet.Cell(startRow + 6, 1).Value = "Attendance";
                    worksheet.Cell(startRow + 7, 1).Value = "Referee";
                    worksheet.Cell(startRow + 8, 1).Value = "Score";

                    worksheet.Range(startRow, 1, startRow + 8, 1).Style.Font.Bold = true;

                    worksheet.Cell(startRow, 2).Value = season;
                    worksheet.Cell(startRow + 1, 2).Value = date;
                    worksheet.Cell(startRow + 2, 2).Value = time;
                    worksheet.Cell(startRow + 3, 2).Value = venue;
                    worksheet.Cell(startRow + 4, 2).Value = homeTeam;
                    worksheet.Cell(startRow + 5, 2).Value = awayTeam;
                    worksheet.Cell(startRow + 6, 2).Value = attendance;
                    worksheet.Cell(startRow + 7, 2).Value = referee;
                    worksheet.Cell(startRow + 8, 2).Value = score;

                    // MATCH SUMMARY başlığı
                    startRow += 10;
                    worksheet.Cell(startRow, 3).Value = "MATCH SUMMARY";
                    worksheet.Range(startRow, 3, startRow, basliklar.Count).Merge();
                    worksheet.Range(startRow, 3, startRow, basliklar.Count).Style.Font.Bold = true;
                    worksheet.Range(startRow, 3, startRow, basliklar.Count).Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);

                   

                    startRow++;

                    // Kolon Başlıkları
                    for (int i = 0; i < basliklar.Count; i++)
                    {
                        worksheet.Cell(startRow, i + 1).Value = basliklar[i];
                        worksheet.Cell(startRow, i + 1).Style.Font.Bold = true;
                    }

                    startRow++;
                }



                

                // Oyuncu verileri yaz

                foreach (var oyuncu in siraliOyuncular)
                {
                    worksheet.Cell(startRow, 1).Value = oyuncu.TeamName;
                    worksheet.Cell(startRow, 2).Value = oyuncu.PlayerName;

                    for (int i = 0; i < oyuncu.Stats.Count && i < basliklar.Count - 2; i++)
                    {
                        worksheet.Cell(startRow, i + 3).Value = oyuncu.Stats[i];
                    }

                    startRow++;
                }


                worksheet.Column(1).Width = 30;
                worksheet.Column(2).Width = 40;



                for (int i = 3; i < 18; i++)
                {
                    worksheet.Column(i).Width = 7;
                } 
                workbook.SaveAs(dosyaYolu);
                Console.WriteLine($">> Veriler eklendi: {aktifTakim} | Oyuncu sayısı: {siraliOyuncular.Count}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("VerileriKaydetExcel HATA: " + ex.Message);
            }
        }
    }
}
