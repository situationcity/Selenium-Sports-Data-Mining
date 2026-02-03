using ClosedXML.Excel;
using OpenQA.Selenium;
using System;
using System.Collections.Generic;
using System.Linq;

namespace SeleniumFutbol
{
    internal class VeriKaydediciDETAILSExcel
    {
        public void VerileriKaydetDetailsExcel(
            IXLWorksheet worksheet,
            List<(string TeamName, string PlayerName, List<string> Stats)> oyuncular,
            bool evSahibiMi,
            string aktifTakim,
            IWebDriver driver)
        {
            try
            {
                // 1. MATCH SUMMARY konumu
                var matchSummaryCells = worksheet.CellsUsed(cell => cell.GetString().Trim() == "MATCH SUMMARY").ToList();
                if (matchSummaryCells.Count == 0)
                {
                    Console.WriteLine(">> HATA: MATCH SUMMARY bulunamadı!");
                    return;
                }

                int matchSummarySatir = matchSummaryCells.Last().Address.RowNumber;
                int startRow;
                int startColumn = 40; // AN sütunu

                // 2. Başlıklar
                List<string> basliklar = new()
                {
                    "Pos" , "AP", "HW", "SIB", "SOB", "HS", "xG", "GK", "Ti",
                     "GOTB", "RFG", "LFG", "HG", "PG", "GFSP"
            };

                if (evSahibiMi)
                {
                    // Başlık MATCH SUMMARY satırına yazılır
                    worksheet.Cell(matchSummarySatir, startColumn).Value = "MATCH DETAILS";
                    worksheet.Range(matchSummarySatir, startColumn, matchSummarySatir, startColumn + basliklar.Count - 1).Merge();
                    worksheet.Range(matchSummarySatir, startColumn, matchSummarySatir, startColumn + basliklar.Count - 1).Style
                        .Font.SetBold()
                        .Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);

                    // Alt başlıklar MATCH SUMMARY + 1 satıra
                    int baslikSatiri = matchSummarySatir + 1;
                    for (int i = 0; i < basliklar.Count; i++)
                    {
                        worksheet.Cell(baslikSatiri, startColumn + i).Value = basliklar[i];
                        worksheet.Cell(baslikSatiri, startColumn + i).Style.Font.Bold = true;
                    }

                    // startRow, veri girişinin başlayacağı satır
                    startRow = baslikSatiri + 1;


                }
                else
                {
                    // 3. Deplasman takımı için ev sahibi oyuncu sayısı alınır
                    int homeOyuncuSayisi = 0;
                    try
                    {
                        var rows = driver.FindElements(By.CssSelector("tbody tr[role='row'][data-playerside='home']"));
                        homeOyuncuSayisi = rows.Count;
                    }
                    catch
                    {
                        Console.WriteLine(">> HATA: Ev sahibi oyuncu sayısı çekilemedi.");
                        return;
                    }

                    startRow = matchSummarySatir + 2 + homeOyuncuSayisi;

                    // Satır kaymaları kontrol edilir
                    for (int i = 0; i < 100; i++)
                    {
                        if (!string.IsNullOrWhiteSpace(worksheet.Cell(startRow, startColumn).GetString()))
                            startRow++;
                        else
                            break;
                    }

                    for (int i = 0; i < 100; i++)
                    {
                        if (string.IsNullOrWhiteSpace(worksheet.Cell(startRow - 1, startColumn).GetString()))
                            startRow--;
                        else
                            break;
                    }
                }

                // 4. Verileri yaz
                oyuncular = oyuncular.OrderBy(o => o.PlayerName).ToList(); // 🔥 Alfabetik sırala

                for (int i = 0; i < oyuncular.Count; i++)
                {
                    var oyuncu = oyuncular[i];
                    for (int j = 0; j < oyuncu.Stats.Count && j < basliklar.Count; j++)
                    {
                        worksheet.Cell(startRow + i, j + startColumn).Value = oyuncu.Stats[j];
                    }
                }
                Console.WriteLine($">> DETAILS verileri eklendi: {aktifTakim} | Oyuncu sayısı: {oyuncular.Count}");
            }
            catch (Exception ex)
            {
                Console.WriteLine(">> HATA (DETAILS Excel yazımında): " + ex.Message);
            }
        }
    }
}
