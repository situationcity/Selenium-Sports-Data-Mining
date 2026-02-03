using System;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using OpenQA.Selenium;
using OpenQA.Selenium.Support.UI;
using ClosedXML.Excel;

namespace SeleniumFutbol
{
    internal class VeriKaydediciOPTAExcel
    {
        public void VerileriKaydetOPTAExcel(IXLWorksheet worksheet, List<(string TeamName, string PlayerName, List<string> Stats)> oyuncular, bool evSahibiMi, string aktifTakim, IWebDriver driver)
        {
            try
            {
                // 1. En son MATCH SUMMARY hücresini bul
                var matchSummaryCells = worksheet.CellsUsed(cell => cell.GetString().Trim() == "MATCH SUMMARY").ToList();
                if (matchSummaryCells.Count == 0)
                {
                    Console.WriteLine(">> HATA: MATCH SUMMARY bulunamadı!");
                    return;
                }

                int matchSummarySatir = matchSummaryCells.Last().Address.RowNumber;
                int startRow;

                // 2. Başlıklar
                List<string> basliklar = new() {
             "Rank", "PTS", "MP", "G", "SOnT", "SOffT", "BS", "OG", "A",
            "P", "C", "Tk", "INT", "FW", "FC", "O", "YC", "RC", "GC", "PW", "SAV", "PSAV"
        };

                if (evSahibiMi)
                {
                    int baslikSatiri = matchSummarySatir;
                    int altBaslikSatiri = baslikSatiri + 1;
                    startRow = altBaslikSatiri + 1;

                    // "Opta Points (Stats)" başlığı 18 DEN BAŞLA 39 A BİTİR
                    worksheet.Cell(baslikSatiri, 18).Value = "Opta Points (Stats)";
                    worksheet.Range(baslikSatiri, 18, baslikSatiri, 18 + basliklar.Count - 1).Merge();
                    worksheet.Range(baslikSatiri, 18, baslikSatiri, 18 + basliklar.Count - 1).Style
                        .Font.SetBold()
                        .Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);

                    // Alt başlıklar
                    for (int i = 0; i < basliklar.Count; i++)
                    {
                        worksheet.Cell(altBaslikSatiri, 18 + i).Value = basliklar[i];
                        worksheet.Cell(altBaslikSatiri, 18 + i).Style.Font.Bold = true;
                    }
                }



                else
                {
                    // 🔥 Ev sahibi oyuncu sayısını siteden çekiyoruz
                    int homeOyuncuSayisi = 0;
                    try
                    {
                        var rows = driver.FindElements(By.CssSelector("tbody tr[role='row'][data-playerside='away']"));
                        homeOyuncuSayisi = rows.Count;
                    }
                    catch
                    {
                        Console.WriteLine(">> HATA: Ev sahibi oyuncu sayısı çekilemedi, deplasman konumu hesaplanamaz.");
                        return;
                    }

                    startRow = matchSummarySatir + 2 + (homeOyuncuSayisi / 2);


                    for (int i = 0; i < 100; i++)
                    {
                        if (!string.IsNullOrWhiteSpace(worksheet.Cell(startRow, 18).GetString()))
                        {
                            startRow++;
                        }
                        else { break; }
                    }
                    for (int i = 0; i < 100; i++)
                    {
                        if (string.IsNullOrWhiteSpace(worksheet.Cell(startRow - 1, 18).GetString()))
                        {
                            startRow--;
                        }
                        else { break; }
                    }
                }

                // 3. Verileri yaz
                oyuncular = oyuncular.OrderBy(o => o.PlayerName).ToList(); // 🔥 Alfabetik sırala

                for (int i = 0; i < oyuncular.Count; i++)
                {
                    var oyuncu = oyuncular[i];
                    for (int j = 0; j < oyuncu.Stats.Count && j < basliklar.Count; j++)
                    {
                        worksheet.Cell(startRow + i, j + 18).Value = oyuncu.Stats[j];
                    }
                }

                Console.WriteLine($">> OPTA verileri eklendi: {aktifTakim} | Oyuncu sayısı: {oyuncular.Count}");
            }
            catch (Exception ex)
            {
                Console.WriteLine(">> HATA (OPTA Excel yazımında): " + ex.Message);
            }
        }
    }
}
