using OpenQA.Selenium;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using OpenQA.Selenium.Support.UI;

namespace SeleniumFutbol
{
    internal class MatchDetails
    {
        public void MatchDetailsCek(IWebDriver driver)
        {
            try
            {
                MacSayfaGecis macSayfaGecis = new MacSayfaGecis();
                macSayfaGecis.MacSayfaGecis1(driver, "match-details");

                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(20));
                string xpath = "//ul[@class='Opta-Cf' and @data-title='≡']/li/a";

                IJavaScriptExecutor js = (IJavaScriptExecutor)driver;

                for (int i = 1; i <= 2; i++)
                {
                    var sekmeler = wait.Until(d =>
                    {
                        var elems = d.FindElements(By.XPath(xpath));
                        return elems.Count >= 3 ? elems : null;
                    });

                    var sekme = sekmeler[i];
                    js.ExecuteScript("arguments[0].scrollIntoView(true);", sekme);
                    Thread.Sleep(1000);
                    js.ExecuteScript("arguments[0].click();", sekme);
                    Thread.Sleep(1000);

                    // Oyuncu bilgilerini al
                    var allRows = driver.FindElements(By.CssSelector("tbody tr[role='row']"));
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

                            // 🟢 Not: TeamName bilgisi bu noktada dışarıdan değil, her oyuncudan alınmalı.
                            oyuncular.Add(("", playerName, stats));  // TeamName boş gelecek ama gerek yok zaten
                        }
                        catch { continue; }
                    }

                    if (oyuncular.Count == 0)
                    {
                        Console.WriteLine(">> HATA: Oyuncu verisi bulunamadı!");
                        continue;
                    }

                    string aktifTakim = oyuncular[0].TeamName; // TeamName yoksa dışarıdan alınabilir
                    bool evSahibiMi = (i == 1);

                    string dosyaYolu = @"C:\Users\LENOVO\Desktop\ARDA HOCA FUTBOL\OptaDatas12.xlsx";
                    using (var workbook = new XLWorkbook(dosyaYolu))
                    {
                        var worksheet = workbook.Worksheet("2022-2023");

                        VeriKaydediciDETAILSExcel detayKaydedici = new VeriKaydediciDETAILSExcel();
                        detayKaydedici.VerileriKaydetDetailsExcel(worksheet, oyuncular, evSahibiMi, aktifTakim, driver);

                        workbook.SaveAs(dosyaYolu);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine(">> Match details HATA: " + ex.Message);
            }
        }
    }

}
