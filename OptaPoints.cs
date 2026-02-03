using OpenQA.Selenium;
using OpenQA.Selenium.Support.UI;
using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace SeleniumFutbol
{
    internal class OptaPoints
    {
        public void OptaPointsCek(IWebDriver driver)
        {
            try
            {
                MacSayfaGecis macSayfaGecis = new MacSayfaGecis();
                macSayfaGecis.MacSayfaGecis1(driver, "opta-points");
                Thread.Sleep(3000);
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(300));
                string xpath = "//div[@id='Opta_2']//div[@class='Opta-Nav']/ul[@class='Opta-Cf']/li/a";
                string stats_button_xpath = "//div[contains(@class,'Opta-statswitches')]//button[@value='stats']";

                IJavaScriptExecutor js = (IJavaScriptExecutor)driver;

                for (int i = 1; i <= 2; i++) // 1: home, 2: away
                {
                    var sekmeler = wait.Until(d => d.FindElements(By.XPath(xpath)));
                    if (sekmeler.Count < 3)
                    {
                        Console.WriteLine(">> takım sekmeleri eksik (opta-points )");
                        break;
                    }

                    var sekme = sekmeler[i];
                    js.ExecuteScript("arguments[0].scrollIntoView(true)", sekme);
                    Thread.Sleep(1000);
                    js.ExecuteScript("arguments[0].click();", sekme);
                    Thread.Sleep(1000);

                    var statsButton = wait.Until(d => d.FindElement(By.XPath(stats_button_xpath)));
                    js.ExecuteScript("arguments[0].scrollIntoView(true)", statsButton);
                    Thread.Sleep(1000);
                    js.ExecuteScript("arguments[0].click();", statsButton);
                    Thread.Sleep(1000);

                    // Oyuncu verilerini çek
                    List<(string TeamName, string PlayerName, List<string> Stats)> oyuncular = new();
                    var allRows = driver.FindElements(By.CssSelector("tbody tr[role='row']"));

                    string homeTeam = driver.FindElement(By.CssSelector("td.Opta-Team.Opta-Home.Opta-Team-Left.Opta-TeamName")).Text.Trim();
                    string awayTeam = driver.FindElement(By.CssSelector("td.Opta-Team.Opta-Away.Opta-Team-Right.Opta-TeamName")).Text.Trim();
                    string aktifTakim = (i == 1) ? homeTeam : awayTeam;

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

                            var statCells = row.FindElements(By.CssSelector("th.Opta-Stat, td.Opta-Stat"));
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

                    // Oyuncu listesi uygun formata dönüştürülür
                    var uygunOyuncular = oyuncular
                        .Select(o => (o.PlayerName, o.Stats))
                        .ToList();

                    // Excel'e yaz
                    string dosyaYolu = @"C:\Users\LENOVO\Desktop\ARDA HOCA FUTBOL\OptaDatas12.xlsx";
                    var workbook = new XLWorkbook(dosyaYolu);
                    var worksheet = workbook.Worksheet("2022-2023"); // Sayfa 1

                    VeriKaydediciOPTAExcel vk = new VeriKaydediciOPTAExcel();
                    vk.VerileriKaydetOPTAExcel(worksheet,oyuncular, i == 1, aktifTakim,driver);

                    workbook.SaveAs(dosyaYolu);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Opta-Points HATA: " + ex.Message);
            }
        }
    }
}

