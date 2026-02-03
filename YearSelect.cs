using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;
using OpenQA.Selenium;

namespace SeleniumFutbol
{
    internal class YearSelect
    {
        public void YearSelect1()
        {
            ChromeOptions options = new ChromeOptions();
            options.AddArgument("--start-maximized");

            Maclar m = new Maclar();


            using (IWebDriver driver = new ChromeDriver(options))
            {
                driver.Navigate().GoToUrl("https://optaplayerstats.statsperform.com/en_GB/soccer/s%C3%BCper-lig-2025-2026/97zghcaoec1isvvdkh9ud50d0/fixtures");
                var seasonSelectElement = driver.FindElement(By.Id("season-select"));
                var seasonSelect = new SelectElement(seasonSelectElement);

                int totalSeason = seasonSelect.Options.Count();
                int startIndex = 1;
                
                  
                for (int i = startIndex +2 ; i < 4; i++)
                {
                    seasonSelectElement = driver.FindElement(By.Id("season-select"));
                    seasonSelect = new SelectElement(seasonSelectElement);

                    string sezonAdi = seasonSelect.Options[i].Text;
                    Console.WriteLine("Seçilen sezon : " + sezonAdi);

                    seasonSelect.SelectByIndex(i);
                    Thread.Sleep(2000);
                    m.maclar1(driver);

                }
                driver.Quit();
            }
        }
    }
}