using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;

namespace SeleniumFutbol
{
    internal class MatchSummary
    {
        public void macDetayCek(IWebDriver driver)
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                var sekmeler = wait.Until(d => d.FindElements(By.XPath("//div[@id='Opta_2']//div[@class='Opta-Nav']/ul[@class='Opta-Cf']/li/a")));

                for (int i = 1;i<=2;i++)
                {
                    sekmeler = driver.FindElements(By.XPath("//div[@id='Opta_2']//div[@class='Opta-Nav']/ul[@class='Opta-Cf']/li/a"));
                    if(sekmeler.Count() < 3) 
                    {Console.WriteLine(">> sekme yok "); break;}

                    var sekme = sekmeler[i];
                    IJavaScriptExecutor js = (IJavaScriptExecutor)driver;
                    js.ExecuteScript("arguments[0].click()",sekme);

                    var kaydedici = new VeriKaydediciSummaryExcel();

                    Thread.Sleep(1000);
                    if (i == 1)
                    {
                        kaydedici.VerileriKaydetExcel(driver, @"C:\Users\LENOVO\Desktop\ARDA HOCA FUTBOL\OptaDatas12.xlsx", "2022-2023", true);
                    }
                    else if (i == 2)
                    {
                        kaydedici.VerileriKaydetExcel(driver, @"C:\Users\LENOVO\Desktop\ARDA HOCA FUTBOL\OptaDatas12.xlsx", "2022-2023", false);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Mac detay çek HATA "+ ex.Message);
            }
        }
    }
}