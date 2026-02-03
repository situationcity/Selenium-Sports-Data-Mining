using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml.Linq;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;

namespace SeleniumFutbol
{
    public class Maclar
    {
        public void maclar1(IWebDriver driver)
        {
            ChromeOptions options = new ChromeOptions();
            options.AddArgument("--start-maximized");
            try
            {

                Thread.Sleep(4000);
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(400));

                var totalMatchCount = driver.FindElements(By.XPath("//td[@title='View match' and contains(@class, 'Opta-Dash')]")).Count;
                
                for (int i = totalMatchCount - 214; i>0; i--)
                {
                    var matchElements = driver.FindElements(By.XPath("//td[@title='View match' and contains(@class, 'Opta-Dash')]"));

                    if (i >= matchElements.Count ) break;

                    var elementToClick = matchElements[i];

                    IJavaScriptExecutor js = (IJavaScriptExecutor)driver;
                    js.ExecuteScript("arguments[0].click();", elementToClick);

                    Thread.Sleep(2000);
                    Console.WriteLine($"#{i + 1}. mac sayfasi : {driver.Url}");

                    MatchSummary MS = new MatchSummary();
                    MS.macDetayCek(driver);

                    Thread.Sleep(3000);

                    OptaPoints OP = new OptaPoints();
                     OP.OptaPointsCek(driver);

                    Thread.Sleep(3000);

                    MatchDetails MD = new MatchDetails();
                    MD.MatchDetailsCek(driver);

                    driver.Navigate().Back();
                    
                    Thread.Sleep(5000);
                    

                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Hata : " + ex.Message);
            }
        }
    }
}
