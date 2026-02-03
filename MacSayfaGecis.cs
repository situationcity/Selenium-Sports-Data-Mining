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
    internal class MacSayfaGecis 
    {
        public void MacSayfaGecis1(IWebDriver driver,string sayfaAdi) 
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver,TimeSpan.FromSeconds(200));
                string xpath = $"//div[@class='statspagenav']//a[contains(@href, '{sayfaAdi}')]";
                var link = wait.Until(d => d.FindElement(By.XPath(xpath)));
                IJavaScriptExecutor js = (IJavaScriptExecutor)driver;
                js.ExecuteScript("arguments[0].click();", link);
                Thread.Sleep(1000);
                
            }
            catch(Exception ex) 
            {
                Console.WriteLine("SAYFA GECİS HATASI :" + ex.Message);
            }
        }
    }
}
