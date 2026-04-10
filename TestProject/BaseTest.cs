using Microsoft.VisualStudio.TestTools.UnitTesting;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;
using System;
using System.IO;

namespace TestProject

{
    public class BaseTest
    {
        protected IWebDriver driver;
        protected WebDriverWait wait;
        protected ExcelHelper excel;

        protected string excelSourcePath = @"D:\AdminData\AdminData.xlsx";
        protected string anhFolder = @"D:\AdminData\Screenshorts";
        protected string outputPath;

        protected string urlBase = "http://localhost:8080/orangehrm-5.8/orangehrm-5.8";
        protected string urlLogin = "http://localhost:8080/orangehrm-5.8/orangehrm-5.8/web/index.php/auth/login";

        [TestInitialize]
        public void KhoiDong()
        {
            // Tạo file kết quả mới theo timestamp – không ghi đè file gốc
            outputPath = Path.Combine(
                Path.GetDirectoryName(excelSourcePath),
                $"Result_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
            );
            File.Copy(excelSourcePath, outputPath, overwrite: true);

            excel = new ExcelHelper(outputPath);

            if (!Directory.Exists(anhFolder))
                Directory.CreateDirectory(anhFolder);

            driver = new ChromeDriver();
            driver.Manage().Window.Maximize();
            wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));

            DangNhap();
        }

        private void DangNhap()
        {
            driver.Navigate().GoToUrl(urlLogin);
            wait.Until(d => d.FindElement(By.Name("username"))).SendKeys("Admin");
            driver.FindElement(By.Name("password")).SendKeys("admin123");
            driver.FindElement(By.CssSelector("button[type='submit']")).Click();
            wait.Until(d => d.Url.Contains("dashboard"));
        }

        protected string ChupManHinh(string testId)
        {
            try
            {
                WaitForPageStable();
                System.Threading.Thread.Sleep(500);

                string fileName = $"{testId}_{DateTime.Now:yyyyMMdd_HHmmss}.png";
                string fullPath = Path.Combine(anhFolder, fileName);

                Screenshot screenshot = ((ITakesScreenshot)driver).GetScreenshot();
                screenshot.SaveAsFile(fullPath);
                Console.WriteLine("📸 Đã lưu ảnh: " + fullPath);

                return File.Exists(fullPath) ? fullPath : null;
            }
            catch (Exception ex)
            {
                Console.WriteLine("❌ Lỗi chụp: " + ex.Message);
                return null;
            }
        }

        protected void WaitForPageStable()
        {
            wait.Until(d =>
                ((IJavaScriptExecutor)d)
                .ExecuteScript("return document.readyState")
                .Equals("complete")
            );
            System.Threading.Thread.Sleep(400);
        }

        protected void JsClick(IWebElement element)
        {
            ((IJavaScriptExecutor)driver).ExecuteScript("arguments[0].click();", element);
        }

        [TestCleanup]
        public void DonDep()
        {
            excel.LuuFile();
            driver.Quit();
        }
    }
}