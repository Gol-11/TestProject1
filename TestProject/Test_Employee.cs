using Microsoft.VisualStudio.TestTools.UnitTesting;
using OpenQA.Selenium;
using OpenQA.Selenium.Support.UI;
using System;
using System.Collections.Generic;
using System.Threading;
using TestProject;

namespace TestProject
{
    [TestClass]
    public class Test_Employee : BaseTest
    {
        private const string SHEET = "AddUser";
        private string urlAddEmployee = "http://localhost:8080/orangehrm-5.8/orangehrm-5.8/web/index.php/pim/addEmployee";

        [TestMethod]
        public void KiemTra_Employee_TuDong()
        {
            var danhSach = excel.DocDuLieu(SHEET);
            excel.MoFile(SHEET);

            foreach (var data in danhSach)
            {
                int soHang = int.Parse(data["__SoHang__"]);
                string testID = data["TestID"];

                try
                {
                    switch (testID)
                    {
                        case "1": ThemEmployee(data, soHang); break;
                        case "2":
                        case "3":
                        case "4": SuaEmployee(data, soHang); break;
                        default:
                            excel.GhiKetQuaVaAnh(SHEET, soHang, "SKIP", $"Không có xử lý cho TestID={testID}", null);
                            break;
                    }
                }
                catch (Exception ex)
                {
                    string anh = ChupManHinh($"Employee_TC{testID}_ERROR");
                    excel.GhiKetQuaVaAnh(SHEET, soHang, "ERROR", ex.Message, anh);
                }
            }
        }

        // =========================================================
        // TC1: Thêm Employee (FirstName + MiddleName + LastName)
        // =========================================================
        private void ThemEmployee(Dictionary<string, string> data, int soHang)
        {
            driver.Navigate().GoToUrl(urlAddEmployee);
            wait.Until(d => d.FindElement(By.XPath("//input[@placeholder='First Name']")));

            DienThongTinEmployee(data);

            // Nhấn Save
            driver.FindElement(
                By.XPath("//h6[text()='Add Employee']/ancestor::div//button[.=' Save ']")).Click();

            WaitForPageStable();
            Thread.Sleep(500);

            // Nếu save thành công → URL chuyển sang trang cá nhân employee
            bool thanhCong = driver.Url.Contains("viewPersonalDetails") ||
                             driver.Url.Contains("editEmployee");

            string anh = ChupManHinh($"Employee_TC1");

            if (thanhCong)
                excel.GhiKetQuaVaAnh(SHEET, soHang, "PASS", "Thêm Employee thành công", anh);
            else
                excel.GhiKetQuaVaAnh(SHEET, soHang, "FAIL", "Thêm Employee thất bại", anh);
        }

        // =========================================================
        // TC2/3/4: Sửa Employee – chỉ điền các trường có giá trị trong data
        // =========================================================
        private void SuaEmployee(Dictionary<string, string> data, int soHang)
        {
            driver.Navigate().GoToUrl(urlAddEmployee);
            wait.Until(d => d.FindElement(By.XPath("//input[@placeholder='First Name']")));

            DienThongTinEmployee(data);

            // Nhấn Save
            driver.FindElement(
                By.XPath("//h6[text()='Add Employee']/ancestor::div//button[.=' Save ']")).Click();

            WaitForPageStable();
            Thread.Sleep(500);

            bool thanhCong = driver.Url.Contains("viewPersonalDetails") ||
                             driver.Url.Contains("editEmployee");

            string testID = data["TestID"];
            string anh = ChupManHinh($"Employee_TC{testID}");

            string moTa = thanhCong ? "Lưu Employee thành công" : "Lưu Employee thất bại";
            string ket = thanhCong ? "PASS" : "FAIL";
            excel.GhiKetQuaVaAnh(SHEET, soHang, ket, moTa, anh);
        }

        /// <summary>
        /// Điền form Add Employee. Ô nào có dữ liệu thì điền, ô trống bỏ qua.
        /// </summary>
        private void DienThongTinEmployee(Dictionary<string, string> data)
        {
            var inputFirst = driver.FindElement(By.XPath("//input[@placeholder='First Name']"));
            var inputMiddle = driver.FindElement(By.XPath("//input[@placeholder='Middle Name']"));
            var inputLast = driver.FindElement(By.XPath("//input[@placeholder='Last Name']"));

            if (!string.IsNullOrEmpty(data.GetValueOrDefault("FirstName", "")))
            {
                inputFirst.Clear();
                inputFirst.SendKeys(data["FirstName"]);
            }

            if (!string.IsNullOrEmpty(data.GetValueOrDefault("MiddleName", "")))
            {
                inputMiddle.Clear();
                inputMiddle.SendKeys(data["MiddleName"]);
            }

            if (!string.IsNullOrEmpty(data.GetValueOrDefault("LastName", "")))
            {
                inputLast.Clear();
                inputLast.SendKeys(data["LastName"]);
            }
        }
    }
}