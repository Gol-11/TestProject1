using System;
using System.Collections.Generic;
using System.IO;
using OfficeOpenXml;

namespace TestProject
{
    public class ExcelHelper
    {
        private string _filePath;
        private ExcelPackage _pkg;
        private Dictionary<string, (ExcelWorksheet Sheet, int DataColumns)> _sheets
            = new Dictionary<string, (ExcelWorksheet, int)>();

        public ExcelHelper(string filePath)
        {
            ExcelPackage.License.SetNonCommercialPersonal("Student");
            _filePath = filePath;
        }

        public void MoFile(string sheetName)
        {
            if (_pkg == null)
                _pkg = new ExcelPackage(new FileInfo(_filePath));

            if (!_sheets.ContainsKey(sheetName))
            {
                var ws = _pkg.Workbook.Worksheets[sheetName];
                int dataCols = ws.Dimension.Columns;
                _sheets[sheetName] = (ws, dataCols);
            }
        }

        public List<Dictionary<string, string>> DocDuLieu(string sheetName)
        {
            var danhSach = new List<Dictionary<string, string>>();

            using (var pkg = new ExcelPackage(new FileInfo(_filePath)))
            {
                var sheet = pkg.Workbook.Worksheets[sheetName];
                int tongHang = sheet.Dimension.Rows;
                int tongCot = sheet.Dimension.Columns;

                var headers = new List<string>();
                for (int c = 1; c <= tongCot; c++)
                    headers.Add(sheet.Cells[1, c].Text?.Trim() ?? $"Col{c}");

                for (int h = 2; h <= tongHang; h++)
                {
                    if (string.IsNullOrWhiteSpace(sheet.Cells[h, 1].Text)) continue;

                    var row = new Dictionary<string, string> { ["__SoHang__"] = h.ToString() };
                    for (int c = 1; c <= tongCot; c++)
                        row[headers[c - 1]] = sheet.Cells[h, c].Text?.Trim() ?? "";

                    danhSach.Add(row);
                }
            }

            return danhSach;
        }

        public void GhiKetQuaVaAnh(string sheetName, int soHang,
                                    string ketQua, string ghiChu, string duongDanAnh)
        {
            var (sheet, dataCols) = _sheets[sheetName];

            int colKetQua = dataCols + 1;
            int colGhiChu = dataCols + 2;
            int colAnh = dataCols + 3;

            sheet.Cells[soHang, colKetQua].Value = ketQua;
            sheet.Cells[soHang, colGhiChu].Value = ghiChu;

            if (!string.IsNullOrEmpty(duongDanAnh) && File.Exists(duongDanAnh))
            {
                var pic = sheet.Drawings.AddPicture(
                    $"Img_{sheetName}_{soHang}_{Guid.NewGuid():N}",
                    new FileInfo(duongDanAnh)
                );
                pic.From.Row = soHang - 1;
                pic.From.Column = colAnh - 1;
                pic.SetSize(200, 120);
                sheet.Row(soHang).Height = 100;
                sheet.Column(colAnh).Width = 30;
            }
        }

        public void LuuFile()
        {
            _pkg?.Save();
            _pkg?.Dispose();
            _pkg = null;
        }
    }
}