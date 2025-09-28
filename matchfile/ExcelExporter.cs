
using System.Data;
using ClosedXML.Excel;

public class ExcelExporter
{
    public static void ExportDataTableToExcel(DataTable dataTable, string filePath)
    {


        using (var workbook = new XLWorkbook())
        {
            var worksheet = workbook.Worksheets.Add(dataTable, "Sheet1");
            
            // 设置表头样式
            var headerRange = worksheet.Range(1, 1, 1, dataTable.Columns.Count);
            headerRange.Style.Font.Bold = true;
            headerRange.Style.Fill.BackgroundColor = XLColor.LightGray;
            
            // 自动调整列宽
            worksheet.Columns().AdjustToContents();
            
            workbook.SaveAs(filePath);
        }

        // 设置EPPlus许可证上下文（EPPlus 5+需要）
        // ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
        
        // using (var package = new ExcelPackage())
        // {
        //     // 创建工作表
        //     var worksheet = package.Workbook.Worksheets.Add("Sheet1");
            
        //     // 添加表头
        //     for (int i = 0; i < dataTable.Columns.Count; i++)
        //     {
        //         worksheet.Cells[1, i + 1].Value = dataTable.Columns[i].ColumnName;
        //         worksheet.Cells[1, i + 1].Style.Font.Bold = true;
        //     }
            
        //     // 添加数据
        //     for (int row = 0; row < dataTable.Rows.Count; row++)
        //     {
        //         for (int col = 0; col < dataTable.Columns.Count; col++)
        //         {
        //             worksheet.Cells[row + 2, col + 1].Value = dataTable.Rows[row][col];
        //         }
        //     }
            
        //     // 自动调整列宽
        //     worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();
            
        //     // 保存文件
        //     package.SaveAs(new FileInfo(filePath));
        // }
    }
}