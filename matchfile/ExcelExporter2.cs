using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.IO;

public class ExcelExporter2
{
    public void ExportToExcel(List<Match> matches, string filePath)
    {
        try
        {
            // 创建新的工作簿
            using (var workbook = new XLWorkbook())
            {
                // 添加工作表
                var worksheet = workbook.Worksheets.Add("Matches Data");
                
                // 设置标题行
                var headers = new string[] 
                {
                    "Log Date", "Picture Date", "Picture Name", "Log SN", 
                    "Log Result", "Transaction ID", "IEC SN", "Panel SN",
                    "Family", "Model", "Customer PN", "Test Time", "Mark"
                };
                
                // 写入标题行并设置样式
                for (int i = 0; i < headers.Length; i++)
                {
                    worksheet.Cell(1, i + 1).Value = headers[i];
                    worksheet.Cell(1, i + 1).Style.Font.Bold = true;
                    worksheet.Cell(1, i + 1).Style.Fill.BackgroundColor = XLColor.LightGray;
                }
                
                // 写入数据行
                int row = 2;
                foreach (var match in matches)
                {
                    worksheet.Cell(row, 1).Value = match.logDate;
                    worksheet.Cell(row, 2).Value = match.pictureDate;
                    worksheet.Cell(row, 3).Value = match.pictureName;
                    worksheet.Cell(row, 4).Value = match.logSn;
                    worksheet.Cell(row, 5).Value = match.logResult;
                    worksheet.Cell(row, 6).Value = match.TransactionId;
                    worksheet.Cell(row, 7).Value = match.iecSn;
                    worksheet.Cell(row, 8).Value = match.panelSn;
                    worksheet.Cell(row, 9).Value = match.family;
                    worksheet.Cell(row, 10).Value = match.model;
                    worksheet.Cell(row, 11).Value = match.custPn;
                    worksheet.Cell(row, 12).Value = match.testTime;
                    worksheet.Cell(row, 13).Value = match.mark;
                    row++;
                }
                
                // 自动调整列宽
                worksheet.Columns().AdjustToContents();
                
                // 添加边框
                var range = worksheet.Range(1, 1, row - 1, headers.Length);
                range.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                range.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                
                // 保存文件
                workbook.SaveAs(filePath);
            }
            
            Console.WriteLine($"Excel文件已成功导出到: {filePath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"导出Excel时发生错误: {ex.Message}");
            throw;
        }
    }
}