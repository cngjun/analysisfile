using System.Data;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace mptl;

public class DAPMatch
{
    public void DoMatch()
    {
        string pattern = @"2025/09/14";

        string filePath_log = @"09-14.log";
        string filePath_picture = @"filelist 1.txt";

        // string configText = File.ReadAllText("setting.json");
        // AppConfig config = JsonSerializer.Deserialize<AppConfig>(configText);

        // string pattern = config.pattern;
        // string filePath_log = "Source/" + config.filePath_log;
        // string filePath_picture = "Source/" + config.filePath_picture;

        DataTable dt_log = new DataTable();
        dt_log.Columns.Add("logDate", typeof(string));
        dt_log.Columns.Add("logSn", typeof(string));
        dt_log.Columns.Add("logResult", typeof(string));
        dt_log.Columns.Add("pictureName", typeof(string));
        dt_log.Columns.Add("pictureDate", typeof(string));

        dt_log.Columns.Add("TransactionId", typeof(string));
        dt_log.Columns.Add("iecSn", typeof(string));
        dt_log.Columns.Add("panelSn", typeof(string));
        dt_log.Columns.Add("family", typeof(string));
        dt_log.Columns.Add("model", typeof(string));
        dt_log.Columns.Add("custPn", typeof(string));
        dt_log.Columns.Add("testTime", typeof(string));

        // 日期在行首，sn在[>后
        string currentDate = "";
        int i = 0;
        Regex regex = new Regex(@"^(?<date>\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2},\d{3}).*?\[>(?<sn>[^\]]+)");
        foreach (var line in File.ReadLines(filePath_log))
        {
            // string line = "[DEBUG] 2025-09-14 00:00:06,066 request: api/dap/dispenser, {'sn': '[>16P0211966VAKD25725V29044S0000-XN58480', 'TransactionId': '[>16P0211966VAKD25725V29044S0000-XN58480_SA_2025091401517846', ...}";

            // 提取时间
            var timeMatch = Regex.Match(line, @"\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2},\d{3}");
            string logDate = timeMatch.Success ? timeMatch.Value : "";
            if (currentDate == "")
            {
                currentDate = logDate.Substring(0, 10);
            }

            // 提取sn
            var snMatch = Regex.Match(line, @"'sn': '([^']+)'");
            string logSn = snMatch.Success ? snMatch.Groups[1].Value : "";

            bool exists = dt_log.AsEnumerable().Any(row => row.Field<string>("logSn") == logSn);
            if (exists)
            {
                continue;
            }

            // 提取iecSn信息
            var iecSnMatch = Regex.Match(line, @"'iecSn':\s*'([^']*)'");
            string logiecSn = iecSnMatch.Success ? iecSnMatch.Groups[1].Value : "";

            // 提取TransactionId信息
            var transactionIdMatch = Regex.Match(line, @"'TransactionId':\s*'([^']*)'");
            string logtransactionId = transactionIdMatch.Success ? transactionIdMatch.Groups[1].Value : "";
            // if (transactionIdMatch.Success) result["TransactionId"] = transactionIdMatch.Groups[1].Value;

            // 提取panelSn信息
            var panelSnMatch = Regex.Match(line, @"'panelSn':\s*'([^']*)'");
            string logpanelSn = panelSnMatch.Success ? panelSnMatch.Groups[1].Value : "";
            // if (panelSnMatch.Success) result["panelSn"] = panelSnMatch.Groups[1].Value;

            // 提取family信息
            var familyMatch = Regex.Match(line, @"'family':\s*'([^']*)'");
            string logfamily = familyMatch.Success ? familyMatch.Groups[1].Value : "";
            // if (familyMatch.Success) result["family"] = familyMatch.Groups[1].Value;

            // 提取model信息
            var modelMatch = Regex.Match(line, @"'model':\s*'([^']*)'");
            string logmodel = modelMatch.Success ? modelMatch.Groups[1].Value : "";
            // if (modelMatch.Success) result["model"] = modelMatch.Groups[1].Value;

            // 提取custPn信息
            var custPnMatch = Regex.Match(line, @"'custPn':\s*'([^']*)'");
            string logcustPn = custPnMatch.Success ? custPnMatch.Groups[1].Value : "";
            // if (custPnMatch.Success) result["custPn"] = custPnMatch.Groups[1].Value;

            // 提取testTime信息
            var testTimeMatch = Regex.Match(line, @"'testTime':\s*'([^']*)'");
            string logtestTime = testTimeMatch.Success ? testTimeMatch.Groups[1].Value : "";
            // if (testTimeMatch.Success) result["testTime"] = testTimeMatch.Groups[1].Value;

            if (logDate != "" && logSn != "")
            {
                DataRow row = dt_log.NewRow();
                row["logDate"] = logDate;
                row["logSn"] = logSn;
                row["TransactionId"] = logtransactionId;
                row["iecSn"] = logiecSn;
                row["panelSn"] = logpanelSn;
                row["family"] = logfamily;
                row["model"] = logmodel;
                row["custPn"] = logcustPn;
                row["testTime"] = logtestTime;
                dt_log.Rows.Add(row);
            }

            var match = Regex.Match(line, @"'result': (\w+)");
            string result = match.Success ? match.Groups[1].Value : "";

            if (result != "")
            {
                dt_log.Rows[i]["logResult"] = result;
                i++;
            }
        }

        // 测试输出
        // foreach (DataRow row in dt_log.Rows)
        // {
        //   Console.WriteLine($"{row["logDate"]}\t{row["logSn"]}\t{row["logResult"]}");
        // }


        DataTable dt_picture = new DataTable();
        dt_picture.Columns.Add("logDate", typeof(string));
        dt_picture.Columns.Add("logSn", typeof(string));
        dt_picture.Columns.Add("logResult", typeof(string));
        dt_picture.Columns.Add("pictureName", typeof(string));
        dt_picture.Columns.Add("pictureDate", typeof(string));

        dt_picture.Columns.Add("TransactionId", typeof(string));
        dt_picture.Columns.Add("iecSn", typeof(string));
        dt_picture.Columns.Add("panelSn", typeof(string));
        dt_picture.Columns.Add("family", typeof(string));
        dt_picture.Columns.Add("model", typeof(string));
        dt_picture.Columns.Add("custPn", typeof(string));
        dt_picture.Columns.Add("testTime", typeof(string));

        foreach (var line in File.ReadLines(filePath_picture))
        {
            // 跳过空行
            if (string.IsNullOrWhiteSpace(line)) continue;
            bool containsDate2 = Regex.IsMatch(line, pattern);
            if (!containsDate2)
            {
                continue;
            }

            if (!line.Contains("JPG"))
            {
                continue;
            }

            // 按空格分割，获取日期和文件名
            var parts = line.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length >= 3)
            {
                string pictureDate = parts[0] + " " + parts[1];
                string pictureName = parts[3];

                DataRow row = dt_picture.NewRow();
                row["pictureDate"] = pictureDate;
                row["pictureName"] = currentDate + "/" + pictureName;
                dt_picture.Rows.Add(row);
            }
        }

        // 测试输出
        // foreach (DataRow row in dt_picture.Rows)
        // {
        //   Console.WriteLine($"{row["pictureDate"]}\t{row["pictureName"]}");
        // }





        if (dt_log.Rows.Count > dt_picture.Rows.Count)
        {
            foreach (DataRow logRow in dt_log.Rows)
            {
                DateTime logDate;
                if (!DateTime.TryParseExact(logRow["logDate"].ToString(), "yyyy-MM-dd HH:mm:ss,fff", null, System.Globalization.DateTimeStyles.None, out logDate))
                    continue;

                bool matched = false;
                foreach (DataRow picRow in dt_picture.Rows)
                {
                    DateTime picDate;
                    if (!DateTime.TryParseExact(picRow["pictureDate"].ToString(), "yyyy/MM/dd HH:mm", null, System.Globalization.DateTimeStyles.None, out picDate))
                        continue;

                        // 判断是否在正负30秒区间
                        if (Math.Abs((logDate - picDate).TotalSeconds) <= 60)
                        {
                            logRow["pictureDate"] = picRow["pictureDate"];
                            logRow["pictureName"] = picRow["pictureName"];
                            matched = true;
                            if (dt_picture.Rows.Count > 0)
                            {
                                dt_picture.Rows[0].Delete();
                                dt_picture.AcceptChanges();
                            }
                            break; // 找到后跳出，继续下一个logRow
                        }
                }
                // 未匹配则不处理，继续查找下一行dt_picture
            }
            // 输出结果
            foreach (DataRow row in dt_log.Rows)
            {
                Console.WriteLine($"{row["logDate"]}\t{row["logSn"]}\t{row["logResult"]}\t{row["pictureDate"]}\t{row["pictureName"]}");
            }

            try
            {
                string filename = DateTime.Now.Hour.ToString() + DateTime.Now.Minute.ToString() + DateTime.Now.Second.ToString();
                ExcelExporter.ExportDataTableToExcel(dt_log, "exported_data" + filename + ".xlsx");
                Console.WriteLine($"数据已成功导出到: {"exported_data" + filename + ".xlsx"}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"导出失败: {ex.Message}");
            }
        }
        else
        {
            foreach (DataRow pictureRow in dt_picture.Rows)
            {
                DateTime pictureDate;
                if (!DateTime.TryParseExact(pictureRow["pictureDate"].ToString(), "yyyy/MM/dd HH:mm", null, System.Globalization.DateTimeStyles.None, out pictureDate))
                    continue;

                bool matched = false;
                foreach (DataRow picRow in dt_log.Rows)
                {
                    DateTime picDate;
                    if (!DateTime.TryParseExact(picRow["logDate"].ToString(), "yyyy-MM-dd HH:mm:ss,fff", null, System.Globalization.DateTimeStyles.None, out picDate))
                        continue;

                    // 判断是否在正负30秒区间
                    if (Math.Abs((picDate - pictureDate).TotalSeconds) <= 60)
                    {
                        pictureRow["logDate"] = picRow["logDate"];
                        pictureRow["logSn"] = picRow["logSn"];
                        pictureRow["logResult"] = picRow["logResult"];

                        pictureRow["TransactionId"] = picRow["TransactionId"];
                        pictureRow["iecSn"] = picRow["iecSn"];
                        pictureRow["panelSn"] = picRow["panelSn"];
                        pictureRow["family"] = picRow["family"];
                        pictureRow["model"] = picRow["model"];
                        pictureRow["custPn"] = picRow["custPn"];
                        pictureRow["testTime"] = picRow["testTime"];
        
                        matched = true;
                        if (dt_log.Rows.Count > 0)
                        {
                            dt_log.Rows[0].Delete();
                            dt_log.AcceptChanges();
                        }
                        break; // 找到后跳出，继续下一个pictureRow
                    }
                }
                // 未匹配则不处理，继续查找下一行dt_log
            }
            // 输出结果
            foreach (DataRow row in dt_picture.Rows)
            {
                Console.WriteLine($"{row["logDate"]}\t{row["logSn"]}\t{row["logResult"]}\t{row["pictureDate"]}\t{row["pictureName"]}");
            }

            try
            {
                string filename = DateTime.Now.Hour.ToString() + DateTime.Now.Minute.ToString() + DateTime.Now.Second.ToString();
                ExcelExporter.ExportDataTableToExcel(dt_picture, "exported_data" + filename + ".xlsx");
                Console.WriteLine($"数据已成功导出到: {"exported_data" + filename + ".xlsx"}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"导出失败: {ex.Message}");
            }
        }

    }
}
