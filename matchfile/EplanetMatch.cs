using System.Data;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace mptl;

public class EplanetMatch
{
    public void DoMatch()
    {
        string pattern = @"2025/09/06";

        string filePath_log = @"source/eplanet04TO07.4";
        string filePath_picture = @"source/filelist+1.txt";

        List<Match> matches_log = new List<Match>();


        // 日期在行首，sn在[>后
        string currentDate = "";
        foreach (var line in File.ReadLines(filePath_log))
        {
            // string line = "[DEBUG] 2025-09-14 00:00:06,066 request: api/dap/dispenser, {'sn': '[>16P0211966VAKD25725V29044S0000-XN58480', 'TransactionId': '[>16P0211966VAKD25725V29044S0000-XN58480_SA_2025091401517846', ...}";
            if (!line.Contains("RequesDapMinio - get RequesDapMinio signal is"))
            {
                continue;
            }

            // 提取时间
            var timeMatch = Regex.Match(line, @"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}");
            string logDate = timeMatch.Success ? timeMatch.Value : "";
            if (currentDate == "")
            {
                currentDate = logDate.Substring(0, 10);
            }

            // 提取sn
            var snMatch = Regex.Match(line, @"""sn"":\s*""([^""]*)""");
            string logSn = snMatch.Success ? snMatch.Groups[1].Value : "";

            bool exists = matches_log.Any(m => m.logSn == logSn);
            if (exists)
            {
                continue;
            }

            #region
            // 提取iecSn信息
            var iecSnMatch = Regex.Match(line, @"""iecSn"":\s*""([^""]*)""");
            string logiecSn = iecSnMatch.Success ? iecSnMatch.Groups[1].Value : "";

            // 提取TransactionId信息                    
            var transactionIdMatch = Regex.Match(line, @"""TransactionId"":\s*""([^""]*)""");
            string logtransactionId = transactionIdMatch.Success ? transactionIdMatch.Groups[1].Value : "";
            // if (transactionIdMatch.Success) result["TransactionId"] = transactionIdMatch.Groups[1].Value;

            // 提取panelSn信息
            var panelSnMatch = Regex.Match(line, @"""panelSn"":\s*""([^""]*)""");
            string logpanelSn = panelSnMatch.Success ? panelSnMatch.Groups[1].Value : "";
            // if (panelSnMatch.Success) result["panelSn"] = panelSnMatch.Groups[1].Value;

            // 提取family信息
            var familyMatch = Regex.Match(line, @"""family"":\s*""([^""]*)""");
            string logfamily = familyMatch.Success ? familyMatch.Groups[1].Value : "";
            // if (familyMatch.Success) result["family"] = familyMatch.Groups[1].Value;

            // 提取model信息
            var modelMatch = Regex.Match(line, @"""model"":\s*""([^""]*)""");
            string logmodel = modelMatch.Success ? modelMatch.Groups[1].Value : "";
            // if (modelMatch.Success) result["model"] = modelMatch.Groups[1].Value;

            // 提取custPn信息
            var custPnMatch = Regex.Match(line, @"""custPn"":\s*""([^""]*)""");
            string logcustPn = custPnMatch.Success ? custPnMatch.Groups[1].Value : "";
            // if (custPnMatch.Success) result["custPn"] = custPnMatch.Groups[1].Value;

            // 提取testTime信息
            var testTimeMatch = Regex.Match(line, @"""testTime"":\s*""([^""]*)""");
            string logtestTime = testTimeMatch.Success ? testTimeMatch.Groups[1].Value : "";
            // if (testTimeMatch.Success) result["testTime"] = testTimeMatch.Groups[1].Value;

            #endregion

            if (logDate != "" && logSn != "")
            {
                Match match = new Match();
                match.logDate = logDate;
                match.logSn = logSn;
                match.TransactionId = logtransactionId;
                match.iecSn = logiecSn;
                match.panelSn = logpanelSn;
                match.family = logfamily;
                match.model = logDate;
                match.custPn = logcustPn;
                match.testTime = logtestTime;
                match.mark = "Y";
                matches_log.Add(match);
            }
        }

        // 测试输出
        // foreach (var row in matches_log)
        // {
        //     Console.WriteLine($"{row.logDate}\t{row.logSn}\t{row.TransactionId}\t{row.iecSn}\t{row.panelSn}\t{row.family}\t{row.model}\t{row.custPn}\t{row.testTime}");
        // }


        List<Match> matches_picture = new List<Match>();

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

                Match match = new Match();
                match.pictureDate = pictureDate;
                match.pictureName = currentDate + "/" + pictureName;
                match.mark = "Y";
                matches_picture.Add(match);
            }
        }

        // 测试输出
        // foreach (var row in matches_picture)
        // {
        //     Console.WriteLine($"{row.logDate}\t{row.logSn}\t{row.TransactionId}\t{row.iecSn}\t{row.panelSn}\t{row.family}\t{row.model}\t{row.custPn}\t{row.testTime}");
        // }

        List<Match> matches_result = MergeMatches(matches_picture, matches_log);
        foreach (var row in matches_result)
        {
            Console.WriteLine($"{row.logDate}\t{row.logSn}\t{row.TransactionId}\t{row.iecSn}\t{row.panelSn}\t{row.family}\t{row.model}\t{row.custPn}\t{row.testTime}");
        }

        try
        {
            string filename = DateTime.Now.Hour.ToString() + DateTime.Now.Minute.ToString() + DateTime.Now.Second.ToString();
            var exporter = new ExcelExporter2();
            exporter.ExportToExcel(matches_result, "exported_data" + filename + ".xlsx");
            Console.WriteLine($"数据已成功导出到: {"exported_data" + filename + ".xlsx"}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"导出失败: {ex.Message}");
        }
    }

    private DateTime ParseDateTime(string dateTimeStr)
    {
        if (DateTime.TryParseExact(dateTimeStr.Replace('T', ' ').Substring(0, 16), "yyyy-MM-dd HH:mm",
            System.Globalization.CultureInfo.InvariantCulture,
            System.Globalization.DateTimeStyles.None, out DateTime result))
        {
            return result;
        }

        // 如果解析失败，尝试使用默认解析
        return DateTime.Parse(dateTimeStr);
    }

    public List<Match> MergeMatches(List<Match> matches_picture, List<Match> matches_log)
    {
        // 首先按时间排序，确保按时间顺序处理
        // var sortedPictures = matches_picture.OrderBy(m => m.pictureDate).ToList();
        // var sortedLogs = matches_log.OrderBy(m => m.logDate).ToList();
        var sortedPictures = matches_picture;
        var sortedLogs = matches_log;

        var result = new List<Match>();
        int pictureIndex = 0;
        int logIndex = 0;

        while (pictureIndex < sortedPictures.Count || logIndex < sortedLogs.Count)
        {
            if (pictureIndex >= sortedPictures.Count)
            {
                // 如果图片数据已经处理完，将剩余的日志数据直接加入结果
                result.Add(sortedLogs[logIndex]);
                logIndex++;
                continue;
            }

            if (logIndex >= sortedLogs.Count)
            {
                // 如果日志数据已经处理完，将剩余的图片数据直接加入结果
                result.Add(sortedPictures[pictureIndex]);
                pictureIndex++;
                continue;
            }

            var picture = sortedPictures[pictureIndex];
            var log = sortedLogs[logIndex];

            // 解析时间字符串（假设时间格式为 "yyyy-MM-dd HH:mm:ss"）
            DateTime pictureTime = ParseDateTime(picture.pictureDate);
            DateTime logTime = ParseDateTime(log.logDate);

            // 计算时间差：pictureDate + 15min - logDate
            DateTime pictureTimePlus15 = pictureTime.AddMinutes(15);
            TimeSpan timeDiff = pictureTimePlus15 - logTime;

            // 检查是否满足条件：时间差绝对值 <= 1分钟
            if (Math.Abs(timeDiff.TotalMinutes) <= 1)
            {
                // 合并两个对象
                var mergedMatch = MergeMatchObjects(picture, log);
                mergedMatch.logResult = "Y";
                result.Add(mergedMatch);
                pictureIndex++;
                logIndex++;
            }
            else if (pictureTimePlus15 < logTime)
            {
                // 图片时间+15分钟仍然小于日志时间，说明图片时间较小
                picture.logResult = "NoLog";
                result.Add(picture);
                pictureIndex++;
            }
            else
            {
                // 图片时间+15分钟大于日志时间，说明日志时间较小
                log.logResult = "NoPicture";
                result.Add(log);
                logIndex++;
            }
        }

        return result;
    }

    private Match MergeMatchObjects(Match picture, Match log)
    {
        return new Match
        {
            // 从picture对象获取的数据
            pictureDate = picture.pictureDate,
            pictureName = picture.pictureName,

            // 从log对象获取的数据
            logDate = log.logDate,
            logSn = log.logSn,
            logResult = log.logResult,

            // 其他字段可以根据需要设置优先级或合并逻辑
            TransactionId = log.TransactionId ?? picture.TransactionId,
            iecSn = log.iecSn ?? picture.iecSn,
            panelSn = log.panelSn ?? picture.panelSn,
            family = log.family ?? picture.family,
            model = log.model ?? picture.model,
            custPn = log.custPn ?? picture.custPn,
            testTime = log.testTime ?? picture.testTime,
            mark = log.mark ?? picture.mark
        };
    }
}
