using System.Data;
using mptl;

// DAPMatch dAPMatch = new DAPMatch();
// dAPMatch.DoMatch();

EplanetMatch eplanetMatch = new EplanetMatch();
eplanetMatch.DoMatch();

// DataTable dataTable = new DataTable();

// dataTable.Columns.Add("c1", typeof(string));
// dataTable.Columns.Add("c2", typeof(string));
// dataTable.Columns.Add("c3", typeof(string));
// dataTable.Columns.Add("c4", typeof(string));
// dataTable.Columns.Add("c5", typeof(string));

// int i = 10;
// while(i > 0)
// {
//     DataRow row = dataTable.NewRow();
//     row["c1"] = "C1-" + i.ToString();
//     row["c2"] = "C2-" + i.ToString();
//     if (i > 5)
//     {
//         row["c3"] = "Y";
//     }
//     else
//     {
//         row["c3"] = "N";
//     }
//     dataTable.Rows.Add(row);
//     i--;
// }

// foreach (DataRow row in dataTable.Rows)
// {
//     Console.WriteLine($"{row["c1"]}\t{row["c2"]}\t{row["c3"]}\t{row["c4"]}\t{row["c5"]}");
// }

// DataTable dataTable2 = dataTable.Clone();
// foreach (DataRow row in dataTable.Rows)
// {
//     if (row["c3"].ToString() == "Y")
//     {
//         dataTable2.ImportRow(row);
//     }

// }

// foreach (DataRow row in dataTable2.Rows)
// {
//     Console.WriteLine($"{row["c1"]}\t{row["c2"]}\t{row["c3"]}\t{row["c4"]}\t{row["c5"]}");
// }