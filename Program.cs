using System;
using System.Collections.Generic;
using MySql.Data.MySqlClient; // Use MySql.Data.MySqlClient for MySQL
using IronXL;
using System.Threading.Tasks;
 
 
public class MyDataModel
{
    public int Id { get; set; }
    public required string Name { get; set; }
    public DateTime Date { get; set; }
}
 
class Program
{
    static async Task Main(string[] args)
    {
        string excelPath = "/Users/kunaltomar/Downloads/file_example_XLS_10.xlsx"; 
        string connString = "Server=localhost;Database=MyDB;User Id=myuser;Password=mypassword;";
 
        while (true)
        {
            try
            {
                Console.WriteLine($"{DateTime.Now}: Reading Excel...");
                var data = ReadExcel(excelPath);
 
                Console.WriteLine($"{DateTime.Now}: Inserting into Database...");
                InsertData(data, connString);
 
                Console.WriteLine($"{DateTime.Now}: Waiting 10 minutes...");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
 
            await Task.Delay(TimeSpan.FromMinutes(10));
        }
    }
 
    public static List<MyDataModel> ReadExcel(string filePath)
    {
        var list = new List<MyDataModel>();
        WorkBook workbook = WorkBook.Load(filePath);
        WorkSheet sheet = workbook.DefaultWorkSheet;
 
        foreach (var row in sheet.Rows.Skip(1)) // Skip header
        {
            list.Add(new MyDataModel
            {
                Id = int.Parse(row.Columns[0].IntValue.ToString()),
                Name = row.Columns[1].StringValue,
                Date = row.Columns[2].DateTimeValue ?? DateTime.MinValue
 
            });
        }
        return list;
    }
 
    public static void InsertData(List<MyDataModel> data, string connectionString)
    {
        using (var conn = new MySqlConnection(connectionString)) // ✅ MySQL connection
        {
            conn.Open();
            foreach (var item in data)
            {
                using (var cmd = new MySqlCommand(  // ✅ MySQL command
                    "INSERT INTO MyTable (Id, Name, Date) VALUES (@Id, @Name, @Date)", conn))
                {
                    cmd.Parameters.AddWithValue("@Id", item.Id);
                    cmd.Parameters.AddWithValue("@Name", item.Name);
                    cmd.Parameters.AddWithValue("@Date", item.Date);
                    cmd.ExecuteNonQuery();
                }
            }
        }
    }
}
 
 