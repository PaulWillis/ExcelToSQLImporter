using System;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using ClosedXML.Excel;
using System.Configuration;

namespace ExcelToSqlImporter
{
    /// <summary>
    ///  This program imports an excel spreadsheet into SQL Server.
    /// </summary>
    class Program
    {
        static void Main(string[] args)
        {
            string excelFilePath = ConfigurationManager.AppSettings["ExcelFilePath"];
            string connectionString = ConfigurationManager.ConnectionStrings["TvcOperationsDB"].ConnectionString;
            string tableName = ConfigurationManager.AppSettings["TableName"];
            string sheetName = ConfigurationManager.AppSettings["SheetName"];
             
            try
            {
                ImportExcelToSql(excelFilePath, connectionString, tableName, sheetName);
                Console.WriteLine("Import completed successfully!");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }

            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }

        static void ImportExcelToSql(string excelFilePath, string connectionString,
                                     string tableName, string sheetName)
        {
            if (!File.Exists(excelFilePath))
            {
                throw new FileNotFoundException($"Excel file not found: {excelFilePath}");
            }

            DataTable dataTable = new DataTable();

            // Read excel file
            using (var workbook = new XLWorkbook(excelFilePath))
            {
                var worksheet = workbook.Worksheet(sheetName);

                if (worksheet == null)
                {
                    throw new Exception($"Sheet '{sheetName}' was not found in the excel file.");
                }

                // Get the used range
                var range = worksheet.RangeUsed();

                if (range == null)
                {
                    throw new Exception("This worksheet is empty.");
                }

                // Read headers
                var firstRow = range.FirstRow();
                foreach (var cell in firstRow.CellsUsed())
                {
                    string columnName = cell.GetString();

                    // Clean column name (remove special characters)
                    columnName = CleanColumnName(columnName);

                    dataTable.Columns.Add(columnName, typeof(string));
                }

                Console.WriteLine($"Found {dataTable.Columns.Count} columns");

                // Read data rows
                int rowCount = 0;
                bool isFirstRow = true;

                foreach (var row in range.RowsUsed())
                {
                    // Skip header row
                    if (isFirstRow)
                    {
                        isFirstRow = false;
                        continue;
                    }

                    var dataRow = dataTable.NewRow();

                    // Iterate through all columns 
                    for (int colIndex = 0; colIndex < dataTable.Columns.Count; colIndex++)
                    {
                        var cell = row.Cell(colIndex + 1);  
                        string cellValue = cell.GetString();

                        // Set to null if blank, otherwise set the value
                        dataRow[colIndex] = string.IsNullOrWhiteSpace(cellValue) ? DBNull.Value : (object)cellValue;
                    }

                    dataTable.Rows.Add(dataRow);
                    rowCount++;
                }

                Console.WriteLine($"Read {rowCount} rows from excel");
            }

            // Create and import
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                 
                DropTableIfExists(connection, tableName);
                 
                CreateTable(connection, tableName, dataTable);
                Console.WriteLine($"Created table: {tableName}");
                 
                BulkInsertData(connection, tableName, dataTable);
                Console.WriteLine($"Inserted {dataTable.Rows.Count} rows");
            }
        }




        static void DropTableIfExists(SqlConnection connection, string tableName)
        {
            string dropQuery = $@"
                IF OBJECT_ID('{tableName}', 'U') IS NOT NULL 
                    DROP TABLE {tableName}";

            using (SqlCommand command = new SqlCommand(dropQuery, connection))
            {
                command.ExecuteNonQuery();
            }
        }

        static void CreateTable(SqlConnection connection, string tableName, DataTable dataTable)
        {
            string createTableQuery = $"CREATE TABLE {tableName} (";

            foreach (DataColumn column in dataTable.Columns)
            {
                createTableQuery += $"[{column.ColumnName}] VARCHAR(500), ";
            }

            // Remove last comma and space and add closing paren.
            createTableQuery = createTableQuery.TrimEnd(',', ' ') + ")";

            using (SqlCommand command = new SqlCommand(createTableQuery, connection))
            {
                command.ExecuteNonQuery();
            }
        }

        static void BulkInsertData(SqlConnection connection, string tableName, DataTable dataTable)
        {
            using (SqlBulkCopy bulkCopy = new SqlBulkCopy(connection))
            {
                bulkCopy.DestinationTableName = tableName;
                bulkCopy.BatchSize = 1000;
                bulkCopy.BulkCopyTimeout = 600;  

                // Map columns
                foreach (DataColumn column in dataTable.Columns)
                {
                    bulkCopy.ColumnMappings.Add(column.ColumnName, column.ColumnName);
                }

                bulkCopy.WriteToServer(dataTable);
            }
        }

        static string CleanColumnName(string columnName)
        {
            if (string.IsNullOrWhiteSpace(columnName))
            {
                return "Column" + Guid.NewGuid().ToString("N").Substring(0, 8);
            }

            // Replace special characters with underscore
            columnName = System.Text.RegularExpressions.Regex.Replace(columnName, @"[^a-zA-Z0-9_]", "_");

            // Ensure does not start with a number
            if (char.IsDigit(columnName[0]))
            {
                columnName = "_" + columnName;
            }

            // Trim to length
            if (columnName.Length > 100)
            {
                columnName = columnName.Substring(0, 100);
            }

            return columnName;
        }
    }
}