using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Web;
using System.Web.Helpers;
using DataAccessLayer.Class;
using DomainLayer.Models;
using DomainLayer.ViewModels;
using DomainLayer;
using LinkBoxUI.Context;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using NPOI.HSSF.Record.Common;
using RestSharp;
using System.Security.Cryptography.Xml;
using System.IO;
using NPOI.SS.Formula.Functions;
using NPOI.SS.Formula.PTG;
using System.Net;
using System.Web.UI.WebControls;
using NPOI.OpenXmlFormats.Wordprocessing;
using System.Net.Security;
using System.Security.Cryptography.X509Certificates;
namespace LinkBoxUI.Services
{
    public class PeopleNaveeServices
    {
        private RestClient restClient;
        private RestRequest restRequest;
        private readonly LinkboxDb _context = new LinkboxDb();



        public async Task<string> UploadAnnualLeave(string ProcessCode)
        {
            try
            {

                var creds = _context.Process
                      .Where(x => x.ProcessCode == ProcessCode) // Filter by ProcessCode
                      .Join(
                          _context.ProcessMap, // Join with ProcessMap table
                          process => process.ProcessId, // Key from Process table
                          processMap => processMap.ProcessId, // Key from ProcessMap table
                          (process, processMap) => new // Project the result
                          {
                              MapId = processMap.MapId,
                              // Add other fields you need from Process or ProcessMap
                          }
                      ).OrderByDescending(x => x.MapId)
                .ToList();


                var syncSet = _context.Syncs.Where(sel => sel.Code.Contains("PN Sync")).FirstOrDefault();
                var constr = DataAccess.GetMySqlConn(syncSet.IpAddress, syncSet.ServerPort.ToString(), syncSet.DbName, syncSet.DbUser, syncSet.DbPass);
                string get_holiday = $"SELECT holiday_name,holiday_date,location FROM `tabHoliday` WHERE holiday_date <= '{DateTime.Now.Year + 1}-01-01' AND holiday_date >= '{DateTime.Now.Year}-01-01'";
                var holidaylist = DataAccess.MySqlSelect(get_holiday, constr, out string _oMsgQry);
                if (!string.IsNullOrEmpty(_oMsgQry)) { throw new Exception(_oMsgQry); }


                var Schedule = _context.Schedules.Where(x => x.Process == ProcessCode).FirstOrDefault();

                foreach (var entry in creds)
                {
                    var PathCode = _context.FieldMappings.Where(x => x.MapId == entry.MapId)
                        .Join(
                                _context.PathSetup,
                                map => map.PathCode,
                                path => path.PathCode,
                                (map, path) => new
                                {
                                    LocalPath = path.LocalPath,
                                    FileName = map.FileName,
                                    Endpoint = map.HeaderWorksheet
                                }
                        ).FirstOrDefault();



                    var FieldSets = _context.Headers.Where(x => x.MapId == entry.MapId).ToList();



                    string pattern = System.IO.Path.GetFileNameWithoutExtension(PathCode.FileName);
                    string[] inputParts = pattern.Split('_');

                    if (inputParts.Length < 2 || !inputParts[1].All(char.IsDigit))  // Validate filename format
                    {
                        Console.WriteLine("Invalid filename format: " + PathCode.FileName);
                        continue;
                    }

                    string prefix = inputParts[0]; // Extracted prefix

                    // Get all .xlsx files in the folder
                    string[] files = Directory.GetFiles(PathCode.LocalPath, "*.xlsx");

                    // List to store full filenames of matching files
                    List<string> matchingFiles = new List<string>();

                    foreach (string file in files)
                    {
                        string fileNameWithoutExt = System.IO.Path.GetFileNameWithoutExtension(file);
                        string[] parts = fileNameWithoutExt.Split('_'); // Split filename into parts

                        //if (parts.Length == 2 && parts[0] == prefix)
                        // Check if the filename follows the pattern "Prefix_YYYYMMDD"
                        if (parts.Length == 2 && parts[0] == prefix && parts[1].All(char.IsDigit))
                        {
                            // Add the full filename to the matchingFiles list
                            matchingFiles.Add(file);
                        }
                    }

                    // If no matching files are found, return an empty DataTable
                    if (matchingFiles.Count == 0)
                    {
                        //Console.WriteLine("No matching files found for: " + prefix);
                        continue;
                    }

                    DataTable SuccessTable = new DataTable();
                    DataTable ErrorTable = new DataTable();

                    bool LoggedIn = false;
                    RestResponse LogInResult = null;
                    //Loop Excel 
                    foreach (string ExcelFile in matchingFiles)
                    {
                        var ExcelFileName = System.IO.Path.GetFileName(ExcelFile);
                        var DataResult = DataAccess.ConvertExcelToDataTable(ExcelFile);
                        int totalItems = FieldSets.Count(); // Total number of columns

                        DateTime createdTime = File.GetCreationTime(ExcelFile);


                        SuccessTable = DataResult.Clone();
                        ErrorTable = DataResult.Clone();

                        foreach (DataRow Result in DataResult.Rows)
                        {

                            Schedule.RunTime = DateTime.Now;
                            _context.SaveChanges();

                           
                            StringBuilder json = new StringBuilder();
                            int currentIndex = 0;
                            json.AppendLine("{"); //Json Start
                            foreach (var fields in FieldSets)
                            {
                                currentIndex++;
                                var fieldValue = "";
                                switch (fields.SourceFieldId)
                                {
                                    case "Query":

                                        string input = fields.ConditionalQuery;
                                        var output = Regex.Matches(input, $"#(.+?)#")
                                                                            .Cast<System.Text.RegularExpressions.Match>()
                                                                            .Select(m => m.Groups[1].Value);

                                        foreach (var columnName in output)
                                        {
                                            //eRROR IF THE U_HBSCode is Not Exist in the SAP.. There is no Row at position 0 
                                            input = QueryAccess.ReplaceQueryParameter(input
                                                , $"#{columnName}#"
                                                , Result[columnName].ToString(), "");
                                        }


                                        var dtStrQry = DataAccess.MySqlSelect(input, constr, out string oMsgQry);
                                        if (!string.IsNullOrEmpty(oMsgQry)) { throw new Exception(oMsgQry); }
                                        //There is no Row at position 0 ; Occured When dtresult CardCode Does Not Exist in SAP
                                        if (dtStrQry != null && dtStrQry.Rows.Count > 0)
                                        {
                                            fieldValue = dtStrQry.Rows[0][0].ToString() ?? "";
                                        }


                                        break;
                                    case "Static Value":
                                        if (fields.DestinationField.Equals("application"))
                                        {
                                            DateTime fromDate;
                                            if (!DateTime.TryParse(Result["from_date"].ToString(), out fromDate))
                                            {
                                                throw new ArgumentException("Invalid from_date");
                                            }

                                            // Parse to_date
                                            DateTime toDate;
                                            if (!DateTime.TryParse(Result["to_date"].ToString(), out toDate))
                                            {
                                                throw new ArgumentException("Invalid to_date");
                                            }

                                            JArray leaveApplicationTable = new JArray();
                                            // Create a list to store the dates
                                            List<DateTime> dateList = new List<DateTime>();

                                            // Loop from from_date to to_date
                                            for (DateTime date = fromDate; date <= toDate; date = date.AddDays(1))
                                            {
                                                var isHoliday = holidaylist.AsEnumerable()
                                                .FirstOrDefault(row => row.Field<DateTime>("holiday_date") == date);

                                                int exclude = 0;

                                                if (isHoliday != null && !string.IsNullOrEmpty(isHoliday.Field<string>("location")))
                                                {
                                                    string query_location = $"SELECT location FROM tabEmployee  WHERE Name IN('{Result["employee"].ToString()}')";
                                                    var location = DataAccess.MySqlSelect(query_location, constr, out string err);
                                                    //There is no Row at position 0 ; Occured When dtresult CardCode Does Not Exist in SAP
                                                    if (location != null && location.Rows.Count > 0)
                                                    {
                                                        var emp_location = location.Rows[0][0]?.ToString().Trim();
                                                        var holiday_location = isHoliday.Field<string>("location")?.Trim();

                                                        if (emp_location == holiday_location)
                                                        {
                                                            exclude = 1;
                                                        }
                                                    }

                                                }

                                                JObject leaveEntry = new JObject
                                                    {
                                                        { "leave_date", date.ToString("yyyy-MM-dd") },
                                                        { "is_excluded", exclude }, // Example value
                                                        { "is_half_day", 0 }  // Example value
                                                    };

                                                leaveApplicationTable.Add(leaveEntry);
                                            }

                                            JObject result = new JObject
                                                {
                                                    { "leave_application_table", leaveApplicationTable }
                                                };

                                            json.Append(result.ToString().TrimStart('{').TrimEnd('}'));
                                            json.Append(",");

                                            continue;

                                        }
                                        else
                                        {
                                            fieldValue = fields.ConditionalQuery;

                                        }


                                        break;

                                    default:

                                        fieldValue = Result[fields.SourceFieldId].ToString() ?? "";

                                        if (fieldValue != null && DateTime.TryParse(fieldValue.ToString(), out DateTime dateValue) && fields.SourceFieldId.ToString() != "employee")
                                        {
                                            fieldValue = dateValue.ToString("yyyy-MM-dd");
                                        }

                                        //if(fields.SourceFieldId.Equals("from_date") || fields.SourceFieldId.Equals("to_date") && string.IsNullOrEmpty(fieldValue))
                                        //{
                                        //    fieldValue = createdTime.ToString("yyyy-MM-dd");    

                                        //}

                                        break;

                                }

                                if (double.TryParse(fields.ToString(), out double numericValue))
                                {
                                    // If it's a valid number, append it without quotes
                                    json.AppendLine($"\"id\": {numericValue}");
                                }
                                else
                                {
                                    // If it's not a number, keep it as a string with quotes
                                    json.AppendLine($@"""{fields.DestinationField.ToString()}"":""{fieldValue}""");
                                }


                                if (currentIndex < totalItems)
                                {
                                    // Add a comma if it's not the last column
                                    json.Append(",");
                                }
                                else
                                {
                                    // No comma for the last column
                                    json.AppendLine();
                                }
                            }

                            json.AppendLine("}"); //Json End


                            string jsonStringFromBuilder = json.ToString();

                            var login = _context.APISetups.Where(x => x.APICode == "PNMappingAPI").FirstOrDefault();
                            if (!LoggedIn)
                            {
                                StringBuilder LoginstringBuilder = new StringBuilder();
                                LoginstringBuilder.Append("{");
                                LoginstringBuilder.Append($@" ""usr"":""{login.APIKey}"", ");
                                LoginstringBuilder.Append($@" ""pwd"":""{login.APISecretKey}"" ");
                                LoginstringBuilder.Append("}");

                                //LoggedIn = await LoginToPeopleNaavee($"{login.APIURL}/method/login",LoginstringBuilder.ToString());
                                LogInResult = await PNLogin(login.APIURL,"api/method/login", LoginstringBuilder.ToString(), LogInResult);

                                if (LogInResult.StatusCode.ToString().ToLower() == "ok")
                                {
                                    LoggedIn = true;
                                }

                            }

                            if (LoggedIn)
                            {
                                dynamic post_return = await PostToPN(PathCode.Endpoint.ToString(), jsonStringFromBuilder, LogInResult);

                                if(post_return.StatusCode == "OK")
                                {
                                    if (!SuccessTable.Columns.Contains("FileName"))
                                    {
                                        SuccessTable.Columns.Add("FileName", typeof(string));
                                    }
                                    //Add The Success
                                    var Success_NewRow = SuccessTable.NewRow(); // Create a new row with the same schema
                                    Success_NewRow.ItemArray = Result.ItemArray.Clone() as object[]; // Copy values
                                    Success_NewRow["FileName"] = ExcelFileName.ToString(); // Add response message

                                    SuccessTable.Rows.Add(Success_NewRow);
                                }
                                else
                                {
                                    //Add The Error
                                    if (!ErrorTable.Columns.Contains("FileName"))
                                    {
                                        ErrorTable.Columns.Add("FileName", typeof(string));
                                    }
                                    if (!ErrorTable.Columns.Contains("Response"))
                                    {
                                        ErrorTable.Columns.Add("Response", typeof(string));
                                    }
                                    var Error_NewRow = ErrorTable.NewRow(); // Create a new row with the same schema
                                    Error_NewRow.ItemArray = Result.ItemArray.Clone() as object[]; // Copy values
                                    Error_NewRow["FileName"] = ExcelFileName; // Add response message
                                    Error_NewRow["Response"] = post_return.Description ?? "Error"; // Add response message
                                    ErrorTable.Rows.Add(Error_NewRow);
                                }

                            }


                        }//End of For Loop Data Reulst

                        //Transfer File to The Backup Folder
                        TransferFile(PathCode.LocalPath, ExcelFile);

                    }//End for Loop ExcelFile

                    //This should be the make of Success and Error Excel Sheet
                    if(SuccessTable!=null && SuccessTable.Rows.Count > 0)
                    {
                        string doneFolder = Path.Combine(PathCode.LocalPath, "Done");
                        DataAccess.SaveDataTableToExcel(SuccessTable, doneFolder,1);
                    }

                    if (ErrorTable != null && ErrorTable.Rows.Count > 0)
                    {
                        string errorFolder = Path.Combine(PathCode.LocalPath, "Error");
                        DataAccess.SaveDataTableToExcel(ErrorTable, errorFolder,0);
                    }

                }//End for Loop MapId Process



                return "success";
            }
            catch (Exception ex)
            {
                _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                {
                    Task = "Upload Error",
                    CreateDate = DateTime.Now,
                    ApiUrl = $@"",
                    Json = "",
                    ErrorMsg = $"{ex.Message}",
                
                });
                _context.SaveChanges();
                throw;
            }

        }



        public async Task<string> Update_Employee_Status()
        {
            try
            {
                var syncSet = _context.Syncs.Where(sel => sel.Code.Contains("PN Sync")).FirstOrDefault();
                var constr = DataAccess.GetMySqlConn(syncSet.IpAddress, syncSet.ServerPort.ToString(), syncSet.DbName, syncSet.DbUser, syncSet.DbPass);


                int Success = 0;
                int Fail = 0;
                //Query to Get the query in the report
                //string get_Today_List = $"SELECT * FROM `tabSP Register` WHERE effectivity_date <= '{DateTime.Now.ToString("yyyy-MM-dd")}' AND (posted = 0 OR posted IS NULL)";
                string get_Today_List = @"SELECT * 
                                        FROM `tabSP Register` 
                                        WHERE CAST(effectivity_date AS DATE) <= CURDATE()
                                          AND (posted = 0 OR posted IS NULL)";
                var ResultTable = DataAccess.MySqlSelect(get_Today_List, constr, out string _oMsgQry);
                if (!string.IsNullOrEmpty(_oMsgQry)) throw new Exception("MySql : Error on ResultTable");

                bool LoggedIn = false;
                RestResponse LogInResult = null;
                if (ResultTable != null && ResultTable.Rows.Count > 0)
                {
                    foreach(DataRow res in ResultTable.Rows)
                    {
                        string employeeID = res["employee"].ToString();
                        string SP_file_name = res["sp_file_name"].ToString();
                        var login = _context.APISetups.Where(x => x.APICode == "PNMappingAPI").FirstOrDefault();
                        if (!LoggedIn)
                        {
                            StringBuilder LoginstringBuilder = new StringBuilder();
                            LoginstringBuilder.Append("{");
                            LoginstringBuilder.Append($@" ""usr"":""{login.APIKey}"", ");
                            LoginstringBuilder.Append($@" ""pwd"":""{login.APISecretKey}"" ");
                            LoginstringBuilder.Append("}");

                            //LoggedIn = await LoginToPeopleNaavee($"{login.APIURL}/method/login",LoginstringBuilder.ToString());
                            LogInResult = await PNLogin(login.APIURL, "api/method/login", LoginstringBuilder.ToString(), LogInResult);

                            if (LogInResult.StatusCode.ToString().ToLower() == "ok")
                            {
                                LoggedIn = true;
                            }
                            else
                            {
                                string errorMsg = LogInResult?.ErrorMessage?.ToString()?.ToLower() ?? string.Empty;
                                _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                                {
                                    Task = "Log in",
                                    CreateDate = DateTime.Now,
                                    Json = LoginstringBuilder.ToString(),
                                    ApiUrl = $@"{login.APIURL}api/method/login",
                                    ErrorMsg = errorMsg,

                                });
                                _context.SaveChanges();
                                Fail++;

                            }

                        }


                        List<string> responses = new List<string>();
                        if (LoggedIn)
                        {
                            var EmployeeDate = new
                            {
                                is_active = 0,
                                employment_status = "Resigned"
                            };

                            string Serialized_Json = JsonConvert.SerializeObject(EmployeeDate);
                            var response_employee = await PostToPNJArray($"api/resource/Employee/{employeeID}", Serialized_Json, LogInResult,false,true);

                           

                            if (response_employee.StatusCode == "OK")
                            {
                                _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                                {
                                    Task = "Employee Update Success",
                                    CreateDate = DateTime.Now,
                                    ApiUrl = $"api/resource/Employee/{employeeID}",
                                    Json = Serialized_Json.ToString(),
                                    ErrorMsg = $"Content: {response_employee.Content}, Status Code: {response_employee.StatusCode}, Description: {response_employee.Description}"

                                });
                                _context.SaveChanges();

                                string GetQuery_Dictionary = $"SELECT dictionary FROM `tabHorizon Files` WHERE NAME = '{SP_file_name}'";

                                var GetDictionary = DataAccess.MySqlSelect(GetQuery_Dictionary, constr, out string _oMsgQry2);
                                if (!string.IsNullOrEmpty(_oMsgQry2)) throw new Exception("MySql : Error on GetDictionary");

                                string UpdateJson = UpdateEmployeeStatus(GetDictionary.Rows[0]["dictionary"].ToString(), employeeID);

                                if (!string.IsNullOrEmpty(UpdateJson))
                                {
                                    var dictionary = new
                                    {
                                        dictionary = UpdateJson
                                    };

                                    string Serialized_dictionary = JsonConvert.SerializeObject(dictionary);

                                    var response_horizon_dictionary = await PostToPNJArray($"api/resource/Horizon Files/{SP_file_name}", Serialized_dictionary, LogInResult, false,false);

                                    if (response_horizon_dictionary.StatusCode == "OK")
                                    {
                                        string getSPregister_Query = $"SELECT NAME FROM `tabSP Register` WHERE employee = '{employeeID}' AND (posted = 0 OR posted IS NULL)";
                                        var GetSPName = DataAccess.MySqlSelect(getSPregister_Query, constr, out string _oMsgQry3);
                                        if (!string.IsNullOrEmpty(_oMsgQry3)) throw new Exception("MySql : Error on GetSPName");
                                        string SP_Register_Name = GetSPName.Rows[0]["name"].ToString();
                                        var is_posted = new
                                        {
                                            posted = "1"
                                        };
                                        string Serialized_is_posted = JsonConvert.SerializeObject(is_posted);

                                        var response_SP_Register = await PostToPNJArray($"api/resource/SP Register/{SP_Register_Name}", Serialized_is_posted, LogInResult, false, true);

                                        if(response_SP_Register.StatusCode != "OK")
                                        {
                                            _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                                            {
                                                Task = "SP Register Update Error",
                                                CreateDate = DateTime.Now,
                                                ApiUrl = $"api/resource/SP Register/{SP_Register_Name}",
                                                Json = Serialized_is_posted.ToString(),
                                                ErrorMsg = $"Content: {response_SP_Register.Content}, Status Code: {response_SP_Register.StatusCode}, Description: {response_SP_Register.Description}"

                                            });
                                            _context.SaveChanges();

                                            Fail++;
                                        }
                                        else
                                        {
                                            Success++;
                                        }
                                    }
                                    else
                                    {
                                        _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                                        {
                                            Task = "Horizon Files Dictionary Update Error",
                                            CreateDate = DateTime.Now,
                                            ApiUrl = $"api/resource/Horizon Files/{SP_file_name}",
                                            Json = Serialized_dictionary.ToString(),
                                            ErrorMsg = $"Content: {response_horizon_dictionary.Content}, Status Code: {response_horizon_dictionary.StatusCode}, Description: {response_horizon_dictionary.Description}"

                                        });
                                        _context.SaveChanges();
                                        Fail++;
                                    }

                                }
                            }
                            else
                            {
                                Fail++;
                                _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                                {
                                    Task = "Employee Update Error",
                                    CreateDate = DateTime.Now,
                                    ApiUrl = $"api/resource/Employee/{employeeID}",
                                    Json = Serialized_Json.ToString(),
                                    ErrorMsg = $"Content: {response_employee.Content}, Status Code: {response_employee.StatusCode}, Description: {response_employee.Description}"

                                });
                                _context.SaveChanges();
                            }
                            //_context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                            //{
                            //    Task = "SP Register Logs",
                            //    CreateDate = DateTime.Now,
                            //    ApiUrl = $@"api/resource/SP Register",
                            //    ErrorMsg = responses.ToString(),

                            //});
                            //_context.SaveChanges();
                            //return responses.ToString();
                        }

                    }



                }

                return $"Update Status [Success : {Success} | Failed : {Fail}] ";
            }
            catch (Exception ex)
            {
                _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                {
                    Task = "UpdateSPDictStatus Error",
                    CreateDate = DateTime.Now,
                    ApiUrl = $@"",
                    Json = "",
                    ErrorMsg = $"{ex.Message}",

                });
                _context.SaveChanges();
                throw;
            }
        }
        public string UpdateEmployeeStatus(string jsonString, string EmployeeId)
        {
            // Parse the input JSON string into a JArray
            JArray employeesArray = JArray.Parse(jsonString);
            string updatedJsonString = null;
            // Find the employee by employee_id
            var employee = employeesArray.FirstOrDefault(e => e["employee_id"].ToString() == EmployeeId);

            if (employee != null)
            {
                // Update the "is_active" status of the employee
                employee["is_active"] = "0";

                updatedJsonString = employeesArray.ToString()
                                           .Replace("\"", "'")  // Replace double quotes with single quotes
                                           .Replace(" ", "")    // Remove spaces
                                           .Replace("\n", "")  // Remove newline characters
                                           .Replace("\r", "");
            }
            return updatedJsonString;
        }

        public async Task<(bool isSuccess,string _return_message)> Save_Employee_Status()
        {
            bool is_Success = true;
            var errorCode = "";
            int GetToList = 0;
            try
            {
                var syncSet = _context.Syncs.Where(sel => sel.Code.Contains("PN Sync")).FirstOrDefault();
                var constr = DataAccess.GetMySqlConn(syncSet.IpAddress, syncSet.ServerPort.ToString(), syncSet.DbName, syncSet.DbUser, syncSet.DbPass);

               
                //Query to Get the query in the report
                string getQuery_tabReport = "SELECT query FROM `tabReport` WHERE NAME  =  'SP Effectivity Report'";
               
                int Success = 0;
                int Fail = 0;
                var GetHorizonFiles_query = DataAccess.MySqlSelect(getQuery_tabReport, constr, out string _oMsgQry);
              

                if (!string.IsNullOrEmpty(_oMsgQry)) throw new Exception($"MySql : Error on GetHorizonFiles_query : {_oMsgQry}");
                if (GetHorizonFiles_query != null && GetHorizonFiles_query.Rows.Count > 0)
                {

                    string Query_Horizon_table = GetHorizonFiles_query.Rows[0]["query"].ToString();

                    var GetHorizon_List = DataAccess.MySqlSelect(Query_Horizon_table, constr, out string _oMsgQry_2);
                    if (!string.IsNullOrEmpty(_oMsgQry_2)) throw new Exception($"MySql : Error on GetHorizon_List - {_oMsgQry_2}");

                    string GetSaveEmployee_Query = "SELECT sp_file_name,employee FROM `tabSP Register`";
                    var GetSaveEmployee = DataAccess.MySqlSelect(GetSaveEmployee_Query, constr, out string _oMsgQry_3);
                    if (!string.IsNullOrEmpty(_oMsgQry_3)) throw new Exception("MySql : Error on GetSaveEmployee");

                 

                    List<dynamic> employeeDataList = new List<dynamic>();
                    foreach (DataRow SPList in GetHorizon_List.Rows)
                    {
                       
                        var dictionaryColumn = SPList["dictionary"];
                        var SP_Column = SPList["name"].ToString();

                        //if (!SP_Column.ToString().Equals("SP_20251018_230249_0"))
                        //{
                        //    continue;
                        //}
                        string jsonString = JsonConvert.SerializeObject(dictionaryColumn);
                     

                        if (jsonString.StartsWith("\"") && jsonString.EndsWith("\""))
                        {
                            jsonString = jsonString.Substring(1, jsonString.Length - 2);  // Remove first and last quotes
                        }
                        errorCode = $" {jsonString} - 7.4 ";

                        var jsonArray = JArray.Parse(jsonString);

                        errorCode = $" {jsonArray} - 7.5 ";



                        foreach (var employee in jsonArray)
                        {

                           
                            string Employee_Id = employee["employee_id"]?.ToString();

                            //if (!Employee_Id.Equals("17-0241"))
                            //{
                            //    continue;
                            //}
                         
                            string Employee_Name = employee["full_name"]?.ToString();

                            //GetSaveEmployee this is a DataTable check if SP Column and employeew ID which has a record in the data table
                            bool Proceed = CheckSPColumnAndEmployee(SP_Column, Employee_Id, GetSaveEmployee);
                        
                            if (Proceed) continue;
                        

                            string isActive = employee["is_active"]?.ToString();
                          
                            string Effectivity_Date = string.IsNullOrEmpty(employee["date_retired"]?.ToString()) ? employee["date_resigned"]?.ToString() : employee["date_retired"]?.ToString();
                           
                            if (isActive.Equals("1") && DateTime.TryParse(Effectivity_Date, out DateTime effectivityDateTime))
                            {
                               // DateTime startDate = new DateTime(2025, 9, 15);
                                // Step 2: Compare the parsed effectivity date with the current date
                                if (Effectivity_Date !=null)
                                //if (effectivityDateTime >= DateTime.Today)
                                {
                                    var EmployeeObject = new
                                    {
                                        sp_file_name = SP_Column,
                                        employee = Employee_Id,
                                        employee_name = Employee_Name,
                                        effectivity_date = effectivityDateTime.ToString("yyyy-MM-dd")
                                    };
                                    employeeDataList.Add(EmployeeObject);
                                }

                            }

                        }

                      




                    }
                   

                    if (employeeDataList.Count > 0)
                    {
                        bool LoggedIn = false;
                        RestResponse LogInResult = null;


                        var login = _context.APISetups.Where(x => x.APICode == "PNMappingAPI").FirstOrDefault();
                        if (!LoggedIn)
                        {
                            StringBuilder LoginstringBuilder = new StringBuilder();
                            LoginstringBuilder.Append("{");
                            LoginstringBuilder.Append($@" ""usr"":""{login.APIKey}"", ");
                            LoginstringBuilder.Append($@" ""pwd"":""{login.APISecretKey}"" ");
                            LoginstringBuilder.Append("}");

                            //LoggedIn = await LoginToPeopleNaavee($"{login.APIURL}/method/login",LoginstringBuilder.ToString());
                            LogInResult = await PNLogin(login.APIURL,"api/method/login", LoginstringBuilder.ToString(), LogInResult);
                           

                            //errorCode = 8;
                            if (LogInResult.StatusCode.ToString().ToLower() == "ok")
                            {
                             
                                LoggedIn = true;
                            }
                            else
                            {
                                string errorMsg = LogInResult?.ErrorMessage?.ToString()?.ToLower() ?? string.Empty;
                                _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                                {
                                    Task = "Log in",
                                    CreateDate = DateTime.Now,
                                    Json = LoginstringBuilder.ToString(),
                                    ApiUrl = $@"{login.APIURL}api/method/login",
                                    ErrorMsg = errorMsg,

                                });
                                _context.SaveChanges();
                                Fail++;
                            }

                        }
                     

                        //Post TO PN
                        List<string> responses = new List<string>();
                        if (LoggedIn)
                        {
                            

                            foreach (var employeeData in employeeDataList)
                            {
                                string Serialized_Json = JsonConvert.SerializeObject(employeeData);
                               
                                var response = await PostToPNJArray("api/resource/SP Register", Serialized_Json, LogInResult, true, true);
                                //errorCode = 9;
                                if (response.StatusCode == "OK")
                                {
                                    Success++;
                                }
                                else
                                {
                                    Fail++;
                                    _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                                    {
                                        Task = "SP Register",
                                        CreateDate = DateTime.Now,
                                        Json = Serialized_Json,
                                        ApiUrl = $@"api/resource/SP Register",
                                        ErrorMsg = response.ToString(),

                                    });
                                    _context.SaveChanges();
                                }
                                    responses.Add(response.ToString());

                            }

                        }

                    }
                    //errorCode = 10;
                }
                    //Logged In
                    

                return (is_Success,$"Save on DB [Success : {Success} | Failed : {Fail}]");
            }
            catch (Exception ex)
            {
                _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                {
                    Task = "Save on Employee Error",
                    CreateDate = DateTime.Now,
                    ApiUrl = $@"",
                    Json = $"",
                    ErrorMsg = $"{ex.Message}",

                });
                _context.SaveChanges();
                throw;
            }
        }
        public bool CheckSPColumnAndEmployee(string SP_Column, string Employee_Id, DataTable GetSaveEmployee)
        {
            try
            {
                if (GetSaveEmployee == null)
                {
                    //Console.WriteLine("Error: GetSaveEmployee DataTable is null.");
                    return false;  // Exit the method if the DataTable is null
                }
                // Step 1: Check if SP_Column and Employee_Id are valid (non-empty)
                if (!string.IsNullOrEmpty(SP_Column) && !string.IsNullOrEmpty(Employee_Id))
                {
                    // Step 2: Use DataTable.Select() to find rows that match both SP_Column and Employee_Id
                    string filter = $"sp_file_name = '{SP_Column}' AND employee = '{Employee_Id}'";
                    DataRow[] foundRows = GetSaveEmployee.Select(filter);

                    // Step 3: Return true if any rows are found, otherwise false
                    return foundRows.Length > 0;
                }
                else
                {
                    // Return false if either the SP_Column or Employee_Id is invalid
                    return false;
                }
            }
            catch (Exception ex)
            {
                // Handle any exceptions and return false in case of an error
                //Console.WriteLine("Error: " + ex.Message);
                return false;
            }
        }

        public async Task<JObject> GetModule(string endpoint)
        {
            try
            {
                bool LoggedIn = false;
                RestResponse LogInResult = null;

                var login = _context.APISetups.Where(x => x.APICode == "PNMappingAPI").FirstOrDefault();
                if (!LoggedIn)
                {
                    StringBuilder LoginstringBuilder = new StringBuilder();
                    LoginstringBuilder.Append("{");
                    LoginstringBuilder.Append($@" ""usr"":""{login.APIKey}"", ");
                    LoginstringBuilder.Append($@" ""pwd"":""{login.APISecretKey}"" ");
                    LoginstringBuilder.Append("}");

                    LogInResult = await PNLogin(login.APIURL,"api/method/login", LoginstringBuilder.ToString(), LogInResult);

                    if (LogInResult.StatusCode.ToString().ToLower() == "ok")
                    {
                        LoggedIn = true;
                    }
                }

                if (LoggedIn)
                {
                    // Get the result from the endpoint
                    var result = await GetFromPN(endpoint, LogInResult);

                    // Log the raw response to check for any issues
                    Console.WriteLine("Raw Response: " + result.ToString());

                    // Clean the response to replace '=' with ':' for proper JSON format
                    string content = result.ToString();

                    // Replace problematic parts in the response string
                    var cleanedResponse = content
                        .Replace("Content =", "\"Content\":")
                        .Replace("StatusCode =", "\"StatusCode\":")
                        .Replace("Description =", "\"Description\":")
                        .Replace("Message =", "\"Message\":")
                        .Replace("OK", "\"OK\"")  // Ensure "OK" is treated as a string
                        .Replace("=", ":");  // Replace remaining '=' signs with ':'

                    cleanedResponse = cleanedResponse.Replace("\"Message\":", "\"Message\": null");
                    // Now, attempt to parse the cleaned response
                    var jsonResponse = JObject.Parse(cleanedResponse);

                    // Return the parsed JSON object
                    return jsonResponse;
                }

                return new JObject();  // Return an empty JObject if not logged in
            }
            catch (Exception ex)
            {
                // Handle or log the exception here if needed
                throw new Exception("Error in GetModule: " + ex.Message);
            }
        }





        public static void TransferFile(string LocalPath, string sourceFilePath)
        {
            try
            {
                // Check if the source file exists
                if (File.Exists(sourceFilePath))
                {

                    var BackUpPath = $"{LocalPath}\\Backup";
                    // Ensure the backup folder exists

                    if (!Directory.Exists(BackUpPath))
                    {
                        Directory.CreateDirectory(BackUpPath);

                    }

                    // Define the backup file path
                    string backupFilePath = Path.Combine(BackUpPath, Path.GetFileName(sourceFilePath));

                    if (File.Exists(backupFilePath))
                    {
                        // If file exists, delete it to overwrite
                        File.Delete(backupFilePath);
                    }

                    // Copy the file to the backup folder
                    File.Move(sourceFilePath, backupFilePath);  // 'true' will overwrite if the file exists

                    Console.WriteLine($"File successfully backed up to: {backupFilePath}");
                }
                else
                {
                    Console.WriteLine("Source file does not exist.");
                }
            }
            catch (Exception ex)
            {
                throw;
            }
        }

        public async Task<RestResponse> PNLogin(string server_url, string endpoint, string jsonBuilder, RestResponse LogInResult)
        {
            // Build the JSON string using StringBuilder


            //var server_rul = "https://osi-test.in:30044";
            //var server_rul = "https://amcemployee.alaskamilk.com.ph";
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;

           
                ServicePointManager.ServerCertificateValidationCallback =
                delegate (object sender, X509Certificate cert, X509Chain chain, SslPolicyErrors sslPolicyErrors)
                {
                    return true;
                };


            // Initialize the RestClient using the server URL from your configuration
            restClient = new RestClient(server_url);

            // Create a RestRequest for the login API method
            restRequest = new RestRequest($"{endpoint}", Method.POST);
            restRequest.AddHeader("Accept", "application/json");
            restRequest.AddHeader("Content-Type", "application/json");

            // Add the login details as the request body
            restRequest.AddParameter("application/json", jsonBuilder.ToString(), ParameterType.RequestBody);

            // Execute the request and return the response
            var response = (RestResponse)restClient.Execute(restRequest);

            return response;
        }

        public async Task<object> PostToPN(string endpoint, string jsonBody, RestResponse rest)
        {
            try
            {
                var jsonObject = JObject.Parse(jsonBody);

                if (jsonObject["credits"] != null && double.TryParse(jsonObject["credits"].ToString(), out double credits))
                {
                    jsonObject["credits"] = credits; // Update the value to an integer
                }

                if (jsonObject["docstatus"] != null && int.TryParse(jsonObject["docstatus"].ToString(), out int docstatus))
                {
                    jsonObject["docstatus"] = docstatus; // Update the value to an integer
                }


                var test_object = jsonObject.ToString();

                //string[] uploadlogs = new string[] { };
                restRequest = new RestRequest(endpoint, Method.POST);


                restRequest.AddHeader("Accept", "application/json");
                restRequest.AddHeader("Content-Type", "application/json");
                restRequest.AddParameter("application/json", jsonObject.ToString(), ParameterType.RequestBody);

                foreach (var x in rest.Cookies)
                {
                    restRequest.AddCookie(x.Name, x.Value);
                }

                var response = restClient.Execute(restRequest);

                var uploadlogs = new
                {
                    Content = response.Content,
                    StatusCode = response.StatusCode.ToString(),
                    Description = response.StatusDescription,
                    Message = response.ErrorMessage
                };


                //if (response.StatusCode.ToString().ToLower() == "ok" || response.StatusCode.ToString().ToLower() == "conflict")
                //{
                //    return "ok";
                //}
                //else
                //{
                //    return response.StatusCode.ToString();
                //}

                return uploadlogs;
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }

           
        }
   
        public async Task<dynamic> PostToPNJArray(string endpoint, string jsonBody, RestResponse rest,bool method,bool ReplaceBracket)
        {
            try
            {
                // Parse the JSON string into a JArray
                JObject jsonObject = JObject.Parse(jsonBody);


                string jsonObjectString = jsonObject.ToString();
                if (ReplaceBracket)
                {
                    jsonObjectString = jsonObjectString.Replace("[", "").Replace("]", "");
                }
                
                var restRequest = new RestRequest(endpoint, method == true ? Method.POST : Method.PUT);

                // Add headers for Accept and Content-Type
                restRequest.AddHeader("Accept", "application/json");
                restRequest.AddHeader("Content-Type", "application/json");

                // Add the JSON body to the request
                restRequest.AddParameter("application/json", jsonObjectString, ParameterType.RequestBody);

                // Add cookies from the RestResponse object, if any
                foreach (var x in rest.Cookies)
                {
                    restRequest.AddCookie(x.Name, x.Value);
                }

                // Execute the request and get the response
                var response = restClient.Execute(restRequest);

                // Prepare the response object for logging
                var uploadlogs = new
                {
                    Content = response.Content,
                    StatusCode = response.StatusCode.ToString(),
                    Description = response.StatusDescription,
                    Message = response.ErrorMessage
                };

                return uploadlogs;
                // Return the response objectreturn uploadlogs;
            }
            catch (Exception ex)
            {
                // Return exception message if there's an error
                return ex.ToString();
            }
        }
        public async Task<object> GetFromPN(string endpoint, RestResponse rest)
        {
            try
            {
                // Prepare the request
                var restRequest = new RestRequest(endpoint, Method.GET);

                // Add headers (you can modify or add more headers if needed)
                restRequest.AddHeader("Accept", "application/json");

                // Add cookies if needed
                foreach (var x in rest.Cookies)
                {
                    restRequest.AddCookie(x.Name, x.Value);
                }

                // Execute the request
                var response = restClient.Execute(restRequest);

                // Prepare response details to return
                var responseDetails = new
                {
                    Content = response.Content,
                    StatusCode = response.StatusCode.ToString(),
                    Description = response.StatusDescription,
                    Message = response.ErrorMessage
                };

                // Return the response details
                return response.Content;
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }


        public string[] HeidiGetColumn(string TableName)
        {
            var syncSet = _context.Syncs.Where(sel => sel.Code.Contains("PN Sync")).FirstOrDefault();
            var constr = DataAccess.GetMySqlConn(syncSet.IpAddress, syncSet.ServerPort.ToString(), syncSet.DbName, syncSet.DbUser, syncSet.DbPass);
            string getAllColumns = $"SHOW COLUMNS FROM `{TableName}`";
            var ColumnList = DataAccess.MySqlSelect(getAllColumns, constr, out string _oMsgQry);

            if (!string.IsNullOrEmpty(_oMsgQry))
            {
                throw new Exception(_oMsgQry);
            }

            // If no data is returned, return an empty array.
            if (ColumnList == null || ColumnList.Rows.Count == 0)
            {
                return new string[0];
            }

            string[] columnNames = ColumnList.AsEnumerable()
                                   .Select(row => row["Field"].ToString())
                                   .ToArray();
            return columnNames;
        }


    }
}


