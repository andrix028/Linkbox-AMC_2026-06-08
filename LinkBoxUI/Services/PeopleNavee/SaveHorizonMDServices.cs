
using DataAccessLayer.Class;
using LinkBoxUI.Context;
using LinkBoxUI.Helpers;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using NPOI.SS.Formula.Functions;
using RestSharp;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace LinkBoxUI.Services.PeopleNavee
{
    public class SaveHorizonMDServices
    {
        private RestClient restClient;
        private RestRequest restRequest;
        private readonly LinkboxDb _context = new LinkboxDb();
        private PeopleNaveeHelper _pnHelper = new PeopleNaveeHelper();
        public async Task<(bool isSuccess, string _return_message)> Save_Employee()
        {
            bool is_Success = true;
            var errorCode = "";
           // int GetToList = 0;
            try
            {
                var syncSet = _context.Syncs.Where(sel => sel.Code.Contains("PN Sync")).FirstOrDefault();
                var constr = DataAccess.GetMySqlConn(syncSet.IpAddress, syncSet.ServerPort.ToString(), syncSet.DbName, syncSet.DbUser, syncSet.DbPass);


                //Query to Get the query in the report
                string getQuery_tabReport = "SELECT query FROM `tabReport` WHERE NAME  =  'MD Effectivity Report'";

                int Success = 0;
                int Fail = 0;
                var GetHorizonFiles_query = DataAccess.MySqlSelect(getQuery_tabReport, constr, out string _oMsgQry);


                if (!string.IsNullOrEmpty(_oMsgQry)) throw new Exception("MySql : Error on GetHorizonFiles_query");
                if (GetHorizonFiles_query != null && GetHorizonFiles_query.Rows.Count > 0)
                {

                    string Query_Horizon_table = GetHorizonFiles_query.Rows[0]["query"].ToString();

                    var GetHorizon_List = DataAccess.MySqlSelect(Query_Horizon_table, constr, out string _oMsgQry_2);
                    if (!string.IsNullOrEmpty(_oMsgQry_2)) throw new Exception("MySql : Error on GetHorizon_List");

                    string GetSaveEmployee_Query = "SELECT md_file_name,employee,type FROM `tabMD Register`";
                    var GetSaveEmployee = DataAccess.MySqlSelect(GetSaveEmployee_Query, constr, out string _oMsgQry_3);
                    if (!string.IsNullOrEmpty(_oMsgQry_3)) throw new Exception("MySql : Error on GetSaveEmployee");

                    List<dynamic> employeeDataList = new List<dynamic>();
                    foreach (DataRow SPList in GetHorizon_List.Rows)
                    {

                        var dictionaryColumn = SPList["dictionary"];
                        var MDFilename = SPList["name"].ToString();
                        string jsonString = JsonConvert.SerializeObject(dictionaryColumn);


                        if (jsonString.StartsWith("\"") && jsonString.EndsWith("\""))
                        {
                            jsonString = jsonString.Substring(1, jsonString.Length - 2);  // Remove first and last quotes
                        }
                        
                        var jsonArray = JArray.Parse(jsonString);

                        Dictionary<string, Dictionary<string, string>> codeDate = new Dictionary<string, Dictionary<string, string>>();
                        foreach (var employee in jsonArray)
                        {
                            codeDate.Clear();

                            string rate_date = string.IsNullOrEmpty(employee["rate_effectivity"].ToString()) ? "" : employee["rate_effectivity"].ToString();
                            string cost_date = string.IsNullOrEmpty(employee["cost_center_changed_date"].ToString()) ? "" : employee["cost_center_changed_date"].ToString();
                            string hay_date = string.IsNullOrEmpty(employee["hay_grade_effectivity"].ToString()) ? "" : employee["hay_grade_effectivity"].ToString();
                            string pos_date = string.IsNullOrEmpty(employee["effectivity_date"].ToString()) ? "" : employee["effectivity_date"].ToString();

                            if (string.IsNullOrEmpty(rate_date) && string.IsNullOrEmpty(cost_date) && string.IsNullOrEmpty(hay_date) && string.IsNullOrEmpty(pos_date))
                                continue;


                            if (!string.IsNullOrEmpty(rate_date))
                            {
                                if (!codeDate.ContainsKey("rate"))
                                {
                                    // If the key doesn't exist, initialize a new list for it
                                    var rate = new Dictionary<string, string>
                                        {
                                            { "rate", employee["rate"].ToString()},
                                            //{ "rate_effectivity", rate_date },
                                            { "Effectivity_Date",rate_date}
                                        };
                                    codeDate["rate"] = rate;
                                }
                               
                            }
                            if (!string.IsNullOrEmpty(pos_date))
                            {
                                if (!codeDate.ContainsKey("position_title"))
                                {
                                    // If the key doesn't exist, initialize a new list for it
                                    var position = new Dictionary<string, string>
                                        {
                                            { "position_title", employee["position_title"].ToString()},
                                            //{ "rate_effectivity", rate_date },
                                            { "Effectivity_Date",pos_date}
                                        };
                                    codeDate["position_title"] = position;

                                    if (!string.IsNullOrEmpty(employee["department"]?.ToString()))
                                    {
                                        var departmentValue = employee["department"].ToString();

                                        var department = new Dictionary<string, string>
                                        {
                                            { "department", $"{departmentValue} - AMC" },   // append AMC
                                            // { "rate_effectivity", rate_date },
                                            { "Effectivity_Date", pos_date }
                                        };

                                        codeDate["department"] = department;
                                    }

                                    if (!string.IsNullOrEmpty(employee["organization_unit"].ToString()))
                                    {
                                        var organization = new Dictionary<string, string>
                                        {
                                            { "organization_unit", employee["organization_unit"].ToString()},
                                            //{ "rate_effectivity", rate_date },
                                            { "Effectivity_Date",pos_date}
                                        };
                                        codeDate["organization_unit"] = organization;
                                    }

                                }

                            }
                            if (!string.IsNullOrEmpty(rate_date))
                            {
                                if (!codeDate.ContainsKey("cost_center"))
                                {
                                    // If the key doesn't exist, initialize a new list for it
                                    var const_center = new Dictionary<string, string>
                                        {
                                            { "cost_center", employee["alternative_cost_center_id"].ToString()},
                                            //{ "cost_center_changed_date",cost_date},
                                            //{ "cost_center",employee["cost_center"].ToString() +" - AMC" },
                                            { "Effectivity_Date",cost_date}
                                        };
                                    codeDate["cost_center"] = const_center;
                                }
                            }
                            if (!string.IsNullOrEmpty(hay_date))
                            {
                                if (!codeDate.ContainsKey("hay_grade"))
                                {
                                    // If the key doesn't exist, initialize a new list for it
                                    var hay_grade = new Dictionary<string, string>
                                        {
                                            { "hay_grade", employee["hay_grade"].ToString()},
                                            //{ "hay_grade_effectivity",hay_date},
                                            { "Effectivity_Date",hay_date}

                                        };
                                    codeDate["hay_grade"] = hay_grade;
                                }
                            }

                            //rate-cost_center-hay_grade
                            foreach (var entries in codeDate)
                            {
                                string Employee_Id = employee["employee_id"]?.ToString();
                                //if (Employee_Id != "23-0075") continue;
                                string Employee_Name = employee["full_name"]?.ToString();

                                //GetSaveEmployee this is a DataTable check if SP Column and employeew ID which has a record in the data table
                                bool Proceed = validate_database(MDFilename, Employee_Id, entries.Key, GetSaveEmployee);

                                if (Proceed) continue;

                                string effectivityDateString = entries.Value["Effectivity_Date"];
                                if (DateTime.TryParse(effectivityDateString, out DateTime effectivityDateTime))
                                {
                                    DateTime startDate = new DateTime(2025,11, 05);
                                    //// Step 2: Compare the parsed effectivity date with the current date
                                    if (effectivityDateTime >= startDate)
                                    { //if (effectivityDateTime >= DateTime.Today)

                                        var EmployeeObject = new
                                    {
                                        md_file_name = MDFilename,
                                        employee = Employee_Id,
                                        employee_name = Employee_Name,
                                        type = entries.Key,
                                        value = entries.Value[entries.Key],
                                        effective_date = effectivityDateTime.ToString("yyyy-MM-dd")
                                        };
                                        employeeDataList.Add(EmployeeObject);
                                     }

                                }
                            }//end of foreach
                           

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
                            LogInResult = await _pnHelper.PNLogin(login.APIURL, "api/method/login", LoginstringBuilder.ToString(), LogInResult);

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

                                var response = await _pnHelper.PostToPNJArray("api/resource/MD Register", Serialized_Json, LogInResult, true, true);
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
                                        Task = "MD Register",
                                        CreateDate = DateTime.Now,
                                        Json = Serialized_Json,
                                        ApiUrl = $@"api/resource/MD Register",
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


                return (is_Success, $"Save on DB [Success : {Success} | Failed : {Fail}]");
            }
            catch (Exception ex)
            {
                _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                {
                    Task = "MD Save on Employee Error",
                    CreateDate = DateTime.Now,
                    ApiUrl = $@"",
                    Json = $"",
                    ErrorMsg = $"{ex.Message}",

                });
                _context.SaveChanges();
                throw;
            }
        }
       
        public bool validate_database(string SP_Column, string Employee_Id,string type, DataTable GetSaveEmployee)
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
                    string filter = $"md_file_name = '{SP_Column}' AND employee = '{Employee_Id}' AND type = '{type}'";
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
        public async Task<string> UpdateEmployee()
        {
            int ErrorLine = 0;

            try
            {
                var syncSet = _context.Syncs.Where(sel => sel.Code.Contains("PN Sync")).FirstOrDefault();
                var constr = DataAccess.GetMySqlConn(syncSet.IpAddress, syncSet.ServerPort.ToString(), syncSet.DbName, syncSet.DbUser, syncSet.DbPass);

                int Success = 0;
                int Fail = 0;
                //Query to Get the query in the report
                //string get_Today_List = $"SELECT * FROM `tabSP Register` WHERE effectivity_date <= '{DateTime.Now.ToString("yyyy-MM-dd")}' AND (posted = 0 OR posted IS NULL)";
                string get_Today_List = @"SELECT * 
                                        FROM `tabMD Register` 
                                        WHERE CAST(effective_date AS DATE) <= CURDATE()
                                          AND (posted = 0 OR posted IS NULL)

                                       ##AND TYPE IN ('position_title','department','organization_unit')
                                       ##AND creation > '20260401'
                                                                            ";
                var ResultTable = DataAccess.MySqlSelect(get_Today_List, constr, out string _oMsgQry);
                if (!string.IsNullOrEmpty(_oMsgQry)) throw new Exception("MySql : Error on ResultTable");
                ErrorLine = 1;
                bool LoggedIn = false;
                RestResponse LogInResult = null;
                if (ResultTable != null && ResultTable.Rows.Count > 0)
                {
                    foreach (DataRow res in ResultTable.Rows)
                    {
                        string employeeID = res["employee"].ToString();
                        string SP_file_name = res["md_file_name"].ToString();

                        string type = res["type"].ToString();
                        string value = res["value"].ToString();
                        var login = _context.APISetups.Where(x => x.APICode == "PNMappingAPI").FirstOrDefault();
                        ErrorLine = 2;
                        if (!LoggedIn)
                        {
                            StringBuilder LoginstringBuilder = new StringBuilder();
                            LoginstringBuilder.Append("{");
                            LoginstringBuilder.Append($@" ""usr"":""{login.APIKey}"", ");
                            LoginstringBuilder.Append($@" ""pwd"":""{login.APISecretKey}"" ");
                            LoginstringBuilder.Append("}");

                            //LoggedIn = await LoginToPeopleNaavee($"{login.APIURL}/method/login",LoginstringBuilder.ToString());
                            LogInResult = await _pnHelper.PNLogin(login.APIURL, "api/method/login", LoginstringBuilder.ToString(), LogInResult);
                            ErrorLine = 3;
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
                            ErrorLine = 5;
                            object EmployeeData = null;
                            if (type.Equals("rate"))
                            {
                                EmployeeData = new
                                {
                                    rate = value
                                };

                            }else if (type.Equals("cost_center"))
                            {
                                string CostCenter_query = $@"SELECT NAME FROM `tabCost Center` WHERE cost_center_code = {value}";
                                string CostCenter = DataAccess.MySqlSelectSingleString(CostCenter_query, constr, out string _oMsgQryz);
                                EmployeeData = new
                                {
                                    cost_center_code = value,
                                    cost_center = CostCenter,
                                };

                            }
                            else if (type.Equals("hay_grade"))
                            {
                                EmployeeData = new
                                {
                                    hay_grade = value
                                };
                            }
                            else if (type.Equals("position_title"))
                            {
                                EmployeeData = new
                                {
                                    position_title = value
                                };
                            }
                            else if (type.Equals("organization_unit"))
                            {
                                EmployeeData = new
                                {
                                    organization_unit = value
                                };
                            }
                            else if (type.Equals("department"))
                            {
                                EmployeeData = new
                                {
                                    department = value
                                };
                            }
                            ErrorLine = 6;

                            if (EmployeeData != null)
                            {
                                string Serialized_Json = JsonConvert.SerializeObject(EmployeeData);
                                var response_employee = await _pnHelper.PostToPNJArray($"api/resource/Employee/{employeeID}", Serialized_Json, LogInResult, false, true);

                                ErrorLine = 7;
                                if (response_employee.StatusCode == "OK")
                                {
                                    ErrorLine = 8;
                                    //_context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                                    //{
                                    //    Task = "Employee Update Success",
                                    //    CreateDate = DateTime.Now,
                                    //    ApiUrl = $"api/resource/Employee/{employeeID}",
                                    //    Json = Serialized_Json.ToString(),
                                    //    ErrorMsg = $"Content: {response_employee.Content}, Status Code: {response_employee.StatusCode}, Description: {response_employee.Description}"

                                    //});
                                    //_context.SaveChanges();
                                    var is_posted = new
                                    {
                                        posted = "1"
                                    };
                                    string Serialized_is_posted = JsonConvert.SerializeObject(is_posted);

                                    string getSPregister_Query = $"SELECT NAME FROM `tabMD Register` WHERE employee = '{employeeID}' AND type = '{type}' AND (posted = 0 OR posted IS NULL)";
                                    var GetSPName = DataAccess.MySqlSelect(getSPregister_Query, constr, out string _oMsgQry3);
                                    if (!string.IsNullOrEmpty(_oMsgQry3)) throw new Exception("MySql : Error on GetSPName");
                                    string MD_Register_Name = GetSPName.Rows[0]["name"].ToString();



                                    var response_SP_Register = await _pnHelper.PostToPNJArray($"api/resource/MD Register/{MD_Register_Name}", Serialized_is_posted, LogInResult, false, true);
                                    ErrorLine = 9;
                                    if (response_SP_Register.StatusCode != "OK")
                                    {
                                        _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                                        {
                                            Task = "MD Register Posted Error",
                                            CreateDate = DateTime.Now,
                                            ApiUrl = $"api/resource/MD Register/{MD_Register_Name}",
                                            Json = Serialized_is_posted.ToString(),
                                            ErrorMsg = $"Content: {response_SP_Register.Content}, Status Code: {response_SP_Register.StatusCode}, Description: {response_SP_Register.Description}"

                                        });
                                        _context.SaveChanges();

                                        Fail++;
                                    }
                                    Success++;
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
                            }//end of if not null

                           
                            
                        }

                    }



                }

                return $"Update Status [Success : {Success} | Failed : {Fail}] ";
            }
            catch (Exception ex)
            {
                _context.SystemLogs.Add(new DomainLayer.Models.SystemLog
                {
                    Task = "UpdateMDDictStatus Error",
                    CreateDate = DateTime.Now,
                    ApiUrl = $@"",
                    Json = $"Error Line - {ErrorLine} ",
                    ErrorMsg = $"{ex.Message} - ${ex.StackTrace}",

                });
                _context.SaveChanges();
                throw;
            }
        }
    }
}