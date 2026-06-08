
using DataAccessLayer.Class;
using Newtonsoft.Json.Linq;
using RestSharp;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Security;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading.Tasks;

namespace LinkBoxUI.Helpers
{
    public class PeopleNaveeHelper
    {
        private RestClient restClient;
        private RestRequest restRequest;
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

                if (jsonObject["credits"] != null && int.TryParse(jsonObject["credits"].ToString(), out int credits))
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

        public async Task<dynamic> PostToPNJArray(string endpoint, string jsonBody, RestResponse rest, bool method, bool ReplaceBracket)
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

    }
}