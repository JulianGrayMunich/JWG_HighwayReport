using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data.SqlTypes;
using System.Diagnostics;
using System.Diagnostics.Eventing.Reader;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Net.Mail;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text.RegularExpressions;

using databaseAPI;

using EASendMail;

using GNA_CommercialLicenseValidator;

using gnaDataClasses;

using GNAgeneraltools;

using GNAspreadsheettools;

using Microsoft.Data.SqlClient;

using Newtonsoft.Json.Linq;

using OfficeOpenXml;
using OfficeOpenXml.Style;

using Twilio.Rest;
using Twilio.TwiML.Messaging;
using Twilio.TwiML.Voice;

using static System.Runtime.InteropServices.JavaScript.JSType;
using static OfficeOpenXml.ExcelErrorValue;

#pragma warning disable CS0162
#pragma warning disable CS0164
#pragma warning disable CS0219
#pragma warning disable CS8600
#pragma warning disable CS8602
#pragma warning disable CS8604

namespace jwgTrackGeometry
{
    class Program
    {
        static void Main()
        {
            try
            {

                gnaTools gnaT = new();
                dbAPI gnaDBAPI = new();
                spreadsheetAPI gnaSpreadsheetAPI = new();
                gnaDataClass gnaDC = new();


                //====[ System Configuration ]============================================================================

                #region System Configuration

                #region Console
                string strTab1 = "     ";
                string strTab2 = "        ";
                string strTab3 = "           ";
                string strTab4 = "              ";
                #endregion

                #region Check Config file and license
                Console.WriteLine("Checking license and config file");
                gnaT.VerifyLocalConfig();

                var config = ConfigurationManager.AppSettings;

                string licenseCode = config["LicenseCode"] ?? string.Empty;
                if (string.IsNullOrEmpty(licenseCode))
                {
                    Console.WriteLine("License code is not set in the configuration file.");
                    return;
                }
                #endregion


                #region Licenses
                Console.WriteLine("Validating the software license...");
                LicenseValidator.ValidateLicense("JWGHWY", licenseCode);
                Console.WriteLine(strTab1 + "Validated\n");
                ExcelPackage.License.SetCommercial("14XO1NhmOmVcqDWhA0elxM72um6vnYOS8UiExVFROZuRPn1Ddv5fRV8fiCPcjujkdw9H18nExINNFc8nmOjRIQEGQzVDRjMz5wdPAJkEAQEA");  //valid to 23.03.2026

                string strEmailTime = "";
                string strMessage = "";
                string license = "";
                #endregion

                #region Yes/No
                string strFreezeScreen = config["freezeScreen"];
                string strCheckForOutliers = config["checkForOutliers"];
                string strSendEmails = config["SendEmails"];
                string strDebug = config["Debug"];
                #endregion

                #region Database Configuration
                string strDBconnection = ConfigurationManager.ConnectionStrings["DBconnectionString"].ConnectionString;
                #endregion

                #region System folders
                string strSystemLogsFolder = config["SystemLogsFolder"];
                string strSystemAlarmsFolder = config["SystemAlarmsFolder"];
                string strImagePath = config["ImagePath"];
                #endregion

                #region Excel Configuration
                string strExcelPath = config["ExcelPath"];
                string strExcelFile = config["ExcelFile"];
                string strSurveyWorksheet = config["SurveyWorksheet"];
                string strReferenceWorksheet = config["ReferenceWorksheet"];
                string strChartWorksheet = config["ChartWorksheet"];
                string strHistoricDataWorksheet = config["HistoricDataWorksheet"];
                string strProjectDataWorksheet = config["ProjectDataWorksheet"];
                string strImageWorksheet = config["ImageWorksheet"];

                string strMasterWorkbookFullPath = strExcelPath + strExcelFile;
                string strOutputImageFullPath = "";
                #endregion

                #region Spreadsheet data locations
                int iFirstDataRow = int.TryParse(config["FirstDataRow"], out int tmpRow) ? tmpRow : 1;
                int iFirstDataCol = int.TryParse(config["FirstDataCol"], out int tmpCol) ? tmpCol : 1;
                int iFirstHistoricDataRow = int.TryParse(config["FirstHistoricDataRow"], out tmpCol) ? tmpCol : 1;

                string strFirstDataRow = iFirstDataRow.ToString();
                string strFirstDataCol = iFirstDataCol.ToString();

                string strImageRange = config["ImageRange"];
                string strDataRange = config["DataRange"];

                #endregion

                #region Project & Contract Info
                string strProjectTitle = config["ProjectTitle"];
                string strContractTitle = config["ContractTitle"];
                string strSMStitle = config["SMSTitle"];
                string strJAGstatus = config["JAGstatus"];
                string strReportType = config["ReportType"];
                #endregion

                #region Timeblock settings
                string strTimeBlockType = config["TimeBlockType"];
                string strManualBlockStart = config["manualBlockStart"];
                string strManualBlockEnd = config["manualBlockEnd"];
                string strTimeOffsetHrs = config["TimeOffsetHrs"];
                string strBlockSizeHrs = config["BlockSizeHrs"];
                string strNoOfTimeBlocksPerReport = config["NoOfTimeBlocksPerReport"];
                string strNoOfEpochsHistoricData = config["NoOfEpochsHistoricData"];

                string strTimeBlockStartLocal = "", strTimeBlockEndLocal = "";
                string strTimeBlockStartUTC = "", strTimeBlockEndUTC = "";
                string strManualEmailTime = "";
                string strDate = "", strLocalTime = "";

                double dblStartTimeOffset = double.TryParse(strTimeOffsetHrs, out double tmpStart) ? tmpStart : 0.0;
                double dblEndTimeOffset = double.TryParse(strBlockSizeHrs, out double tmpEnd) ? tmpEnd : 0.0;
                int iNoOfEpochsHistoricData = int.TryParse(strNoOfEpochsHistoricData, out int tmpEpochs) ? tmpEpochs : 0;
                int iNoOfTimeBlocksPerReport = int.TryParse(strNoOfTimeBlocksPerReport, out int tmpBlocks) ? tmpBlocks : 0;
                #endregion

                #region SMS Recipients
                List<string> smsMobile = new();
                List<string> invalidMobiles = new();

                Regex e164 = new(@"^\+\d{8,15}$");

                for (int j = 1; j <= 9; j++)
                {
                    string? raw = config[$"RecipientPhone{j}"];
                    if (string.IsNullOrWhiteSpace(raw)) continue;

                    string phone = raw.Trim();

                    if (e164.IsMatch(phone))
                        smsMobile.Add(phone);
                    else
                        invalidMobiles.Add(phone);
                }

                // Remove duplicates while preserving order
                smsMobile = smsMobile
                    .Distinct(StringComparer.Ordinal)
                    .ToList();

                // Comma-delimited string of valid, unique numbers
                string strMobileNumbers = string.Join(",", smsMobile);
                #endregion

                #region Email Settings
                string strEmailLogin = config["EmailLogin"];
                string strEmailPassword = config["EmailPassword"];
                string strEmailFrom = config["EmailFrom"];
                string strEmailRecipients = config["EmailRecipients"];

                EmailCredentials emailCreds = gnaT.BuildEmailCredentials(
                    strEmailLogin,
                    strEmailPassword,
                    strEmailFrom,
                    strEmailRecipients);
                #endregion

                #region Miscellaneous
                double dblDataJumpTriggerLevel = double.TryParse(config["DataJumpTriggerLevel"], out double tmpJump) ? tmpJump : 0.0;
                string strCoordinateOrder = config["CoordinateOrder"];
                #endregion

                #region Arrays
                string[,] strSensorID = new string[5000, 2];
                string[,] strPointDeltas = new string[5000, 2];
                #endregion

                #endregion


                //====[ Main Program ]====================================================================================

                // Welcome message
                gnaT.WelcomeMessage($"JWG_HighwayReport {BuildInfo.BuildDateString()}");


                #region Environment Check
                //====  Environment check
                Console.WriteLine("");
                Console.WriteLine("1. Check system environment");
                Console.WriteLine(strTab1 + "Report type: " + strReportType);
                Console.WriteLine(strTab1 + "Project: " + strProjectTitle);
                Console.WriteLine(strTab1 + "Master workbook: " + strMasterWorkbookFullPath);

                int i = 1;
                if (strFreezeScreen == "Yes")
                {
                    Console.WriteLine(strTab1 + "Check database connection");
                    gnaDBAPI.testDBconnection(strDBconnection);
                    Console.WriteLine(strTab1 + "Check Existance of workbook & worksheets");
                    gnaSpreadsheetAPI.checkWorkbookExists(strMasterWorkbookFullPath);
                    gnaSpreadsheetAPI.checkWorksheetExists(strMasterWorkbookFullPath, strSurveyWorksheet);
                    gnaSpreadsheetAPI.checkWorksheetExists(strMasterWorkbookFullPath, strReferenceWorksheet);
                    gnaSpreadsheetAPI.checkWorksheetExists(strMasterWorkbookFullPath, strChartWorksheet);
                    gnaSpreadsheetAPI.checkWorksheetExists(strMasterWorkbookFullPath, strHistoricDataWorksheet);
                    gnaSpreadsheetAPI.checkWorksheetExists(strMasterWorkbookFullPath, strImageWorksheet);
                }
                else
                {
                    Console.WriteLine(strTab1 + "Existance of workbook & worksheets is not checked");
                }


                int iNoOfPrisms = gnaSpreadsheetAPI.countPrisms(strMasterWorkbookFullPath, strReferenceWorksheet, strFirstDataRow, 2);

                #endregion


                //==== Prepare the time block
                #region Time Blocks


                //gnaT.checkReportingSchedule(strTimeBlockType, strProjectTitle + " DisplacementReport");

                //List<Tuple<string, string>> subBlocks = new List<Tuple<string, string>>();
                var subBlocks = new List<Tuple<string, string>>();

                switch (strTimeBlockType)
                {
                    case "Historic":
                        strManualBlockStart = strManualBlockStart.Replace("'", "") + ":00";
                        strManualBlockEnd = strManualBlockEnd.Replace("'", "") + ":00";
                        strTimeBlockStartUTC = gnaT.convertLocalToUTC(strManualBlockStart).Trim();
                        strTimeBlockEndUTC = gnaT.convertLocalToUTC(strManualBlockEnd).Trim();
                        double dblBlockSizeHrs = Convert.ToDouble(strBlockSizeHrs);
                        subBlocks = gnaT.GenerateTimeBlocks(strTimeBlockStartUTC, strTimeBlockEndUTC, strBlockSizeHrs);
                        break;
                    case "Manual":
                        strManualBlockStart = strManualBlockStart.Replace("'", "") + ":00";
                        strManualBlockEnd = strManualBlockEnd.Replace("'", "") + ":00";
                        strTimeBlockStartUTC = gnaT.convertLocalToUTC(strManualBlockStart);
                        strTimeBlockEndUTC = gnaT.convertLocalToUTC(strManualBlockEnd);
                        subBlocks.Add(Tuple.Create(strTimeBlockStartUTC, strTimeBlockEndUTC));
                        strDate = strManualBlockEnd[..10];
                        strLocalTime = strManualBlockEnd[11..16].Replace(":", "h");
                        string dateEndUTC = strTimeBlockEndUTC.Replace("'", "").AsSpan(0, 10).ToString();
                        strEmailTime = dateEndUTC.Replace("'", "m");

                        strManualEmailTime = strManualBlockEnd.Replace("'", "").Replace("-", "").Replace(" ", "_").Replace(":", "h").AsSpan(0, 14).ToString() + "m";
                        break;
                    case "Schedule":
                        dblStartTimeOffset = -1.0 * Convert.ToDouble(strTimeOffsetHrs);
                        dblEndTimeOffset = dblStartTimeOffset - Convert.ToDouble(strBlockSizeHrs);
                        strTimeBlockStartLocal = " '" + DateTime.Now.AddHours(dblEndTimeOffset).ToString("yyyy-MM-dd HH:mm:ss") + "' ";
                        strTimeBlockEndLocal = " '" + DateTime.Now.AddHours(dblStartTimeOffset).ToString("yyyy-MM-dd HH:mm:ss") + "' ";
                        string strLocalStartTime = DateTime.Now.AddHours(dblEndTimeOffset).ToString("yyyy-MM-dd HH:mm") + ":00";
                        string strLocalEndTime = DateTime.Now.AddHours(dblStartTimeOffset).ToString("yyyy-MM-dd HH:mm") + ":00";
                        strTimeBlockStartUTC = gnaT.convertLocalToUTC(strLocalStartTime);
                        strTimeBlockEndUTC = gnaT.convertLocalToUTC(strLocalEndTime);
                        subBlocks.Add(Tuple.Create(strTimeBlockStartUTC, strTimeBlockEndUTC));
                        strDate = strLocalEndTime[..10];
                        strLocalTime = strLocalEndTime[11..16].Replace(":", "h");
                        break;
                    default:
                        Console.WriteLine("\nError in Timeblock Type");
                        Console.WriteLine(strTab1 + "Time block type: " + strTimeBlockType);
                        Console.WriteLine(strTab1 + "Must be Manual, Schedule or Historic");
                        Console.WriteLine("\nPress key to exit..."); Console.ReadKey();
                        goto ThatsAllFolks;
                        break;
                }

                #endregion


                #region Point Data extraction

                Console.WriteLine("2. Extract point names");
                string[] strPointNames = gnaSpreadsheetAPI.readPointNames(
                    strMasterWorkbookFullPath,
                    strReferenceWorksheet,
                    strFirstDataRow);
                Console.WriteLine(strTab1 + "Done");

                Console.WriteLine("3. Extract SensorID");
                strSensorID = gnaDBAPI.getSensorIDfromDB(
                    strDBconnection,
                    strPointNames,
                    strProjectTitle);
                Console.WriteLine(strTab1 + "Done");

                if (strDebug == "Yes")
                {
                    int Counter = 0;
                    Console.WriteLine($"strProjectTitle: {strProjectTitle}");
                    while (Counter < strSensorID.GetLength(0))
                    {
                        string name = strSensorID[Counter, 0].Trim();
                        if (name == "NoMore") break;
                        string id = strSensorID[Counter, 1].Trim();
                        Console.WriteLine($"{Counter}  {name}  {id}");
                        Counter++;
                    }

                    Console.WriteLine("press key to continue...");
                    Console.ReadKey();
                }

                Console.WriteLine("4. Write SensorID to workbook");
                gnaSpreadsheetAPI.writeSensorID(strMasterWorkbookFullPath, strReferenceWorksheet, strSensorID, strFirstDataRow);

                string strDateTime = DateTime.Now.ToString("yyyyMMdd_HHmm");
                string strDateTimeUTC = DateTime.UtcNow.ToString("yyyy-MM-dd HH:mm:ss");   //2022-07-26 13:45:15
                string strTimeStamp = "";
                string strReportTime = "";
                string strExportFile = "";

                #endregion

                Console.WriteLine("5. Block Processing");
                Console.WriteLine(strTab1 + "Timeblock Type: " + strTimeBlockType);

                foreach (var block in subBlocks)
                {
                    #region Prepare the time block
                    strTimeBlockStartUTC = block.Item1;
                    strTimeBlockEndUTC = block.Item2;
                    strTimeBlockStartLocal = gnaT.convertUTCToLocal(strTimeBlockStartUTC).Replace("'", "").Trim();
                    strTimeBlockEndLocal = gnaT.convertUTCToLocal(strTimeBlockEndUTC).Replace("'", "").Trim();
                    strReportTime = strTimeBlockEndLocal;

                    strReportTime = strReportTime.Replace("-", "");
                    strReportTime = strReportTime.Replace(" ", "_");
                    strReportTime = strReportTime.Replace(":", "");
                    strExportFile = strExcelPath + strContractTitle + "_" + strReportType + "_" + strReportTime + ".xlsx";
                    strOutputImageFullPath = strImagePath + strContractTitle + "_" + strReportTime + ".png";

                    strTimeStamp = strTimeBlockEndLocal + "\n(local)";
                    Console.WriteLine("\n" + strTab1 + strTimeBlockType + " timeblock");
                    Console.WriteLine(strTab2 + strTimeBlockStartLocal + " (local)");
                    Console.WriteLine(strTab2 + strTimeBlockEndLocal + " (local)");
                    #endregion

                    #region Extract deltas for that time block & write to Reference worksheet
                    Console.WriteLine(strTab1 + "Extract mean deltas for time block");
                    strPointDeltas = gnaDBAPI.getMeanDeltasFromDB(strDBconnection, strProjectTitle, strTimeBlockStartUTC, strTimeBlockEndUTC, strSensorID);

                    // check that there was data for that time block
                    int iNoOfObservations = 0;
                    int counter = 0;
                    while (counter < strPointDeltas.GetLength(0))
                    {
                        string label = strPointDeltas[counter, 6];
                        if ((label != "-99") && (label != "0"))
                        {
                            iNoOfObservations++;
                        }
                        counter++;
                    }

                    if (iNoOfObservations == 0)
                    {
                        Console.WriteLine(strTab2 + "No data for this time block");

                        goto NextTimeBlock; // Skip to the next block if no observations
                    }

                    if (strDebug == "Yes")
                    {
                        counter = 0;
                        Console.WriteLine("Mean Deltas: Name, E, N, H");
                        while (counter < strPointDeltas.GetLength(0))
                        {
                            string label = strPointDeltas[counter, 0];
                            if (label == "NoMore")
                                break;
                            Console.WriteLine(
        $"{label,-10}\t{strPointDeltas[counter, 2]:F4}\t{strPointDeltas[counter, 1]:F4}\t{strPointDeltas[counter, 3]:F4}");
                            counter++;
                        }
                        Console.WriteLine("Press any key to continue...");
                        Console.ReadKey();
                    }

                    string strBlockStart = strTimeBlockStartUTC.Replace("'", "").Trim();
                    string strBlockEnd = strTimeBlockEndUTC.Replace("'", "").Trim();

                    if (strDebug == "Yes")
                    {
                        Console.WriteLine("strBlockStart: " + strBlockStart);
                        Console.WriteLine("strBlockEnd: " + strBlockEnd);
                        Console.WriteLine("..press key..");
                        Console.ReadKey();
                    }

                    Console.WriteLine(strTab1 + "Write mean deltas to " + strReferenceWorksheet);

                    // write the local time
                    string strBlockStartL = strTimeBlockStartLocal.Replace("'", "").Trim();
                    string strBlockEndL = strTimeBlockEndLocal.Replace("'", "").Trim();

                    gnaSpreadsheetAPI.writeDeltas(
                        strMasterWorkbookFullPath,
                        strReferenceWorksheet,
                        strPointDeltas,
                        iFirstDataRow,
                        iFirstDataCol,
                        strBlockStartL,
                        strBlockEndL,
                        strCoordinateOrder);

                    #endregion

                    #region Write the deltas to the historic worksheet

                    Console.WriteLine(strTab1 + "Write mean deltas to " + strHistoricDataWorksheet);
                    List<Deltas> deltas = new();
                    deltas = gnaSpreadsheetAPI.getDeltas(strMasterWorkbookFullPath, strReferenceWorksheet, iFirstDataRow);

                    //foreach (var d in deltas)
                    //{
                    //    Console.WriteLine(
                    //        $"Name: {d.Name ?? ""}\t" +
                    //        $"dE: {d.dE:F4}\tdN: {d.dN:F4}\tdH: {d.dH:F4}\tCount: {d.Count ?? ""}"
                    //    );
                    //}

                    //Console.ReadKey();

                    gnaSpreadsheetAPI.JWG_writeDeltasToHistoricWorksheet(strMasterWorkbookFullPath, strProjectDataWorksheet, strHistoricDataWorksheet, iFirstHistoricDataRow, deltas);
                    #endregion

                    #region Create the chart

                    Console.WriteLine(strTab1 + "Generate & export image");
                    Console.WriteLine(strTab2 + strOutputImageFullPath);
                    gnaSpreadsheetAPI.exportRangeAsImage(
                        strMasterWorkbookFullPath,
                        strImageWorksheet,
                        strImageRange,
                        strDataRange,
                        strOutputImageFullPath
                        );
                    #endregion


                    #region Email report and chart

                    strDateTime = strReportTime;

                    if (strTimeBlockType == "Manual")
                    {
                        strDateTime = strManualEmailTime;
                    }

                    string strExportWorkbookFullPath = strExcelPath + strContractTitle + "_" + strReportType + "_" + strDateTime + ".xlsx";

                    Console.WriteLine(strTab1 + "Create the export workbook");
                    Console.WriteLine(strTab2 + strExportWorkbookFullPath);
                    gnaSpreadsheetAPI.copyWorkbook(strMasterWorkbookFullPath, strExportWorkbookFullPath);


                    Console.WriteLine(strTab1 + "Send email");
                    if (strSendEmails == "Yes")
                    {
                        Console.WriteLine($"{strTab2}Yes");

                        strDateTime = DateTime.Now.ToString("yyyyMMdd_HHmm");

                        if (strTimeBlockType == "Manual")
                        {
                            strDateTime = strManualEmailTime;
                        }

                        if (strTimeBlockType == "Manual")
                        {
                            strDateTime = strManualEmailTime;
                        }

                        string strTextBody = "This is an automated Highway Surface Settlement report issued by the monitoring system.\nPlease do not reply to this email.";
                        strTextBody = gnaT.addCopyright("JWG_HighwayReport", strTextBody);
                        string strSubject = "JWG Highway Settlement: " + strProjectTitle + " (" + strDateTime + ")";
                        strSubject = strSubject.Replace("-", "");

                        string resultMsg = gnaT.SendEmailToRecipients(
                            emailCreds,
                            strSubject,
                            strTextBody,
                            strExportWorkbookFullPath,
                            strOutputImageFullPath);
                        Console.WriteLine(strTab1 + resultMsg);
                        gnaT.updateSystemLogFile(strSystemLogsFolder, strProjectTitle + ": " + resultMsg);

                        Console.WriteLine($"{strTab2}{resultMsg}");
                    }
                    else
                    {
                        Console.WriteLine($"{strTab2}No");
                    }

#endregion

NextTimeBlock:;
                }



ThatsAllFolks:
exitHere:
                Console.WriteLine("\nTask complete");
                gnaT.freezeScreen(strFreezeScreen);
                Environment.Exit(0);


            }
            catch (Exception ex)
            {
                File.WriteAllText("fatal_crash.log", ex.ToString());
            }
        }
    }
}