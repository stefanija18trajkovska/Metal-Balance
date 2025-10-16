using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.VisualStyles;
using System.Runtime.InteropServices;
//using Excel = Microsoft.Office.Interop.Excel;
using Bytescout.Spreadsheet;
using Bytescout.Spreadsheet.COM;
using Bytescout.Spreadsheet.Constants;
using static System.Net.Mime.MediaTypeNames;
using System.Drawing;
using System.Drawing.Text;
using System.Text.RegularExpressions;





namespace Metal_Balance_latest_version
{

    internal static class Program
    {
        //private static Excel.Application excelApp;
        //private static Excel.Workbook workbook;

        //private static void ExcelApp_SheetSelectionChange(object Sh, Excel.Range Target)
        //{
        //    if ((bool)Target.HasFormula)
        //    {
        //        string formulaText = Target.Formula.ToString();
        //        MessageBox.Show($"Selected Cell comment {formulaText}");

        //        string[] rowNumber = formulaText.Split(',');

        //        FilterRowsBasedOnComment(rowNumber);
        //    }
        //}

        //private static void FilterRowsBasedOnComment(string[] rowNumbers)
        //{
        //    Excel.Workbook filterWorkbook = excelApp.Workbooks.Open("C:\\Users\\itskopje\\OneDrive - GFG Alliance\\Desktop\\Stefanija\\Metal_Balance_latest_version\\Metal balance.xlsx");
        //    Excel.Worksheet filterSheet = (Excel.Worksheet)filterWorkbook.Sheets[1];

        //    Excel.Range allRows = filterSheet.Rows;
        //    allRows.Hidden = true;

        //    foreach (string rowNumber in rowNumbers)
        //    {
        //        if (int.TryParse(rowNumber.Trim(), out int rowIndex))
        //        {
        //            Excel.Range row = (Excel.Range)filterSheet.Rows[rowIndex];
        //            row.Hidden = true;
        //        }
        //    }
        //}



        /// <summary>
        ///  The main entry point for the application.
        /// </summary>
        [STAThread]
        static void Main()
        {

            //Excel.Application excelApp = new Excel.Application();
            //excelApp.Visible = false;
            // To customize application configuration such as set high DPI settings or default font,
            // see https://aka.ms/applicationconfiguration.
            System.Windows.Forms.Application.EnableVisualStyles();
            System.Windows.Forms.Application.SetCompatibleTextRenderingDefault(false);
            System.Windows.Forms.Application.Run(new Form1());

            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);

            int broj_denovi = Form1.broj_denovi_mesec;
            int godina = Form1.godina;
            int mesec = Form1.mesec;




            string userName = Environment.UserName;
            string template = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Metal_Balance_latest_version\Template.xlsx";


            //string template = "C:\\Users\\itskopje\\OneDrive - GFG Alliance\\Desktop\\Stefanija\\Metal_Balance_latest_version\\Template.xlsx";
            //string template = $@"C:\Users\{userName}\Desktop\Metal_Balance_latest_version\Template.xlsx";

            //MessageBox.Show("Pristapuva do Template");

            Spreadsheet metal_balance_template = new Spreadsheet();
            metal_balance_template.LoadFromFile(template);

            Worksheet HDG = metal_balance_template.Workbook.Worksheets[0];
            Worksheet SP = metal_balance_template.Workbook.Worksheets[1];
            Worksheet TLL = metal_balance_template.Workbook.Worksheets[2];
            Worksheet Prepainting = metal_balance_template.Workbook.Worksheets[3];
            Worksheet StranicenObrez = metal_balance_template.Workbook.Worksheets[4];
            Worksheet PackedRecievedWH = metal_balance_template.Workbook.Worksheets[5];
            Worksheet SemiFinishedStock = metal_balance_template.Workbook.Worksheets[6];
            Worksheet ScrapReceiptSAP = metal_balance_template.Workbook.Worksheets[7];

            


            //string METALBALANCE = "C:\\Users\\itskopje\\OneDrive - GFG Alliance\\Desktop\\Stefanija\\Metal_Balance_latest_version\\Metal balance.xlsx";
            string METALBALANCE = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Metal_Balance_latest_version\Metal balance.xlsx";
            //string METALBALANCE = $@"C:\Users\{userName}\Desktop\Metal_Balance_latest_version\Metal balance.xlsx";

            //MessageBox.Show("Pristapuva do Metal balance");

            Spreadsheet balance = new Spreadsheet();
            balance.LoadFromFile(METALBALANCE);

            Worksheet MetalBalance = balance.Workbook.Worksheets[0];

            

            //string outOfoperation = "C:\\Users\\itskopje\\OneDrive - GFG Alliance\\Desktop\\Stefanija\\Metal_Balance_latest_version\\Metal Balance out from operation.xlsx";
            string outOfoperation = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Metal_Balance_latest_version\Metal Balance out from operation.xlsx";
            //string outOfoperation = $@"C:\Users\{userName}\Desktop\Metal_Balance_latest_version\Metal Balance out from operation.xlsx";

            //MessageBox.Show("Pristapuva do Metal balance out from operation");

            Spreadsheet operation = new Spreadsheet();
            operation.LoadFromFile(outOfoperation);

            Worksheet MetalBalanceOutOfOperation = operation.Workbook.Worksheets[0];

            

            for (int i = 3; i <= MetalBalance.UsedRangeRowMax; i++)
            {
                string cellValue = MetalBalance.Cell(i, 0).ValueAsString;

                if (cellValue == "44" || cellValue == "45" || cellValue == "46")
                {
                    MetalBalance.Cell(i, 18).Value = "0";

                }
            }

            



            /////////////////////////////////////////////////// Vnesuvam datumi vo kolona A i formatiram kelii/////////////////////////////////////////////////////////


            ////////////////////HDG//////////////////////////////////////

            int day_HDG = 1;

            for (int i = 5; i < broj_denovi + 5; i++)
            {
                DateTime currentDate = new DateTime(godina, mesec, day_HDG);

                HDG.Cell(i, 0).Value = currentDate.ToString("dd-MM-yyyy");
                HDG.Cell(i, 0).RightBorderStyle = LineStyle.Thin;
                day_HDG++;

                for (int j = 1; j <= 9; j++)
                {
                    HDG.Cell(i, j).FillPattern = PatternStyle.Solid;
                    HDG.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(204, 153, 255);
                    HDG.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    HDG.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }

                HDG.Cell(i, 9).RightBorderStyle = LineStyle.Thin;

                HDG.Cell(i, 10).FillPatternForeColor = System.Drawing.Color.FromArgb(204, 204, 255);
                HDG.Cell(i, 10).FillPattern = PatternStyle.Solid;
                HDG.Cell(i, 10).AlignmentHorizontal = AlignmentHorizontal.Centered;
                HDG.Cell(i, 10).AlignmentVertical = AlignmentVertical.Centered;
                HDG.Cell(i, 10).RightBorderStyle = LineStyle.Thin;

                HDG.Cell(i, 11).FillPatternForeColor = System.Drawing.Color.FromArgb(204, 153, 255);
                HDG.Cell(i, 11).FillPattern = PatternStyle.Solid;
                HDG.Cell(i, 11).AlignmentHorizontal = AlignmentHorizontal.Centered;
                HDG.Cell(i, 11).AlignmentVertical = AlignmentVertical.Centered;

                HDG.Cell(i, 12).FillPatternForeColor = System.Drawing.Color.FromArgb(51, 153, 102);
                HDG.Cell(i, 12).FillPattern = PatternStyle.Solid;
                HDG.Cell(i, 12).AlignmentHorizontal = AlignmentHorizontal.Centered;
                HDG.Cell(i, 12).AlignmentVertical = AlignmentVertical.Centered;

                HDG.Cell(i, 13).FillPatternForeColor = System.Drawing.Color.FromArgb(51, 153, 102);
                HDG.Cell(i, 13).FillPattern = PatternStyle.Solid;
                HDG.Cell(i, 13).AlignmentHorizontal = AlignmentHorizontal.Centered;
                HDG.Cell(i, 13).AlignmentVertical = AlignmentVertical.Centered;
                HDG.Cell(i, 13).RightBorderStyle = LineStyle.Thin;

                HDG.Cell(i, 14).FillPatternForeColor = System.Drawing.Color.FromArgb(153, 51, 102);
                HDG.Cell(i, 14).FillPattern = PatternStyle.Solid;
                HDG.Cell(i, 14).AlignmentHorizontal = AlignmentHorizontal.Centered;
                HDG.Cell(i, 14).AlignmentVertical = AlignmentVertical.Centered;

                HDG.Cell(i, 15).FillPatternForeColor = System.Drawing.Color.FromArgb(153, 51, 102);
                HDG.Cell(i, 15).FillPattern = PatternStyle.Solid;
                HDG.Cell(i, 15).AlignmentHorizontal = AlignmentHorizontal.Centered;
                HDG.Cell(i, 15).AlignmentVertical = AlignmentVertical.Centered;
                HDG.Cell(i, 15).RightBorderStyle = LineStyle.Thin;

                HDG.Cell(i, 16).FillPatternForeColor = System.Drawing.Color.FromArgb(252, 228, 214);
                HDG.Cell(i, 16).FillPattern = PatternStyle.Solid;
                HDG.Cell(i, 16).AlignmentHorizontal = AlignmentHorizontal.Centered;
                HDG.Cell(i, 16).AlignmentVertical = AlignmentVertical.Centered;

                HDG.Cell(i, 17).FillPatternForeColor = System.Drawing.Color.FromArgb(204, 204, 255);
                HDG.Cell(i, 17).FillPattern = PatternStyle.Solid;
                HDG.Cell(i, 17).AlignmentHorizontal = AlignmentHorizontal.Centered;
                HDG.Cell(i, 17).AlignmentVertical = AlignmentVertical.Centered;
                HDG.Cell(i, 17).RightBorderStyle = LineStyle.Thin;

            }

            //////////////////////////////SP//////////////////////////////////////////////


            int day_SP = 1;
            for (int i = 6; i < broj_denovi + 6; i++)
            {
                DateTime currentDate = new DateTime(godina, mesec, day_SP);

                SP.Cell(i, 0).Value = currentDate.ToString("dd-MM-yyyy");
                SP.Cell(i, 0).RightBorderStyle = LineStyle.Thin;
                day_SP++;

                for (int j = 1; j <= 11; j++)
                {
                    SP.Cell(i, j).FillPattern = PatternStyle.Solid;
                    SP.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(204, 153, 255);
                    SP.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    SP.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                SP.Cell(i, 11).RightBorderStyle = LineStyle.Thin;
                SP.Cell(i, 7).RightBorderStyle = LineStyle.Thin;
                SP.Cell(i, 5).RightBorderStyle = LineStyle.Thin;

                for (int j = 12; j <= 17; j++)
                {
                    SP.Cell(i, j).FillPattern = PatternStyle.Solid;
                    SP.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(255, 204, 153);
                    SP.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    SP.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                SP.Cell(i, 17).RightBorderStyle = LineStyle.Thin;

                SP.Cell(i, 18).FillPatternForeColor = System.Drawing.Color.FromArgb(255, 255, 0);
                SP.Cell(i, 18).FillPattern = PatternStyle.Solid;
                SP.Cell(i, 18).AlignmentHorizontal = AlignmentHorizontal.Centered;
                SP.Cell(i, 18).AlignmentVertical = AlignmentVertical.Centered;
                SP.Cell(i, 18).RightBorderStyle = LineStyle.Thin;

                for (int j = 19; j <= 35; j++)
                {
                    SP.Cell(i, j).FillPattern = PatternStyle.Solid;
                    SP.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(204, 236, 255);
                    SP.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    SP.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }

                SP.Cell(i, 35).RightBorderStyle = LineStyle.Thin;
                SP.Cell(i, 27).RightBorderStyle = LineStyle.Thin;
                SP.Cell(i, 21).RightBorderStyle = LineStyle.Thin;
                SP.Cell(i, 29).RightBorderStyle = LineStyle.Thin;

                SP.Cell(i, 36).FillPatternForeColor = System.Drawing.Color.FromArgb(255, 242, 204);
                SP.Cell(i, 36).FillPattern = PatternStyle.Solid;
                SP.Cell(i, 36).AlignmentHorizontal = AlignmentHorizontal.Centered;
                SP.Cell(i, 36).AlignmentVertical = AlignmentVertical.Centered;

                SP.Cell(i, 37).FillPatternForeColor = System.Drawing.Color.FromArgb(255, 242, 204);
                SP.Cell(i, 37).FillPattern = PatternStyle.Solid;
                SP.Cell(i, 37).AlignmentHorizontal = AlignmentHorizontal.Centered;
                SP.Cell(i, 37).AlignmentVertical = AlignmentVertical.Centered;
                SP.Cell(i, 37).RightBorderStyle = LineStyle.Thin;

                for (int j = 38; j <= 39; j++)
                {
                    SP.Cell(i, j).FillPattern = PatternStyle.Solid;
                    SP.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(102, 255, 255);
                    SP.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    SP.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                SP.Cell(i, 39).RightBorderStyle = LineStyle.Thin;

                for (int j = 40; j <= 41; j++)
                {
                    SP.Cell(i, j).FillPattern = PatternStyle.Solid;
                    SP.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(198, 224, 180);
                    SP.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    SP.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                SP.Cell(i, 41).RightBorderStyle = LineStyle.Thin;

                for (int j = 42; j <= 43; j++)
                {
                    SP.Cell(i, j).FillPattern = PatternStyle.Solid;
                    SP.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(255, 242, 204);
                    SP.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    SP.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                SP.Cell(i, 43).RightBorderStyle = LineStyle.Thin;

                for (int j = 44; j <= 45; j++)
                {
                    SP.Cell(i, j).FillPattern = PatternStyle.Solid;
                    SP.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(102, 255, 255);
                    SP.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    SP.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                SP.Cell(i, 45).RightBorderStyle = LineStyle.Thin;

                for (int j = 46; j <= 47; j++)
                {
                    SP.Cell(i, j).FillPattern = PatternStyle.Solid;
                    SP.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(198, 224, 180);
                    SP.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    SP.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                SP.Cell(i, 47).RightBorderStyle = LineStyle.Thin;

                for (int j = 48; j <= 50; j++)
                {
                    SP.Cell(i, j).FillPattern = PatternStyle.Solid;
                    SP.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(252, 228, 214);
                    SP.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    SP.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                SP.Cell(i, 50).RightBorderStyle = LineStyle.Thin;

                for (int j = 51; j <= 53; j++)
                {
                    SP.Cell(i, j).FillPattern = PatternStyle.Solid;
                    SP.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(204, 204, 255);
                    SP.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    SP.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                SP.Cell(i, 53).RightBorderStyle = LineStyle.Thin;

            }

            /////////// TLL /////////////////////

            int day_TLL = 1;

            for (int i = 5; i < broj_denovi + 5; i++)
            {
                DateTime currentDate = new DateTime(godina, mesec, day_TLL);

                TLL.Cell(i, 0).Value = currentDate.ToString("dd-MM-yyyy");
                TLL.Cell(i, 0).RightBorderStyle = LineStyle.Thin;
                day_TLL++;

                for (int j = 1; j <= 10; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(176, 137, 255);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    TLL.Cell(i, j).RightBorderStyle = LineStyle.Thin;
                }


                for (int j = 11; j <= 16; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(248, 203, 173);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }

                TLL.Cell(i, 16).RightBorderStyle = LineStyle.Thin;
                TLL.Cell(i, 12).RightBorderStyle = LineStyle.Thin;
                TLL.Cell(i, 14).RightBorderStyle = LineStyle.Thin;

                for (int j = 17; j <= 19; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(221, 235, 247);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    TLL.Cell(i, j).RightBorderStyle = LineStyle.Thin;
                }


                for (int j = 20; j <= 22; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(128, 128, 128);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    TLL.Cell(i, j).RightBorderStyle = LineStyle.Thin;
                }


                for (int j = 23; j <= 25; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(221, 235, 247);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    TLL.Cell(i, j).RightBorderStyle = LineStyle.Thin;
                }


                for (int j = 26; j <= 28; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(128, 128, 128);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    TLL.Cell(i, j).RightBorderStyle = LineStyle.Thin;
                }


                for (int j = 29; j <= 30; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(221, 235, 247);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    TLL.Cell(i, j).RightBorderStyle = LineStyle.Thin;
                }


                for (int j = 31; j <= 36; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(128, 128, 128);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                TLL.Cell(i, 36).RightBorderStyle = LineStyle.Thin;
                TLL.Cell(i, 32).RightBorderStyle = LineStyle.Thin;
                TLL.Cell(i, 34).RightBorderStyle = LineStyle.Thin;

                for (int j = 37; j <= 38; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(169, 208, 142);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;

                }
                TLL.Cell(i, 38).RightBorderStyle = LineStyle.Thin;

                for (int j = 39; j <= 40; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(189, 215, 238);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;

                }
                TLL.Cell(i, 40).RightBorderStyle = LineStyle.Thin;

                for (int j = 41; j <= 42; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(226, 239, 218);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;

                }
                TLL.Cell(i, 42).RightBorderStyle = LineStyle.Thin;

                for (int j = 43; j <= 44; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(169, 208, 142);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    TLL.Cell(i, j).RightBorderStyle = LineStyle.Thin;

                }

                for (int j = 45; j <= 46; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(189, 215, 238);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    TLL.Cell(i, j).RightBorderStyle = LineStyle.Thin;

                }

                for (int j = 47; j <= 48; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(226, 239, 218);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    TLL.Cell(i, j).RightBorderStyle = LineStyle.Thin;

                }
                for (int j = 49; j <= 51; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(252, 228, 214);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    TLL.Cell(i, j).RightBorderStyle = LineStyle.Thin;

                }

                for (int j = 52; j <= 54; j++)
                {
                    TLL.Cell(i, j).FillPattern = PatternStyle.Solid;
                    TLL.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(221, 235, 247);
                    TLL.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    TLL.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    TLL.Cell(i, j).RightBorderStyle = LineStyle.Thin;

                }
            }

            ////////// Prepainting //////////

            int day_prepainting = 1;

            for (int i = 5; i < broj_denovi + 5; i++)
            {
                DateTime currentDate = new DateTime(godina, mesec, day_prepainting);

                Prepainting.Cell(i, 0).Value = currentDate.ToString("dd-MM-yyyy");
                day_prepainting++;
                Prepainting.Cell(i, 0).RightBorderStyle = LineStyle.Thin;

                for (int j = 1; j <= 3; j++)
                {
                    Prepainting.Cell(i, j).FillPattern = PatternStyle.Solid;
                    Prepainting.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(176, 137, 255);
                    Prepainting.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    Prepainting.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    Prepainting.Cell(i, j).RightBorderStyle = LineStyle.Thin;
                }

                for (int j = 4; j <= 7; j++)
                {
                    Prepainting.Cell(i, j).FillPattern = PatternStyle.Solid;
                    Prepainting.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(221, 235, 247);
                    Prepainting.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    Prepainting.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                Prepainting.Cell(i, 7).RightBorderStyle = LineStyle.Thin;
                Prepainting.Cell(i, 5).RightBorderStyle = LineStyle.Thin;

                for (int j = 8; j <= 9; j++)
                {
                    Prepainting.Cell(i, j).FillPattern = PatternStyle.Solid;
                    Prepainting.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(0, 176, 80);
                    Prepainting.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    Prepainting.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                Prepainting.Cell(i, 9).RightBorderStyle = LineStyle.Thin;

                Prepainting.Cell(i, 10).FillPattern = PatternStyle.Solid;
                Prepainting.Cell(i, 10).FillPatternForeColor = System.Drawing.Color.FromArgb(252, 228, 214);
                Prepainting.Cell(i, 10).AlignmentHorizontal = AlignmentHorizontal.Centered;
                Prepainting.Cell(i, 10).AlignmentVertical = AlignmentVertical.Centered;

                Prepainting.Cell(i, 11).FillPattern = PatternStyle.Solid;
                Prepainting.Cell(i, 11).FillPatternForeColor = System.Drawing.Color.FromArgb(155, 194, 230);
                Prepainting.Cell(i, 11).AlignmentHorizontal = AlignmentHorizontal.Centered;
                Prepainting.Cell(i, 11).AlignmentVertical = AlignmentVertical.Centered;
                Prepainting.Cell(i, 11).RightBorderStyle = LineStyle.Thin;
            }


            //////// Stranichen obrez /////////

            int day_stranichen_obrez = 1;

            for (int i = 5; i < broj_denovi + 5; i++)
            {
                DateTime currentDate = new DateTime(godina, mesec, day_stranichen_obrez);

                StranicenObrez.Cell(i, 0).Value = currentDate.ToString("dd-MM-yyyy");
                day_stranichen_obrez++;
                StranicenObrez.Cell(i, 0).RightBorderStyle = LineStyle.Thin;

                for (int j = 1; j <= 10; j++)
                {
                    StranicenObrez.Cell(i, j).FillPattern = PatternStyle.Solid;
                    StranicenObrez.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(176, 137, 255);
                    StranicenObrez.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    StranicenObrez.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                StranicenObrez.Cell(i, 10).RightBorderStyle = LineStyle.Thin;

                for (int j = 11; j <= 16; j++)
                {
                    StranicenObrez.Cell(i, j).FillPattern = PatternStyle.Solid;
                    StranicenObrez.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(251, 228, 213);
                    StranicenObrez.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    StranicenObrez.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                StranicenObrez.Cell(i, 16).RightBorderStyle = LineStyle.Thin;

                for (int j = 17; j <= 18; j++)
                {
                    StranicenObrez.Cell(i, j).FillPattern = PatternStyle.Solid;
                    StranicenObrez.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(168, 208, 142);
                    StranicenObrez.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    StranicenObrez.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                StranicenObrez.Cell(i, 18).RightBorderStyle = LineStyle.Thin;

                for (int j = 19; j <= 20; j++)
                {
                    StranicenObrez.Cell(i, j).FillPattern = PatternStyle.Solid;
                    StranicenObrez.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(156, 195, 230);
                    StranicenObrez.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    StranicenObrez.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                StranicenObrez.Cell(i, 20).RightBorderStyle = LineStyle.Thin;

                for (int j = 21; j <= 23; j++)
                {
                    StranicenObrez.Cell(i, j).FillPattern = PatternStyle.Solid;
                    StranicenObrez.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(197, 90, 17);
                    StranicenObrez.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    StranicenObrez.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                    StranicenObrez.Cell(i, j).RightBorderStyle = LineStyle.Thin;
                }

                for (int j = 24; j <= 25; j++)
                {
                    StranicenObrez.Cell(i, j).FillPattern = PatternStyle.Solid;
                    StranicenObrez.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(251, 228, 213);
                    StranicenObrez.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    StranicenObrez.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                for (int j = 26; j <= 27; j++)
                {
                    StranicenObrez.Cell(i, j).FillPattern = PatternStyle.Solid;
                    StranicenObrez.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(217, 226, 243);
                    StranicenObrez.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    StranicenObrez.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }
                StranicenObrez.Cell(i, 27).RightBorderStyle = LineStyle.Thin;
            }


            //////////////// Packed Recieved ////////////////////

            int day_Packed_Recieved = 1;
            for (int i = 6; i < broj_denovi + 6; i++)
            {
                DateTime currentDate = new DateTime(godina, mesec, day_Packed_Recieved);

                PackedRecievedWH.Cell(i, 0).Value = currentDate.ToString("dd-MM-yyyy");
                day_Packed_Recieved++;
                PackedRecievedWH.Cell(i, 0).RightBorderStyle = LineStyle.Thin;

                for (int j = 1; j <= 35; j++)
                {
                    PackedRecievedWH.Cell(i, j).FillPattern = PatternStyle.Solid;
                    PackedRecievedWH.Cell(i, j).FillPatternForeColor = System.Drawing.Color.FromArgb(204, 153, 255);
                    PackedRecievedWH.Cell(i, j).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    PackedRecievedWH.Cell(i, j).AlignmentVertical = AlignmentVertical.Centered;
                }

                PackedRecievedWH.Cell(i, 3).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 4).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 7).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 9).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 11).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 13).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 14).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 15).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 16).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 20).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 26).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 28).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 29).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 34).RightBorderStyle = LineStyle.Thin;
                PackedRecievedWH.Cell(i, 35).RightBorderStyle = LineStyle.Thin;
            }


            //MessageBox.Show("Formatira kelii");


            /////////////////////////////////// Prekinati koturi - 55, 54, 57, 6, 61 //////////////////////////////////////////////////////////////////////

            string serija;
            string preth_serija;
            string preth_operacija;
            string preth_preth_operacija;
            string glavna_operacija;
            string prekinat_kotur_operacija;
            DateTime datumPrekinatKotur;
            bool pronajden = false;


            for (int row = 3; row <= MetalBalance.UsedRangeRowMax - 1; row++)
            {
                if (MetalBalance.Cell(row, 0).ValueAsString == "23" || MetalBalance.Cell(row, 0).ValueAsString == "41" || MetalBalance.Cell(row, 0).ValueAsString == "6" || MetalBalance.Cell(row, 0).ValueAsString == "49" ||
                    MetalBalance.Cell(row, 0).ValueAsString == "50" || MetalBalance.Cell(row, 0).ValueAsString == "63" || MetalBalance.Cell(row, 0).ValueAsString == "2" || MetalBalance.Cell(row, 0).ValueAsString == "40" ||
                    MetalBalance.Cell(row, 0).ValueAsString == "24" || MetalBalance.Cell(row, 0).ValueAsString == "46" || MetalBalance.Cell(row, 0).ValueAsString == "25")
                {

                    if (MetalBalance.Cell(row, 5).ValueAsString == "54" || MetalBalance.Cell(row, 5).ValueAsString == "55" || MetalBalance.Cell(row, 5).ValueAsString == "56" || MetalBalance.Cell(row, 5).ValueAsString == "57" || Convert.ToString(MetalBalance.Cell(row, 5)) == "6" || MetalBalance.Cell(row, 5).ValueAsString == "61" || MetalBalance.Cell(row, 5).ValueAsString == "7")
                    {
                        prekinat_kotur_operacija = MetalBalance.Cell(row, 5).ValueAsString;
                        serija = MetalBalance.Cell(row, 3).ValueAsString;
                        preth_serija = serija;
                        glavna_operacija = MetalBalance.Cell(row, 0).ValueAsString;
                        datumPrekinatKotur = MetalBalance.Cell(row, 2).ValueAsDateTime;
                        pronajden = false;

                        //////// Dali kako glavna operacija vo Metal Balance out of Operation kje go najdam prekinatiot kotur //////////////////////////////////////////////////////////////////
                        for (int i = MetalBalanceOutOfOperation.UsedRangeRowMax - 1; i >= 3; i--)
                        {

                            if (serija == MetalBalanceOutOfOperation.Cell(i, 4).ValueAsString && MetalBalanceOutOfOperation.Cell(i, 0).ValueAsString == prekinat_kotur_operacija) /// prvo proveruvam dali postoi red so glavna operacija prekinat kotur za samo da ja proveram prethodnata
                            {
                                preth_operacija = MetalBalanceOutOfOperation.Cell(i, 10).ValueAsString;
                                if (glavna_operacija == "23" && (preth_operacija == "21" || preth_operacija == "2" || preth_operacija == "41" || preth_operacija == "49" || preth_operacija == "50" || preth_operacija == "25" || preth_operacija == "251"))
                                {
                                    MetalBalance.Cell(row, 5).Value = preth_operacija;
                                    MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                    MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                    pronajden = true;
                                    break;
                                }
                                else if (MetalBalanceOutOfOperation.Cell(row, 5).ValueAsString != "6" && MetalBalanceOutOfOperation.Cell(row, 5).ValueAsString != "61" && glavna_operacija == "40" && (preth_operacija == "23" || preth_operacija == "40" || preth_operacija == "50" || preth_operacija == "49" || preth_operacija == "2" || preth_operacija == "41" || preth_operacija == "25"))
                                {
                                    MetalBalance.Cell(row, 5).Value = preth_operacija;
                                    MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                    MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                    pronajden = true;
                                    break;
                                }
                                else if ((glavna_operacija == "2" || glavna_operacija == "49" || glavna_operacija == "45" || (glavna_operacija == "50" && MetalBalance.Cell(row, 9).ValueAsString == "230")) && (preth_operacija == "21" || preth_operacija == "23" || preth_operacija == "40" || preth_operacija == "251" || preth_operacija == "25"))
                                {
                                    MetalBalance.Cell(row, 5).Value = preth_operacija;
                                    MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                    MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                    pronajden = true;
                                    break;
                                }
                                else if ((glavna_operacija == "41" || (glavna_operacija == "50" && MetalBalance.Cell(row, 9).ValueAsString == "240")) && (preth_operacija == "40" || preth_operacija == "23" || preth_operacija == "251" || preth_operacija == "25" || preth_operacija == "41" || preth_operacija == "50" || preth_operacija == "2" || preth_operacija == "49"))
                                {
                                    MetalBalance.Cell(row, 5).Value = preth_operacija;
                                    MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                    MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                    pronajden = true;
                                    break;
                                }
                                else if ((glavna_operacija == "24" || glavna_operacija == "46") && (preth_operacija == "21" || preth_operacija == "2" || preth_operacija == "41"))
                                {
                                    MetalBalance.Cell(row, 5).Value = preth_operacija;
                                    MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                    MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                    pronajden = true;
                                    break;
                                }
                                else if (glavna_operacija == "25" && (preth_operacija == "2" || preth_operacija == "49" || preth_operacija == "41" || preth_operacija == "21" || preth_operacija == "23" || preth_operacija == "40"))
                                {
                                    MetalBalance.Cell(row, 5).Value = preth_operacija;
                                    MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                    MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                    pronajden = true;
                                    break;
                                }


                            }

                        }
                        if (pronajden == true)
                        {
                            continue;
                        }
                        preth_serija = serija;
                        if (serija.Contains('/'))
                        {
                            string[] parts = serija.Split('/');
                            if (parts.Length == 2)
                            {
                                string numberPart = parts[0];
                                string seriesPart = parts[1];


                                if (seriesPart.Length > 1)
                                {
                                    seriesPart = seriesPart.Substring(0, seriesPart.Length - 1);
                                    preth_serija = $"{numberPart}/{seriesPart}";
                                }
                                else if (seriesPart.Length == 1)
                                {
                                    preth_serija = numberPart;
                                }
                            }
                        }
                        while (preth_serija.Length >= 7)
                        {
                            for (int i = MetalBalanceOutOfOperation.UsedRangeRowMax - 1; i >= 3; i--)
                            {
                                if (preth_serija == MetalBalanceOutOfOperation.Cell(i, 3).ValueAsString && MetalBalanceOutOfOperation.Cell(i, 2).ValueAsDateTime <= datumPrekinatKotur && MetalBalanceOutOfOperation.Cell(i, 0).ValueAsString == prekinat_kotur_operacija) /// go naogjam koturot spored prethodna serija no isto taka vazhen mi e datumot i dokolku kako glavna go najdam prekinatiot kotur
                                {
                                    //if (MetalBalanceOutOfOperation.Cell(i, 3).ValueAsString == MetalBalanceOutOfOperation.Cell(i - 1, 3).ValueAsString && MetalBalanceOutOfOperation.Cell(i, 2).ValueAsDateTime == MetalBalanceOutOfOperation.Cell(i - 1, 2).ValueAsDateTime && (MetalBalanceOutOfOperation.Cell(i, 0).ValueAsString != MetalBalanceOutOfOperation.Cell(i - 1, 0).ValueAsString || MetalBalanceOutOfOperation.Cell(i, 10).ValueAsString != MetalBalanceOutOfOperation.Cell(i - 1, 10).ValueAsString)) // dokolku nekoj kotur vo ist den pominal na dve ili povekje linii no ostanal nepromenet
                                    //{
                                    //    MetalBalance.Cell(row, 5).FillPatternForeColor = Color.LightBlue;
                                    //    MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                    //    pronajden = true;
                                    //    break;
                                    //}
                                    preth_operacija = MetalBalanceOutOfOperation.Cell(i, 10).ValueAsString;
                                    if (glavna_operacija == "23" && (preth_operacija == "21" || preth_operacija == "2" || preth_operacija == "41" || preth_operacija == "49" || preth_operacija == "50" || preth_operacija == "25" || preth_operacija == "251"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if (MetalBalanceOutOfOperation.Cell(row, 5).ValueAsString != "6" && MetalBalanceOutOfOperation.Cell(row, 5).ValueAsString != "61" && glavna_operacija == "40" && (preth_operacija == "23" || preth_operacija == "40" || preth_operacija == "50" || preth_operacija == "49" || preth_operacija == "2" || preth_operacija == "41" || preth_operacija == "25"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if ((glavna_operacija == "2" || glavna_operacija == "49" || glavna_operacija == "45" || (glavna_operacija == "50" && MetalBalance.Cell(row, 9).ValueAsString == "230")) && (preth_operacija == "21" || preth_operacija == "23" || preth_operacija == "40" || preth_operacija == "251" || preth_operacija == "25"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if ((glavna_operacija == "41" || (glavna_operacija == "50" && MetalBalance.Cell(row, 9).ValueAsString == "240")) && (preth_operacija == "40" || preth_operacija == "23" || preth_operacija == "251" || preth_operacija == "25" || preth_operacija == "41" || preth_operacija == "50" || preth_operacija == "2" || preth_operacija == "49"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if ((glavna_operacija == "24" || glavna_operacija == "46") && (preth_operacija == "21" || preth_operacija == "2" || preth_operacija == "41"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if (glavna_operacija == "25" && (preth_operacija == "2" || preth_operacija == "49" || preth_operacija == "41" || preth_operacija == "21" || preth_operacija == "23" || preth_operacija == "40"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                }

                                //if (preth_serija == MetalBalanceOutOfOperation.Cell(i, 4).ValueAsString && MetalBalanceOutOfOperation.Cell(i, 2).ValueAsDateTime <= datumPrekinatKotur) /// go naogjam koturot spored prethodna serija no isto taka vazhen mi e datumot
                                //{
                                //    if ( MetalBalanceOutOfOperation.Cell(i, 3).ValueAsString == MetalBalanceOutOfOperation.Cell(i-1, 3).ValueAsString && MetalBalanceOutOfOperation.Cell(i, 2).ValueAsDateTime == MetalBalanceOutOfOperation.Cell(i-1, 2).ValueAsDateTime && (MetalBalanceOutOfOperation.Cell(i, 0).ValueAsString != MetalBalanceOutOfOperation.Cell(i-1,0).ValueAsString || MetalBalanceOutOfOperation.Cell(i, 10).ValueAsString != MetalBalanceOutOfOperation.Cell(i - 1, 10).ValueAsString)) // dokolku nekoj kotur vo ist den pominal na dve ili povekje linii no ostanal nepromenet
                                //    {
                                //        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.LightBlue;
                                //        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                //        pronajden = true;
                                //        break;
                                //    }
                                //    preth_operacija = MetalBalanceOutOfOperation.Cell(i, 0).ValueAsString;
                                //    if (glavna_operacija == "23" && (preth_operacija == "21" || preth_operacija == "2" || preth_operacija == "41" || preth_operacija == "49" || preth_operacija == "50" || preth_operacija == "25" || preth_operacija == "251"))
                                //    {
                                //        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                //        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                //        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                //        pronajden = true;
                                //        break;
                                //    }
                                //    else if (MetalBalanceOutOfOperation.Cell(row, 5).ValueAsString != "6" && MetalBalanceOutOfOperation.Cell(row, 5).ValueAsString != "61" && glavna_operacija == "40" && (preth_operacija == "23" || preth_operacija == "40" || preth_operacija == "50" || preth_operacija == "49" || preth_operacija == "2" || preth_operacija == "41" || preth_operacija == "25"))
                                //    {
                                //        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                //        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                //        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                //        pronajden = true;
                                //        break;
                                //    }
                                //    else if ((glavna_operacija == "2" || glavna_operacija == "49" || glavna_operacija == "45" || (glavna_operacija == "50" && MetalBalance.Cell(row, 9).ValueAsString == "230")) && (preth_operacija == "21" || preth_operacija == "23" || preth_operacija == "40" || preth_operacija == "251" || preth_operacija == "25"))
                                //    {
                                //        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                //        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                //        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                //        pronajden = true;
                                //        break;
                                //    }
                                //    else if ((glavna_operacija == "41" || (glavna_operacija == "50" && MetalBalance.Cell(row, 9).ValueAsString == "240")) && (preth_operacija == "40" || preth_operacija == "23" || preth_operacija == "251" || preth_operacija == "25" || preth_operacija == "41" || preth_operacija == "50" || preth_operacija == "2" || preth_operacija == "49"))
                                //    {
                                //        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                //        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                //        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                //        pronajden = true;
                                //        break;
                                //    }
                                //    else if ((glavna_operacija == "24" || glavna_operacija == "46") && (preth_operacija == "21" || preth_operacija == "2" || preth_operacija == "41"))
                                //    {
                                //        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                //        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                //        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                //        pronajden = true;
                                //        break;
                                //    }
                                //    else if (glavna_operacija == "25" && (preth_operacija == "2" || preth_operacija == "49" || preth_operacija == "41" || preth_operacija == "21" || preth_operacija == "23" || preth_operacija == "40"))
                                //    {
                                //        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                //        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                //        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                //        pronajden = true;
                                //        break;
                                //    }
                                //}

                            }
                            if (pronajden == true)
                            {
                                break;
                            }
                            for (int i = MetalBalanceOutOfOperation.UsedRangeRowMax - 1; i >=3; i--)
                            {
                                if (preth_serija == MetalBalanceOutOfOperation.Cell(i, 3).ValueAsString && MetalBalanceOutOfOperation.Cell(i, 2).ValueAsDateTime <= datumPrekinatKotur) /// go naogjam koturot spored prethodna serija no isto taka vazhen mi e datumot
                                {
                                    if (MetalBalanceOutOfOperation.Cell(i, 3).ValueAsString == MetalBalanceOutOfOperation.Cell(i - 1, 3).ValueAsString && MetalBalanceOutOfOperation.Cell(i, 2).ValueAsDateTime == MetalBalanceOutOfOperation.Cell(i - 1, 2).ValueAsDateTime && (MetalBalanceOutOfOperation.Cell(i, 0).ValueAsString != MetalBalanceOutOfOperation.Cell(i - 1, 0).ValueAsString || MetalBalanceOutOfOperation.Cell(i, 10).ValueAsString != MetalBalanceOutOfOperation.Cell(i - 1, 10).ValueAsString)) // dokolku nekoj kotur vo ist den pominal na dve ili povekje linii no ostanal nepromenet
                                    {
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.LightBlue;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    preth_operacija = MetalBalanceOutOfOperation.Cell(i, 10).ValueAsString;
                                    if (glavna_operacija == "23" && (preth_operacija == "21" || preth_operacija == "2" || preth_operacija == "41" || preth_operacija == "49" || preth_operacija == "50" || preth_operacija == "25" || preth_operacija == "251"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if (MetalBalanceOutOfOperation.Cell(row, 5).ValueAsString != "6" && MetalBalanceOutOfOperation.Cell(row, 5).ValueAsString != "61" && glavna_operacija == "40" && (preth_operacija == "23" || preth_operacija == "40" || preth_operacija == "50" || preth_operacija == "49" || preth_operacija == "2" || preth_operacija == "41" || preth_operacija == "25"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if ((glavna_operacija == "2" || glavna_operacija == "49" || glavna_operacija == "45" || (glavna_operacija == "50" && MetalBalance.Cell(row, 9).ValueAsString == "230")) && (preth_operacija == "21" || preth_operacija == "23" || preth_operacija == "40" || preth_operacija == "251" || preth_operacija == "25"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if ((glavna_operacija == "41" || (glavna_operacija == "50" && MetalBalance.Cell(row, 9).ValueAsString == "240")) && (preth_operacija == "40" || preth_operacija == "23" || preth_operacija == "251" || preth_operacija == "25" || preth_operacija == "41" || preth_operacija == "50" || preth_operacija == "2" || preth_operacija == "49"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if ((glavna_operacija == "24" || glavna_operacija == "46") && (preth_operacija == "21" || preth_operacija == "2" || preth_operacija == "41"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if (glavna_operacija == "25" && (preth_operacija == "2" || preth_operacija == "49" || preth_operacija == "41" || preth_operacija == "21" || preth_operacija == "23" || preth_operacija == "40"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                }
                            }
                            if (pronajden == true)
                            {
                                break;
                            }
                            for (int i = MetalBalanceOutOfOperation.UsedRangeRowMax - 1; i >= 3; i--)
                            {
                                if (preth_serija == MetalBalanceOutOfOperation.Cell(i, 3).ValueAsString && MetalBalanceOutOfOperation.Cell(i, 2).ValueAsDateTime <= datumPrekinatKotur) /// go naogjam koturot spored prethodna serija no isto taka vazhen mi e datumot
                                {
                                    if (MetalBalanceOutOfOperation.Cell(i, 3).ValueAsString == MetalBalanceOutOfOperation.Cell(i - 1, 3).ValueAsString && MetalBalanceOutOfOperation.Cell(i, 2).ValueAsDateTime == MetalBalanceOutOfOperation.Cell(i - 1, 2).ValueAsDateTime && (MetalBalanceOutOfOperation.Cell(i, 0).ValueAsString != MetalBalanceOutOfOperation.Cell(i - 1, 0).ValueAsString || MetalBalanceOutOfOperation.Cell(i, 10).ValueAsString != MetalBalanceOutOfOperation.Cell(i - 1, 10).ValueAsString)) // dokolku nekoj kotur vo ist den pominal na dve ili povekje linii no ostanal nepromenet
                                    {
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.LightBlue;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    preth_preth_operacija = MetalBalanceOutOfOperation.Cell(i, 0).ValueAsString;
                                    if (glavna_operacija == "23" && (preth_preth_operacija == "21" || preth_preth_operacija == "2" || preth_preth_operacija == "41" || preth_preth_operacija == "49" || preth_preth_operacija == "50" || preth_preth_operacija == "25" || preth_preth_operacija == "251"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if (MetalBalanceOutOfOperation.Cell(row, 5).ValueAsString != "6" && MetalBalanceOutOfOperation.Cell(row, 5).ValueAsString != "61" && glavna_operacija == "40" && (preth_preth_operacija == "23" || preth_preth_operacija == "40" || preth_preth_operacija == "50" || preth_preth_operacija == "49" || preth_preth_operacija == "2" || preth_preth_operacija == "41" || preth_preth_operacija == "25"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if ((glavna_operacija == "2" || glavna_operacija == "49" || glavna_operacija == "45" || (glavna_operacija == "50" && MetalBalance.Cell(row, 9).ValueAsString == "230")) && (preth_preth_operacija == "21" || preth_preth_operacija == "23" || preth_preth_operacija == "40" || preth_preth_operacija == "251" || preth_preth_operacija == "25"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if ((glavna_operacija == "41" || (glavna_operacija == "50" && MetalBalance.Cell(row, 9).ValueAsString == "240")) && (preth_preth_operacija == "40" || preth_preth_operacija == "23" || preth_preth_operacija == "251" || preth_preth_operacija == "25" || preth_preth_operacija == "41" || preth_preth_operacija == "50" || preth_preth_operacija == "2" || preth_preth_operacija == "49"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if ((glavna_operacija == "24" || glavna_operacija == "46") && (preth_preth_operacija == "21" || preth_preth_operacija == "2" || preth_preth_operacija == "41"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }
                                    else if (glavna_operacija == "25" && (preth_preth_operacija == "2" || preth_preth_operacija == "49" || preth_preth_operacija == "41" || preth_preth_operacija == "21" || preth_preth_operacija == "23" || preth_preth_operacija == "40"))
                                    {
                                        MetalBalance.Cell(row, 5).Value = preth_preth_operacija;
                                        MetalBalance.Cell(row, 5).FillPatternForeColor = Color.Gray;
                                        MetalBalance.Cell(row, 5).FillPattern = PatternStyle.Solid;
                                        pronajden = true;
                                        break;
                                    }

                                }

                            }
                            if (pronajden == true)
                            {
                                break;
                            }
                            else
                            {
                                if (preth_serija.Contains('/'))
                                {
                                    string[] parts = preth_serija.Split('/');
                                    if (parts.Length == 2)
                                    {
                                        string numberPart = parts[0];
                                        string seriesPart = parts[1];


                                        if (seriesPart.Length > 1)
                                        {
                                            seriesPart = seriesPart.Substring(0, seriesPart.Length - 1);
                                            preth_serija = $"{numberPart}/{seriesPart}";
                                        }
                                        else if (seriesPart.Length == 1)
                                        {
                                            preth_serija = numberPart;
                                        }
                                    }
                                }
                                else
                                    preth_serija = preth_serija.Substring(0, preth_serija.Length - 1);


                            }


                        }
                    }
                }
            }

            //MessageBox.Show("Reshava prekinati koturi");








            DateTime datumProverka;
            DateTime datum;

            datumProverka = MetalBalance.Cell(3, 2).ValueAsDateTime;



            ///////////////////////////////////// HDG ///////////////////////////////////////
            double pocink_otpad_vlez = 0;
            double pocink_otpad_izlez = 0;

            //////////////////////////////////// SP ///////////////////////////////////////////////////////////////////

            //////////// glavna operacija 23 ///////////////////
            double dresiren_pocinkalna_230_vlez = 0;
            double dresiren_pocinkalna_240_vlez = 0;
            double dresiren_ramnalka_230_vlez = 0;
            double dresiren_ramnalka_240_vlez = 0;
            double dresiren_stranichen_obrez_230_vlez = 0;
            double dresiren_stranichen_obrez_240_vlez = 0;
            double dresiren_230_izlez = 0;
            double dresiren_240_izlez = 0;
            /////////// glavna operacija 40 //////////////////////
            double povt_dresiren_dresiren_povt_dresiren_230_vlez = 0;
            double povt_dresiren_dresiren_povt_dresiren_240_vlez = 0;
            double povt_dresiren_dresiren_povt_dresiren_230_izlez = 0;
            double povt_dresiren_dresiren_povt_dresiren_240_izlez = 0;
            double povt_dresiren_obrez_ramnenje_240_vlez = 0;
            double povt_dresiren_obrez_ramnenje_230_vlez = 0;
            double povt_dresiren_stranichen_obrez_230_vlez = 0;
            double povt_dresiren_stranichen_obrez_240_vlez = 0;
            double povt_dresiren_pocinkuvanje_240_vlez = 0;
            double povt_dresiren_pocinkuvanje_230_vlez = 0;
            double povt_dresiren_korekcija_230_vlez = 0;
            double povt_dresiren_korekcija_240_vlez = 0;
            double povt_dresiren_230_izlez = 0;
            double povt_dresiren_240_izlez = 0;

            /////////////////////////////////////////// TLL //////////////////////////////////////////////////////

            ////////// glavna operacija 2 49 50 ////////////////////////////
            double ramn_korek_obrez_pocinkalna_240_vlez = 0;
            double ramn_korek_obrez_pocinkalna_230_vlez = 0;
            double ramn_korek_obrez_dresiren_240_vlez = 0;
            double ramn_korek_obrez_dresiren_230_vlez = 0;
            double ramn_korek_obrez_stranichen_obrez_240_vlez = 0;
            double ramn_korek_obrez_stranichen_obrez_230_vlez = 0;
            double ramn_korek_obrez_240_izlez = 0;
            double ramn_korek_obrez_230_izlez = 0;
            //////////// glavna operacija povtorno ramnenje, obrez TLL ////////////
            double potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_240_vlez = 0;
            double potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_240_izlez = 0;
            double potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_230_vlez = 0;
            double potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_230_izlez = 0;
            double potrv_ramnenje_obrez_TLL_dresiren_240_vlez = 0;
            double potrv_ramnenje_obrez_TLL_dresiren_230_vlez = 0;
            double potrv_ramnenje_obrez_TLL_stranichen_obrez_240_vlez = 0;
            double potrv_ramnenje_obrez_TLL_stranichen_obrez_230_vlez = 0;
            double potrv_ramnenje_obrez_TLL_pocinkalna_240_vlez = 0;
            double potrv_ramnenje_obrez_TLL_pocinkalna_230_vlez = 0;
            double potrv_ramnenje_obrez_TLL_240_izlez = 0;
            double potrv_ramnenje_obrez_TLL_230_izlez = 0;

            /////////////////////////////////// Prepainting ///////////////////////////////////////////////////////////

            /////////// glavna operacija 24 46 /////////////////////////////////////////
            double plast_otpad_plast_pocinkuvanje_vlez = 0;
            double plast_otpad_plast_ramnenje_povtr_ramnenje_vlez = 0;
            double plast_otpad_plast_izlez = 0;

            ////////////// glavna operacija 38 ////////////////////////////////////
            double prefarbuvanje_vlez = 0;
            double prefarbuvanje_izlez = 0;

            ////////// glavna operacija 48  60 /////////////////////////////////
            double korek_PPG_spoen_kotur_plast_premotuvanje_PPG_vlez = 0;
            double korek_PPG_spoen_kotur_plast_premotuvanje_PPG_izlez = 0;

            //////////////////////////////// Stranichen obrez ////////////////////////////////////////////////////////////

            /////////////////////// glavna operacija 25 //////////////////////////////
            double stranichen_obrez_TLL_230_vlez = 0;
            double stranichen_obrez_TLL_240_vlez = 0;
            double stranichen_obrez_pocinkuvanje_vlez = 0;
            double stranichen_obrez_dresiren_povt_dresiren_230_vlez = 0;
            double stranichen_obrez_dresiren_povt_dresiren_240_vlez = 0;
            double stranichen_obrez_vlez = 0;
            double stranichen_obrez_izlez = 0;

            //////////////////// glavna operacija 6 61 ////////////////////////////////
            double korekcija_povtr_korekcija_230_vlez = 0;
            double korekcija_povtr_korekcija_230_izlez = 0;
            double korekcija_povtr_korekcija_240_vlez = 0;
            double korekcija_povtr_korekcija_240_izlez = 0;

            //if (Convert.ToString(worksheetMB.Cell(i, 2).Value) != "")
            //{



            DateTime prvDenMesec = new DateTime(godina, mesec, 1);
            DateTime poslDenMesec = new DateTime(godina, mesec, broj_denovi);
            Boolean resen_kotur = false;

            //MessageBox.Show("Prevzema datum od formata");


            int red = 3;
            for (DateTime den = prvDenMesec; den <= poslDenMesec; den = den.AddDays(1))
            {
                
                
                if (Convert.ToString(MetalBalance.Cell(red, 2).Value) != "")
                {
                    
                    datum = MetalBalance.Cell(red, 2).ValueAsDateTime;

                    while (den == datum)
                    {
                        resen_kotur = false;
                        //////////////////////////////////////////////////////////// HDG /////////////////////////////////////////////////////////////

                        if ((MetalBalance.Cell(red, 0).ValueAsString == "21" || MetalBalance.Cell(red, 0).ValueAsString == "44")) //&& MetalBalance.Cell(red, 5).ValueAsString == "")
                        {
                            if (MetalBalance.Cell(red, 5).ValueAsString != "")
                            {
                                MetalBalance.Cell(red, 5).FillPatternForeColor = Color.LightBlue;
                                MetalBalance.Cell(red, 5).FillPattern = PatternStyle.Solid;
                                //pocink_otpad_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                //pocink_otpad_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                //resen_kotur = true;
                            }
                            else
                            {
                                pocink_otpad_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                pocink_otpad_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;
                            }
                        }
                        ///////////////////////////////////////////////////////////// SP /////////////////////////////////////////////////////////////

                        //////////////////////////////////////////////////// Glavna operacija 23 ///////////////////////////////////////////////////////////

                        //MessageBox.Show(MetalBalance.Cell(red, 0).ValueAsString);
                        if (MetalBalance.Cell(red, 0).ValueAsString == "23")
                        {
                            //MessageBox.Show(MetalBalance.Cell(red, 9).ValueAsString);
                            // Prethodna operacija e pocinkalna
                            if (MetalBalance.Cell(red, 5).ValueAsString == "21" && MetalBalance.Cell(red, 9).ValueAsString == "230")
                            {
                                dresiren_pocinkalna_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                dresiren_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;
                            }
                            if (MetalBalance.Cell(red, 5).ValueAsString == "21" && MetalBalance.Cell(red, 9).ValueAsString == "240")
                            {
                                dresiren_pocinkalna_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                dresiren_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;
                            }

                            // Prethodna operacija e ramnalka
                            if ((MetalBalance.Cell(red, 5).ValueAsString == "41" || MetalBalance.Cell(red, 5).ValueAsString == "2" || MetalBalance.Cell(red, 5).ValueAsString == "50" || MetalBalance.Cell(red, 5).ValueAsString == "63" || MetalBalance.Cell(red, 5).ValueAsString == "49") && MetalBalance.Cell(red, 9).ValueAsString == "240")
                            {
                                dresiren_ramnalka_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                dresiren_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;

                            }

                            if ((MetalBalance.Cell(red, 5).ValueAsString == "41" || MetalBalance.Cell(red, 5).ValueAsString == "2" || MetalBalance.Cell(red, 5).ValueAsString == "50" || MetalBalance.Cell(red, 5).ValueAsString == "63" || MetalBalance.Cell(red, 5).ValueAsString == "49") && MetalBalance.Cell(red, 9).ValueAsString == "230")
                            {
                                dresiren_ramnalka_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                dresiren_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;

                            }

                            // Prethodna operacija e stranichen obrez ili povtorno stranichen obrez

                            if ((MetalBalance.Cell(red, 5).ValueAsString == "25" || MetalBalance.Cell(red, 5).ValueAsString == "251") && MetalBalance.Cell(red, 9).ValueAsString == "240")
                            {
                                dresiren_stranichen_obrez_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                dresiren_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;
                            }

                            if ((MetalBalance.Cell(red, 5).ValueAsString == "25" || MetalBalance.Cell(red, 5).ValueAsString == "251") && MetalBalance.Cell(red, 9).ValueAsString == "230")
                            {
                                dresiren_stranichen_obrez_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                dresiren_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;
                            }


                        }

                        /////////////////////////////// Glavna operacija 40 - Povtorno dresiren //////////////////////////////////////////////////////////////////////////////////

                        if (MetalBalance.Cell(red, 0).ValueAsString == "40")
                        {
                            // Prethodna operacija dresiranje ili povtorno dresiranje
                            if (MetalBalance.Cell(red, 5).ValueAsString == "40" || MetalBalance.Cell(red, 5).ValueAsString == "23")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    povt_dresiren_dresiren_povt_dresiren_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    povt_dresiren_dresiren_povt_dresiren_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    povt_dresiren_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }

                                else if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    povt_dresiren_dresiren_povt_dresiren_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    povt_dresiren_dresiren_povt_dresiren_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    povt_dresiren_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "50" || MetalBalance.Cell(red, 5).ValueAsString == "49" || MetalBalance.Cell(red, 5).ValueAsString == "2" || MetalBalance.Cell(red, 5).ValueAsString == "41" || MetalBalance.Cell(red, 5).ValueAsString == "63")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    povt_dresiren_obrez_ramnenje_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    povt_dresiren_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    povt_dresiren_obrez_ramnenje_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    povt_dresiren_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "25")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    povt_dresiren_stranichen_obrez_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    povt_dresiren_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }

                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    povt_dresiren_stranichen_obrez_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    povt_dresiren_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "21")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    povt_dresiren_pocinkuvanje_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    povt_dresiren_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }

                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    povt_dresiren_pocinkuvanje_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    povt_dresiren_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "6" || MetalBalance.Cell(red, 5).ValueAsString == "61")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    //povt_dresiren_korekcija_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    //povt_dresiren_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    //Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    //Color currentColor = cell.FillPatternForeColor;
                                    //bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    //if (!isGray)
                                    //{
                                    //    cell.FillPatternForeColor = Color.White;
                                    //    cell.FillPattern = PatternStyle.Solid;
                                    //}
                                    //resen_kotur = true;
                                }

                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    //povt_dresiren_korekcija_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    //povt_dresiren_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    //Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    //Color currentColor = cell.FillPatternForeColor;
                                    //bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    //if (!isGray)
                                    //{
                                    //    cell.FillPatternForeColor = Color.White;
                                    //    cell.FillPattern = PatternStyle.Solid;
                                    //}
                                    //resen_kotur = true;
                                }
                            }
                        }



                        /////////////////////////////////////////// TLL ////////////////////////////////////////////////////////////////


                        //////////////////////////////// Glavna operacija 2 49 50 45 /////////////////////////////////////////////////////
                        if (MetalBalance.Cell(red, 0).ValueAsString == "2" || MetalBalance.Cell(red, 0).ValueAsString == "49" || (MetalBalance.Cell(red, 0).ValueAsString == "50" && MetalBalance.Cell(red, 9).ValueAsString == "230") || MetalBalance.Cell(red, 0).ValueAsString == "45")
                        {
                            if (MetalBalance.Cell(red, 5).ValueAsString == "21")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    ramn_korek_obrez_pocinkalna_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    ramn_korek_obrez_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }

                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    ramn_korek_obrez_pocinkalna_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    ramn_korek_obrez_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "23" || MetalBalance.Cell(red, 5).ValueAsString == "40")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    ramn_korek_obrez_dresiren_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    ramn_korek_obrez_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }

                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    ramn_korek_obrez_dresiren_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    ramn_korek_obrez_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "25" || MetalBalance.Cell(red, 5).ValueAsString == "251")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    ramn_korek_obrez_stranichen_obrez_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    ramn_korek_obrez_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }

                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    ramn_korek_obrez_stranichen_obrez_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    ramn_korek_obrez_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }

                        }

                        /////////////////////////////// Glavna operacija 41 50 63////////////////////////////////////////////////////////
                        if (MetalBalance.Cell(red, 0).ValueAsString == "41" || (MetalBalance.Cell(red, 0).ValueAsString == "50" && MetalBalance.Cell(red, 9).ValueAsString == "240") || MetalBalance.Cell(red, 0).ValueAsString == "63")
                        {
                            if (MetalBalance.Cell(red, 5).ValueAsString == "41" || MetalBalance.Cell(red, 5).ValueAsString == "50" || MetalBalance.Cell(red, 5).ValueAsString == "2" || MetalBalance.Cell(red, 5).ValueAsString == "49")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "40" || MetalBalance.Cell(red, 5).ValueAsString == "23")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    potrv_ramnenje_obrez_TLL_dresiren_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    potrv_ramnenje_obrez_TLL_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }

                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    potrv_ramnenje_obrez_TLL_dresiren_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    potrv_ramnenje_obrez_TLL_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "25" || MetalBalance.Cell(red, 5).ValueAsString == "251")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    potrv_ramnenje_obrez_TLL_stranichen_obrez_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    potrv_ramnenje_obrez_TLL_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }

                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    potrv_ramnenje_obrez_TLL_stranichen_obrez_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    potrv_ramnenje_obrez_TLL_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "21")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    potrv_ramnenje_obrez_TLL_pocinkalna_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    potrv_ramnenje_obrez_TLL_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }

                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    potrv_ramnenje_obrez_TLL_pocinkalna_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    potrv_ramnenje_obrez_TLL_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }
                        }

                        ///////////////////////////////////////// Prepainting ///////////////////////////////////

                        /////////////////////////// Glavna operacija 24 46 //////////////////////////////////////////////////
                        if (MetalBalance.Cell(red, 0).ValueAsString == "24" || MetalBalance.Cell(red, 0).ValueAsString == "46")
                        {
                            if (MetalBalance.Cell(red, 5).ValueAsString == "21")
                            {
                                plast_otpad_plast_pocinkuvanje_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                plast_otpad_plast_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "2" || MetalBalance.Cell(red, 5).ValueAsString == "41" || MetalBalance.Cell(red, 5).ValueAsString == "60")
                            {
                                plast_otpad_plast_ramnenje_povtr_ramnenje_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                plast_otpad_plast_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;
                            }
                        }

                        ///////////////////// Glavna opercija 38 ////////////////////////////////////////////////////////////////
                        if (MetalBalance.Cell(red, 0).ValueAsString == "38")
                        {
                            prefarbuvanje_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                            prefarbuvanje_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                            Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                            Color currentColor = cell.FillPatternForeColor;
                            bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                            if (!isGray)
                            {
                                cell.FillPatternForeColor = Color.White;
                                cell.FillPattern = PatternStyle.Solid;
                            }
                            resen_kotur = true;
                        }

                        ///////////// Glavna operacija 48 67 60 ///////////////////////////////////////////////////////////////////
                        if (MetalBalance.Cell(red, 0).ValueAsString == "48" || MetalBalance.Cell(red, 0).ValueAsString == "67" || MetalBalance.Cell(red, 0).ValueAsString == "60")
                        {
                            korek_PPG_spoen_kotur_plast_premotuvanje_PPG_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                            korek_PPG_spoen_kotur_plast_premotuvanje_PPG_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                            Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                            Color currentColor = cell.FillPatternForeColor;
                            bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                            if (!isGray)
                            {
                                cell.FillPatternForeColor = Color.White;
                                cell.FillPattern = PatternStyle.Solid;
                            }
                            resen_kotur = true;
                        }

                        /////////////////////////////////////////Stranichen obrez ////////////////////////////////////////////////////////////////////////////////////

                        //////////// glavna operacija 25 //////////////////////////////////////////////////////////
                        if (MetalBalance.Cell(red, 0).ValueAsString == "25")
                        {
                            if (MetalBalance.Cell(red, 5).ValueAsString == "2" || MetalBalance.Cell(red, 5).ValueAsString == "41" || MetalBalance.Cell(red, 5).ValueAsString == "50")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "230" && MetalBalance.Cell(red, 5).ValueAsString == "49")
                                {
                                    stranichen_obrez_TLL_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    stranichen_obrez_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    stranichen_obrez_TLL_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    stranichen_obrez_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "21")
                            {
                                stranichen_obrez_pocinkuvanje_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                stranichen_obrez_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;
                            }

                            if (MetalBalance.Cell(red, 5).ValueAsString == "40" || MetalBalance.Cell(red, 5).ValueAsString == "23")
                            {
                                if (MetalBalance.Cell(red, 9).ValueAsString == "230")
                                {
                                    stranichen_obrez_dresiren_povt_dresiren_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    stranichen_obrez_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                                if (MetalBalance.Cell(red, 9).ValueAsString == "240")
                                {
                                    stranichen_obrez_dresiren_povt_dresiren_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                    stranichen_obrez_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                    Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                    Color currentColor = cell.FillPatternForeColor;
                                    bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                    if (!isGray)
                                    {
                                        cell.FillPatternForeColor = Color.White;
                                        cell.FillPattern = PatternStyle.Solid;
                                    }
                                    resen_kotur = true;
                                }
                            }


                        }

                        ////////////// glavna operacija 6 61 ////////////////////
                        if (MetalBalance.Cell(red, 0).ValueAsString == "61" || MetalBalance.Cell(red, 0).ValueAsString == "6" || MetalBalance.Cell(red, 0).ValueAsString == "251" || MetalBalance.Cell(red,0).ValueAsString == "27")
                        {
                            if (MetalBalance.Cell(red, 7).ValueAsString == "WIP Prepainted")
                            {
                                korekcija_povtr_korekcija_240_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                korekcija_povtr_korekcija_240_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;
                            }
                            if (MetalBalance.Cell(red, 7).ValueAsString != "WIP Prepainted")
                            {
                                korekcija_povtr_korekcija_230_vlez += MetalBalance.Cell(red, 17).ValueAsDouble;
                                korekcija_povtr_korekcija_230_izlez += MetalBalance.Cell(red, 18).ValueAsDouble;
                                Cell cell = MetalBalance.Cell(red, 5); // ja bojam kjelijata bela za reshenite koturi, ostavam tie shto se prekinati da bidat sivi
                                Color currentColor = cell.FillPatternForeColor;
                                bool isGray = (currentColor.R == 128 && currentColor.G == 128 && currentColor.B == 128); // Standard Gray

                                if (!isGray)
                                {
                                    cell.FillPatternForeColor = Color.White;
                                    cell.FillPattern = PatternStyle.Solid;
                                }
                                resen_kotur = true;
                            }
                        }
                        
                        if(resen_kotur == false )
                        {
                            MetalBalance.Cell(red, 5).FillPatternForeColor = Color.LightBlue;
                            MetalBalance.Cell(red, 5).FillPattern = PatternStyle.Solid;
                        }

                        red++;
                        if (MetalBalance.Cell(red, 0).ValueAsString == "Total" || MetalBalance.Cell(red, 2).ValueAsString == "")
                        {
                            break;
                        }
                        else
                            datum = MetalBalance.Cell(red, 2).ValueAsDateTime;
                    }


                    //int den_metal_balance = den.Day;




                    


                }

                for (int j = 6; j < broj_denovi + 6; j++)
                {
                    /////////////////////// SP //////////////////////////////////////////////////
                    if (den == SP.Cell(j, 0).ValueAsDateTime)
                    {
                        /// glavna operacija 23 ///////////////////
                        SP.Cell(j, 6).Value = dresiren_pocinkalna_230_vlez;
                        SP.Cell(j, 8).Value = dresiren_pocinkalna_240_vlez;
                        SP.Cell(j, 9).Value = dresiren_ramnalka_230_vlez;
                        SP.Cell(j, 10).Value = dresiren_ramnalka_240_vlez;
                        SP.Cell(j, 7).Value = dresiren_stranichen_obrez_230_vlez;
                        SP.Cell(j, 11).Value = dresiren_stranichen_obrez_240_vlez;
                        SP.Cell(j, 39).Value = dresiren_230_izlez;
                        SP.Cell(j, 41).Value = dresiren_240_izlez;
                        SP.Cell(j, 38).Value = dresiren_pocinkalna_230_vlez + dresiren_ramnalka_230_vlez + dresiren_stranichen_obrez_230_vlez;
                        SP.Cell(j, 40).Value = dresiren_stranichen_obrez_240_vlez + dresiren_ramnalka_240_vlez + dresiren_pocinkalna_240_vlez;
                        //// glavna operacija 40 ////////////////
                        SP.Cell(j, 14).Value = povt_dresiren_dresiren_povt_dresiren_230_vlez;
                        SP.Cell(j, 15).Value = povt_dresiren_dresiren_povt_dresiren_230_izlez;
                        SP.Cell(j, 16).Value = povt_dresiren_dresiren_povt_dresiren_240_vlez;
                        SP.Cell(j, 17).Value = povt_dresiren_dresiren_povt_dresiren_240_izlez;
                        SP.Cell(j, 20).Value = povt_dresiren_obrez_ramnenje_230_vlez;
                        SP.Cell(j, 21).Value = povt_dresiren_obrez_ramnenje_240_vlez;
                        SP.Cell(j, 28).Value = povt_dresiren_pocinkuvanje_230_vlez;
                        SP.Cell(j, 29).Value = povt_dresiren_pocinkuvanje_240_vlez;
                        SP.Cell(j, 27).Value = povt_dresiren_stranichen_obrez_240_vlez;
                        SP.Cell(j, 26).Value = povt_dresiren_stranichen_obrez_230_vlez;
                        SP.Cell(j, 47).Value = povt_dresiren_240_izlez;
                        SP.Cell(j, 45).Value = povt_dresiren_230_izlez;
                        SP.Cell(j, 23).Value = povt_dresiren_korekcija_230_vlez;
                        SP.Cell(j, 24).Value = povt_dresiren_korekcija_240_vlez;
                        SP.Cell(j, 44).Value = povt_dresiren_dresiren_povt_dresiren_230_vlez + povt_dresiren_obrez_ramnenje_230_vlez + povt_dresiren_pocinkuvanje_230_vlez + povt_dresiren_stranichen_obrez_230_vlez + povt_dresiren_korekcija_230_vlez;
                        SP.Cell(j, 46).Value = povt_dresiren_stranichen_obrez_240_vlez + povt_dresiren_obrez_ramnenje_240_vlez + povt_dresiren_dresiren_povt_dresiren_240_vlez + povt_dresiren_pocinkuvanje_240_vlez + povt_dresiren_korekcija_240_vlez;

                    }
                }



                for (int j = 5; j < broj_denovi + 5; j++)
                {
                    /////////////////////////////// HDG //////////////////////////////////////////////////
                    //MessageBox.Show(HDG.Cell(j, 0).ValueAsString);


                    if (den == HDG.Cell(j, 0).ValueAsDateTime)
                    {
                        HDG.Cell(j, 10).Value = pocink_otpad_vlez;
                        HDG.Cell(j, 13).Value = pocink_otpad_izlez;
                    }

                    //////////////////////////// TLL /////////////////////////////////////////////////////

                    if (den == TLL.Cell(j, 0).ValueAsDateTime)
                    {
                        /// glavna operacija 2 49 50 ////////////////////////////////
                        TLL.Cell(j, 8).Value = ramn_korek_obrez_pocinkalna_230_vlez;
                        TLL.Cell(j, 3).Value = ramn_korek_obrez_dresiren_230_vlez;
                        TLL.Cell(j, 6).Value = ramn_korek_obrez_stranichen_obrez_230_vlez;
                        TLL.Cell(j, 39).Value = ramn_korek_obrez_pocinkalna_230_vlez + ramn_korek_obrez_stranichen_obrez_230_vlez + ramn_korek_obrez_dresiren_230_vlez;
                        TLL.Cell(j, 40).Value = ramn_korek_obrez_230_izlez;
                        TLL.Cell(j, 9).Value = ramn_korek_obrez_pocinkalna_240_vlez;
                        TLL.Cell(j, 4).Value = ramn_korek_obrez_dresiren_240_vlez;
                        TLL.Cell(j, 7).Value = ramn_korek_obrez_stranichen_obrez_240_vlez;
                        TLL.Cell(j, 41).Value = ramn_korek_obrez_pocinkalna_240_vlez + ramn_korek_obrez_stranichen_obrez_240_vlez + ramn_korek_obrez_dresiren_240_vlez;
                        TLL.Cell(j, 42).Value = ramn_korek_obrez_240_izlez;
                        /////// glavna operacija potvorno ramnenje i obrez TLL ///////////////////////////////
                        TLL.Cell(j, 13).Value = potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_230_vlez;
                        TLL.Cell(j, 14).Value = potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_230_izlez;
                        TLL.Cell(j, 15).Value = potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_240_vlez;
                        TLL.Cell(j, 16).Value = potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_240_izlez;
                        TLL.Cell(j, 18).Value = potrv_ramnenje_obrez_TLL_dresiren_230_vlez;
                        TLL.Cell(j, 19).Value = potrv_ramnenje_obrez_TLL_dresiren_240_vlez;
                        TLL.Cell(j, 24).Value = potrv_ramnenje_obrez_TLL_stranichen_obrez_230_vlez;
                        TLL.Cell(j, 25).Value = potrv_ramnenje_obrez_TLL_stranichen_obrez_240_vlez;
                        TLL.Cell(j, 29).Value = potrv_ramnenje_obrez_TLL_pocinkalna_230_vlez;
                        TLL.Cell(j, 30).Value = potrv_ramnenje_obrez_TLL_pocinkalna_240_vlez;
                        TLL.Cell(j, 46).Value = potrv_ramnenje_obrez_TLL_230_izlez;
                        TLL.Cell(j, 48).Value = potrv_ramnenje_obrez_TLL_240_izlez;
                        TLL.Cell(j, 45).Value = potrv_ramnenje_obrez_TLL_dresiren_230_vlez + potrv_ramnenje_obrez_TLL_stranichen_obrez_230_vlez + potrv_ramnenje_obrez_TLL_pocinkalna_230_vlez;
                        TLL.Cell(j, 47).Value = potrv_ramnenje_obrez_TLL_dresiren_240_vlez + potrv_ramnenje_obrez_TLL_stranichen_obrez_240_vlez + potrv_ramnenje_obrez_TLL_pocinkalna_240_vlez;

                    }
                    ///////////////////////////// Prepainting ///////////////////////////////////////////////
                    if (den == Prepainting.Cell(j, 0).ValueAsDateTime)
                    {
                        /////////////////////////// glavna operacija 24 46 ////////////////////////////////
                        Prepainting.Cell(j, 2).Value = plast_otpad_plast_pocinkuvanje_vlez;
                        Prepainting.Cell(j, 3).Value = plast_otpad_plast_ramnenje_povtr_ramnenje_vlez;
                        Prepainting.Cell(j, 8).Value = plast_otpad_plast_pocinkuvanje_vlez + plast_otpad_plast_ramnenje_povtr_ramnenje_vlez;
                        Prepainting.Cell(j, 9).Value = plast_otpad_plast_izlez;

                        /////////////////////////// glavna operacija 38 ////////////////////////////////////
                        Prepainting.Cell(j, 4).Value = prefarbuvanje_vlez;
                        Prepainting.Cell(j, 5).Value = prefarbuvanje_izlez;

                        //////////////////////////// glavna operacija 48 67 60 ////////////////////////////////
                        Prepainting.Cell(j, 6).Value = korek_PPG_spoen_kotur_plast_premotuvanje_PPG_vlez;
                        Prepainting.Cell(j, 7).Value = korek_PPG_spoen_kotur_plast_premotuvanje_PPG_izlez;
                    }

                    //////////////////// Stranichen obrez ////////////////////////////////////////////////
                    if (den == StranicenObrez.Cell(j, 0).ValueAsDateTime)
                    {
                        //////////////////// glavna operacija 25 /////////////////////////////////////////////
                        StranicenObrez.Cell(j, 7).Value = stranichen_obrez_TLL_230_vlez;
                        StranicenObrez.Cell(j, 9).Value = stranichen_obrez_TLL_240_vlez;
                        StranicenObrez.Cell(j, 10).Value = stranichen_obrez_pocinkuvanje_vlez;
                        StranicenObrez.Cell(j, 6).Value = stranichen_obrez_dresiren_povt_dresiren_230_vlez;
                        StranicenObrez.Cell(j, 8).Value = stranichen_obrez_dresiren_povt_dresiren_240_vlez;
                        StranicenObrez.Cell(j, 19).Value = stranichen_obrez_dresiren_povt_dresiren_240_vlez + stranichen_obrez_dresiren_povt_dresiren_230_vlez + stranichen_obrez_pocinkuvanje_vlez + stranichen_obrez_TLL_230_vlez + stranichen_obrez_TLL_240_vlez;
                        StranicenObrez.Cell(j, 20).Value = stranichen_obrez_izlez;

                        ////////////////// glavna operacija 6 61 /////////////////////////////////////////////
                        StranicenObrez.Cell(j, 13).Value = korekcija_povtr_korekcija_230_vlez;
                        StranicenObrez.Cell(j, 14).Value = korekcija_povtr_korekcija_230_izlez;
                        StranicenObrez.Cell(j, 15).Value = korekcija_povtr_korekcija_240_vlez;
                        StranicenObrez.Cell(j, 16).Value = korekcija_povtr_korekcija_240_izlez;
                    }
                }



                ////////////////////////// HDG ///////////////////////////////////////////////
                pocink_otpad_vlez = 0;
                pocink_otpad_izlez = 0;

                ////////////////////////// SP //////////////////////////////////////////////////

                ///////// glavna operacija 23 /////////////////
                dresiren_pocinkalna_230_vlez = 0;
                dresiren_pocinkalna_240_vlez = 0;
                dresiren_ramnalka_230_vlez = 0;
                dresiren_ramnalka_240_vlez = 0;
                dresiren_stranichen_obrez_230_vlez = 0;
                dresiren_stranichen_obrez_240_vlez = 0;
                dresiren_230_izlez = 0;
                dresiren_240_izlez = 0;

                ///////////// glavna operacija 40 ////////////////
                povt_dresiren_dresiren_povt_dresiren_230_vlez = 0;
                povt_dresiren_dresiren_povt_dresiren_240_vlez = 0;
                povt_dresiren_dresiren_povt_dresiren_230_izlez = 0;
                povt_dresiren_dresiren_povt_dresiren_240_izlez = 0;
                povt_dresiren_obrez_ramnenje_240_vlez = 0;
                povt_dresiren_obrez_ramnenje_230_vlez = 0;
                povt_dresiren_stranichen_obrez_230_vlez = 0;
                povt_dresiren_stranichen_obrez_240_vlez = 0;
                povt_dresiren_pocinkuvanje_240_vlez = 0;
                povt_dresiren_pocinkuvanje_230_vlez = 0;
                povt_dresiren_korekcija_230_vlez = 0;
                povt_dresiren_korekcija_240_vlez = 0;
                povt_dresiren_230_izlez = 0;
                povt_dresiren_240_izlez = 0;

                //////////////////////////// TLL ////////////////////////////////////////

                ////////// glavna operacija 2 49 50 ////////////////////////////
                ramn_korek_obrez_pocinkalna_240_vlez = 0;
                ramn_korek_obrez_pocinkalna_230_vlez = 0;
                ramn_korek_obrez_dresiren_240_vlez = 0;
                ramn_korek_obrez_dresiren_230_vlez = 0;
                ramn_korek_obrez_stranichen_obrez_240_vlez = 0;
                ramn_korek_obrez_stranichen_obrez_230_vlez = 0;
                ramn_korek_obrez_240_izlez = 0;
                ramn_korek_obrez_230_izlez = 0;

                //////////// glavna operacija povtorno ramnenje, obrez TLL ////////////
                potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_240_vlez = 0;
                potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_240_izlez = 0;
                potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_230_vlez = 0;
                potrv_ramnenje_obrez_TLL_potvr_ramnenje_obrez_tll_ramnenje_230_izlez = 0;
                potrv_ramnenje_obrez_TLL_dresiren_240_vlez = 0;
                potrv_ramnenje_obrez_TLL_dresiren_230_vlez = 0;
                potrv_ramnenje_obrez_TLL_stranichen_obrez_240_vlez = 0;
                potrv_ramnenje_obrez_TLL_stranichen_obrez_230_vlez = 0;
                potrv_ramnenje_obrez_TLL_pocinkalna_240_vlez = 0;
                potrv_ramnenje_obrez_TLL_pocinkalna_230_vlez = 0;
                potrv_ramnenje_obrez_TLL_240_izlez = 0;
                potrv_ramnenje_obrez_TLL_230_izlez = 0;

                ////////////////////// Prepainitng ///////////////////////////////////////////////

                //////////////// glavna operacija 24 46 ///////////////////////////////////////
                plast_otpad_plast_pocinkuvanje_vlez = 0;
                plast_otpad_plast_ramnenje_povtr_ramnenje_vlez = 0;
                plast_otpad_plast_izlez = 0;
                /////////////// glavna operacija 38 /////////////////////////////
                prefarbuvanje_izlez = 0;
                prefarbuvanje_vlez = 0;
                //////////////// glavna operacija 48 67 60 //////////////////////////////
                korek_PPG_spoen_kotur_plast_premotuvanje_PPG_izlez = 0;
                korek_PPG_spoen_kotur_plast_premotuvanje_PPG_vlez = 0;

                ///////////////////// Stranichen obrez /////////////////////////////////
                ///
                ////////////////glavna operacija 25 ////////////////////////////////////
                stranichen_obrez_TLL_230_vlez = 0;
                stranichen_obrez_TLL_240_vlez = 0;
                stranichen_obrez_pocinkuvanje_vlez = 0;
                stranichen_obrez_dresiren_povt_dresiren_230_vlez = 0;
                stranichen_obrez_dresiren_povt_dresiren_240_vlez = 0;
                stranichen_obrez_vlez = 0;
                stranichen_obrez_izlez = 0;
                /////////////// glavna operacija 6 61 ////////////////////////////////////   
                korekcija_povtr_korekcija_230_izlez = 0;
                korekcija_povtr_korekcija_230_vlez = 0;
                korekcija_povtr_korekcija_240_izlez = 0;
                korekcija_povtr_korekcija_240_vlez = 0;

            }

            ////////////////////////////////////////////////////////////////////// Otpad /////////////////////////////////////////////////////////////
            //////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////


            string SAP_loc = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Metal_Balance_latest_version\SAP Scrap finalen.xlsx";
            Spreadsheet sap = new Spreadsheet();
            sap.LoadFromFile(SAP_loc);

            Worksheet SAP_otpad = sap.Workbook.Worksheets[0];

            double hdg_baby_coils_1041 = 0;
            double hdg_cd_sheets_1041 = 0;
            double hdg_scrap_1041 = 0;
            double full_hard_baby_coils_1041 = 0;
            double fh_scrap_1041 = 0;
            double zinc_dross_bottom_1041 = 0;
            double zinc_dross_top_1041 = 0;
            double lvl_baby_coils_1051 = 0;
            double lvl_scrap_1051 = 0;
            double hdg_baby_coils_1051 = 0;
            double hdg_scrap_1051 = 0;
            double hdg_baby_coils_1061 = 0;
            double hdg_scrap_1061 = 0;
            double lvl_baby_coils_1061 = 0;
            double lvl_scrap_1061 = 0;
            double hdg_baby_coils_1071 = 0;
            double hdg_scrap_1071 = 0;
            double lvl_scrap_1071 = 0;
            double lvl_baby_coils_1071 = 0;
            double ppg_sheets_1071 = 0;
            double hdg_baby_coils_1081 = 0;
            double hdg_scrap_1081 = 0;
            double ppg_baby_coils_1081 = 0;
            double ppg_cd_sheets_1081 = 0;


            for (int row = 1; row <= SAP_otpad.UsedRangeRowMax; row++)
            {
                if (SAP_otpad.Cell(row, 10).ValueAsString == "0000001041")
                {
                    if(SAP_otpad.Cell(row,2).ValueAsString == "HDG BABY COILS" || SAP_otpad.Cell(row,2).ValueAsString == "HDG COIL FROM STARTING")
                    {
                        hdg_baby_coils_1041 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                    else if(SAP_otpad.Cell(row,2).ValueAsString == "HDG SCRAP")
                    {
                        hdg_scrap_1041 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                    else if(SAP_otpad.Cell(row,2).ValueAsString == "FH SCRAP"|| SAP_otpad.Cell(row, 2).ValueAsString == "LVL SCRAP")
                    {
                        fh_scrap_1041 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                    else if(SAP_otpad.Cell(row,2).ValueAsString == "ZINC DROSS BOTTOM")
                    {
                        zinc_dross_bottom_1041 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                    else if(SAP_otpad.Cell(row, 2).ValueAsString == "ZINC DROSS TOP")
                    {
                        zinc_dross_top_1041 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                }
                else if (SAP_otpad.Cell(row, 10).ValueAsString == "0000001051")
                {
                    if (SAP_otpad.Cell(row, 2).ValueAsString == "HDG BABY COILS" || SAP_otpad.Cell(row, 2).ValueAsString == "HDG COIL FROM STARTING")
                    {
                        hdg_baby_coils_1051 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                    else if (SAP_otpad.Cell(row, 2).ValueAsString == "HDG SCRAP" || SAP_otpad.Cell(row, 2).ValueAsString == "LVL SCRAP")
                    {
                        hdg_scrap_1051 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                }
                else if (SAP_otpad.Cell(row, 10).ValueAsString == "0000001061")
                {
                    if (SAP_otpad.Cell(row, 2).ValueAsString == "HDG BABY COILS" || SAP_otpad.Cell(row, 2).ValueAsString == "HDG COIL FROM STARTING")
                    {
                        hdg_baby_coils_1061 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                    else if (SAP_otpad.Cell(row, 2).ValueAsString == "HDG SCRAP" || SAP_otpad.Cell(row, 2).ValueAsString == "LVL SCRAP")
                    {
                        hdg_scrap_1061 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                }
                else if (SAP_otpad.Cell(row, 10).ValueAsString == "0000001071")
                {
                    if (SAP_otpad.Cell(row, 2).ValueAsString == "HDG BABY COILS" || SAP_otpad.Cell(row, 2).ValueAsString == "HDG COIL FROM STARTING")
                    {
                        hdg_baby_coils_1071 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                    else if (SAP_otpad.Cell(row, 2).ValueAsString == "HDG SCRAP" || SAP_otpad.Cell(row, 2).ValueAsString == "LVL SCRAP")
                    {
                        hdg_scrap_1071 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                }
                else if (SAP_otpad.Cell(row, 10).ValueAsString == "0000001081")
                {
                    if (SAP_otpad.Cell(row, 2).ValueAsString == "HDG BABY COILS" || SAP_otpad.Cell(row, 2).ValueAsString == "HDG COIL FROM STARTING")
                    {
                        hdg_baby_coils_1081 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                    else if (SAP_otpad.Cell(row, 2).ValueAsString == "HDG SCRAP" || SAP_otpad.Cell(row, 2).ValueAsString == "LVL SCRAP")
                    {
                        hdg_scrap_1081 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                    else if (SAP_otpad.Cell(row, 2).ValueAsString == "PPG BABY COILS" || SAP_otpad.Cell(row, 2).ValueAsString == "PPG COIL FROM STARTING" || SAP_otpad.Cell(row, 1).ValueAsString == "SF1111")
                    {
                        ppg_baby_coils_1081 += SAP_otpad.Cell(row, 3).ValueAsDouble;
                        SAP_otpad.Cell(row, 3).FillPatternForeColor = Color.LightGray;
                        SAP_otpad.Cell(row, 3).FillPattern = PatternStyle.Solid;
                    }
                }
            }

            ScrapReceiptSAP.Cell(9, 5).Value = hdg_baby_coils_1041;
            ScrapReceiptSAP.Cell(11, 5).Value = hdg_scrap_1041;
            ScrapReceiptSAP.Cell(13, 5).Value = fh_scrap_1041;
            ScrapReceiptSAP.Cell(14, 5).Value = zinc_dross_bottom_1041;
            ScrapReceiptSAP.Cell(15, 5).Value = zinc_dross_top_1041;

            ScrapReceiptSAP.Cell(19, 5).Value = hdg_baby_coils_1051;
            ScrapReceiptSAP.Cell(20, 5).Value = hdg_scrap_1051;

            ScrapReceiptSAP.Cell(22, 5).Value = hdg_scrap_1061;
            ScrapReceiptSAP.Cell(23, 5).Value = hdg_baby_coils_1061;

            ScrapReceiptSAP.Cell(28, 5).Value = hdg_scrap_1071;

            ScrapReceiptSAP.Cell(35, 5).Value = ppg_baby_coils_1081;
            ScrapReceiptSAP.Cell(34, 5).Value = hdg_scrap_1081;

            hdg_baby_coils_1041 = 0;
            hdg_cd_sheets_1041 = 0;
            hdg_scrap_1041 = 0;
            full_hard_baby_coils_1041 = 0;
            fh_scrap_1041 = 0;
            zinc_dross_bottom_1041 = 0;
            zinc_dross_top_1041 = 0;
            lvl_baby_coils_1051 = 0;
            lvl_scrap_1051 = 0;
            hdg_baby_coils_1051 = 0;
            hdg_scrap_1051 = 0;
            hdg_baby_coils_1061 = 0;
            hdg_scrap_1061 = 0;
            lvl_baby_coils_1061 = 0;
            lvl_scrap_1061 = 0;
            hdg_baby_coils_1071 = 0;
            hdg_scrap_1071 = 0;
            lvl_scrap_1071 = 0;
            lvl_baby_coils_1071 = 0;
            ppg_sheets_1071 = 0;
            hdg_baby_coils_1081 = 0;
            hdg_scrap_1081 = 0;
            ppg_baby_coils_1081 = 0;
            ppg_cd_sheets_1081 = 0;

            string Otpad_davor = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Metal_Balance_latest_version\Scrap Reconcilliation.xlsx";
            Spreadsheet otpad = new Spreadsheet();
            otpad.LoadFromFile(Otpad_davor);

            Worksheet otpad_baby_coils = otpad.Workbook.Worksheets[0];
            Worksheet otpad_korpi = otpad.Workbook.Worksheets[1];

            //MessageBox.Show(otpad_korpi.Cell(12,3).ValueAsString);
            int mesecOtpad;
            int godinaOtpad;

            string tipOtpadCoils;
            string pattern = @"^\d{7}/\d+$";

            for (int k = 3; k <= otpad_baby_coils.UsedRangeRowMax; k++)
            {

                string datumOtpad = otpad_baby_coils.Cell(k, 0).ValueAsString;
                if (datumOtpad == "")
                {
                    break;
                }
                DateTime dt;
                if (DateTime.TryParseExact(datumOtpad, "dd.MM.yyyy", null, System.Globalization.DateTimeStyles.None, out dt))
                {
                    mesecOtpad = dt.Month;
                    godinaOtpad = dt.Year;

                    if (mesecOtpad == mesec && godinaOtpad == godina)
                    {
                        tipOtpadCoils = otpad_baby_coils.Cell(k, 1).ValueAsString;
                        string valueString = otpad_baby_coils.Cell(k, 5).ValueAsString;
                        double value;

                        if (double.TryParse(valueString, out value))
                        {
                            if (Regex.IsMatch(tipOtpadCoils, pattern))
                            {
                                string sifra = otpad_baby_coils.Cell(k, 8).ValueAsString;

                                if (sifra == "1041")
                                {
                                    hdg_baby_coils_1041 += value;

                                    otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                    otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                                }
                                else if (sifra == "1051")
                                {
                                    hdg_baby_coils_1051 += value;

                                    otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                    otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                                }
                                else if (sifra == "1061")
                                {
                                    hdg_baby_coils_1061 += value;

                                    otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                    otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                                }
                                else if (sifra == "1071")
                                {
                                    hdg_baby_coils_1071 += value;

                                    otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                    otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                                }
                                else if (sifra == "1081")
                                {
                                    ppg_baby_coils_1081 += value;

                                    otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                    otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                                }
                            }
                            else if (tipOtpadCoils == "DOLNA ZGURA")
                            {
                                zinc_dross_bottom_1041 += value;

                                otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                            }
                            else if (tipOtpadCoils == "GORNA ZGURA")
                            {
                                zinc_dross_top_1041 += value;

                                otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                            }
                        }
                    }
                }
            }

            for (int k = 2; k <= otpad_korpi.UsedRangeRowMax; k++)
            {
                
                string datumOtpad = otpad_korpi.Cell(k, 0).ValueAsString;
                if (datumOtpad == " ")
                {
                    break;
                }
                DateTime dt;
                if (DateTime.TryParseExact(datumOtpad, "dd.MM.yyyy", null, System.Globalization.DateTimeStyles.None, out dt))
                {
                    mesecOtpad = dt.Month;
                    godinaOtpad = dt.Year;

                    if (mesecOtpad == mesec && godinaOtpad == godina)
                    {
                        tipOtpadCoils = otpad_korpi.Cell(k, 3).ValueAsString;
                        string valueString = otpad_korpi.Cell(k, 5).ValueAsString;
                        double value;

                        if (double.TryParse(valueString, out value))
                        {
                            if (tipOtpadCoils == "HDG")
                            {
                                string sifra = otpad_korpi.Cell(k, 8).ValueAsString;

                                if (sifra == "1041")
                                {
                                    hdg_scrap_1041 += value;
                                    otpad_korpi.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                    otpad_korpi.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                                }
                                else if (sifra == "1051")
                                {
                                    hdg_scrap_1051 += value;
                                    otpad_korpi.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                    otpad_korpi.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                                }
                                else if (sifra == "1061")
                                {
                                    hdg_scrap_1061 += value;
                                    otpad_korpi.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                    otpad_korpi.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                                }
                                else if (sifra == "1071")
                                {
                                    hdg_scrap_1071 += value;
                                    otpad_korpi.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                    otpad_korpi.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                                }
                                else if (sifra == "1081")
                                {
                                    hdg_scrap_1081 += value;
                                    otpad_korpi.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                    otpad_korpi.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                                }
                            }
                            else if (tipOtpadCoils == "TVT/FH/CRC")
                            {
                                fh_scrap_1041 += value;
                                otpad_korpi.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                otpad_korpi.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                            }
                        }
                    }
                }
            }
            ScrapReceiptSAP.Cell(9, 3).Value = hdg_baby_coils_1041;
            ScrapReceiptSAP.Cell(11, 3).Value = hdg_scrap_1041;
            ScrapReceiptSAP.Cell(13, 3).Value = fh_scrap_1041;
            ScrapReceiptSAP.Cell(14, 3).Value = zinc_dross_bottom_1041;
            ScrapReceiptSAP.Cell(15, 3).Value = zinc_dross_top_1041;

            ScrapReceiptSAP.Cell(19, 3).Value = hdg_baby_coils_1051;
            ScrapReceiptSAP.Cell(20, 3).Value = hdg_scrap_1051;

            ScrapReceiptSAP.Cell(22, 3).Value = hdg_scrap_1061;
            ScrapReceiptSAP.Cell(23, 3).Value = hdg_baby_coils_1061;

            ScrapReceiptSAP.Cell(28, 3).Value = hdg_scrap_1071;

            ScrapReceiptSAP.Cell(35, 3).Value = ppg_baby_coils_1081;
            ScrapReceiptSAP.Cell(34, 3).Value = hdg_scrap_1081;

            ScrapReceiptSAP.Cell(9, 4).Value = hdg_baby_coils_1041/1000;
            ScrapReceiptSAP.Cell(11, 4).Value = hdg_scrap_1041/1000;
            ScrapReceiptSAP.Cell(13, 4).Value = fh_scrap_1041/1000;
            ScrapReceiptSAP.Cell(14, 4).Value = zinc_dross_bottom_1041/1000;
            ScrapReceiptSAP.Cell(15, 4).Value = zinc_dross_top_1041/1000;

            ScrapReceiptSAP.Cell(19, 4).Value = hdg_baby_coils_1051/1000;
            ScrapReceiptSAP.Cell(20, 4).Value = hdg_scrap_1051/1000;

            ScrapReceiptSAP.Cell(22, 4).Value = hdg_scrap_1061/1000;
            ScrapReceiptSAP.Cell(23, 4).Value = hdg_baby_coils_1061/1000;

            ScrapReceiptSAP.Cell(28, 4).Value = hdg_scrap_1071/1000;

            ScrapReceiptSAP.Cell(35, 4).Value = ppg_baby_coils_1081/1000;
            ScrapReceiptSAP.Cell(34, 4).Value = hdg_scrap_1081/1000;

            double nco_1041 = 0;
            double nco_1051 = 0;
            double nco_1061 = 0;
            double nco_1071 = 0;
            double nco_1081 = 0;
            string cost_centar;

            for (int k = 2; k <= otpad_baby_coils.UsedRangeRowMax; k++)
            {

                string datumOtpad = otpad_baby_coils.Cell(k, 0).ValueAsString;
                if (datumOtpad == " ")
                {
                    break;
                }
                DateTime dt;

                if (DateTime.TryParseExact(datumOtpad, "dd.MM.yyyy", null, System.Globalization.DateTimeStyles.None, out dt))
                {
                    mesecOtpad = dt.Month;
                    godinaOtpad = dt.Year;

                    if (mesecOtpad == mesec && godinaOtpad == godina)
                    {
                        cost_centar = otpad_baby_coils.Cell(k, 8).ValueAsString;
                        string proces = otpad_baby_coils.Cell(k, 11).ValueAsString;
                        string valueString = otpad_baby_coils.Cell(k, 5).ValueAsString;
                        double value;

                        if (double.TryParse(valueString, out value))
                        {
                            if (cost_centar == "1041" && proces == "21 - POCINKUVANJE")
                            {
                                nco_1041 += value;
                                otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                            }
                            else if (cost_centar == "1051" && proces == "23 - DRESIREN  STAN")
                            {
                                nco_1051 += value;

                                otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                            }
                            else if (cost_centar == "1061" &&
                                    (proces == "49 - korek-TL" || proces == "50 - obrez-TL" || proces == "2 - Ramnenje"))
                            {
                                nco_1061 += value;

                                otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                            }
                            else if (cost_centar == "1071" && proces == "25 - STRANIČEN OBREZ")
                            {
                                nco_1071 += value;

                                otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                            }
                            else if (cost_centar == "1081" && proces == "24 - PLASTIFICIRANJE")
                            {
                                nco_1081 += value;

                                otpad_baby_coils.Cell(k, 5).FillPattern = PatternStyle.Solid;
                                otpad_baby_coils.Cell(k, 5).FillPatternForeColor = Color.LightGray;
                            }
                        }
                    }
                }

            }
            
            ScrapReceiptSAP.Cell(9, 7).Value = nco_1041/1000;
            ScrapReceiptSAP.Cell(19, 7).Value = nco_1051/1000;
            ScrapReceiptSAP.Cell(23, 7).Value = nco_1061/1000;
            ScrapReceiptSAP.Cell(27, 7).Value = nco_1071/1000;
            ScrapReceiptSAP.Cell(33, 7).Value = nco_1081/1000;





            //MessageBox.Show("Vnesuva kolichini");

            string timestamp = DateTime.Now.ToString("yyyy-MM-dd");
            string newFilename = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Metal_Balance_latest_version\Metal_Balance_{timestamp}.xlsx";
            //string newFilename = $@"C:\Users\{userName}\Desktop\Metal_Balance_latest_version\Metal_Balance_{timestamp}.xlsx";
            //string newFilename = $"C:\\Users\\itskopje\\OneDrive - GFG Alliance\\Desktop\\Stefanija\\Metal_Balance_latest_version\\Metal_Balance_{timestamp}.xlsx";

            metal_balance_template.SaveAs(newFilename);
            balance.SaveAs(METALBALANCE);
            otpad.SaveAs(Otpad_davor);
            sap.SaveAs(SAP_loc);

            //MessageBox.Show("Zachuvuva promeni");

            //string nov_template = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Metal_Balance_latest_version\Metal_Balance_{timestamp}.xlsx";
            ////string nov_template = $@"C:\Users\{userName}\Desktop\Metal_Balance_latest_version\Metal_Balance_{timestamp}.xlsx";
            ////string nov_template = $"C:\\Users\\itskopje\\OneDrive - GFG Alliance\\Desktop\\Stefanija\\Metal_Balance_latest_version\\Metal_Balance_{timestamp}.xlsx";


            //Spreadsheet nov_metal_balance_template = new Spreadsheet();
            //nov_metal_balance_template.LoadFromFile(nov_template);

            //Worksheet nov_HDG = nov_metal_balance_template.Workbook.Worksheets[0];
            //Worksheet nov_SP = nov_metal_balance_template.Workbook.Worksheets[1];
            //Worksheet nov_TLL = nov_metal_balance_template.Workbook.Worksheets[2];
            //Worksheet nov_Prepainting = nov_metal_balance_template.Workbook.Worksheets[3];
            //Worksheet nov_StranicenObrez = nov_metal_balance_template.Workbook.Worksheets[4];


            //if (broj_denovi == 30)
            //{
            //    nov_Prepainting.Rows[35].Hidden = true;
            //    nov_HDG.Rows[35].Hidden = true;
            //    TLL.Rows[35].Hidden = true;
            //    StranicenObrez.Rows[35].Hidden = true;
            //    SP.Rows[36].Hidden = true;
            //}
            //else if(broj_denovi == 29)
            //{
            //    for (int i = 34; i <= 35; i++)
            //    {
            //        HDG.Rows[i].Hidden = true;
            //        Prepainting.Rows[i].Hidden = true;
            //        StranicenObrez.Rows[i].Hidden = true;
            //        TLL.Rows[i].Hidden = true;
            //        SP.Rows[i+1].Hidden = true;
            //    }
            //}
            //else if(broj_denovi == 28)
            //{
            //    for (int i = 33; i <= 35; i++)
            //    {
            //        HDG.Rows[i].Hidden = true;
            //        Prepainting.Rows[i].Hidden = true;
            //        StranicenObrez.Rows[i].Hidden = true;
            //        TLL.Rows[i].Hidden = true;
            //        SP.Rows[i+1].Hidden = true;
            //    }
            //}


            ////SP.Cell(6, 10).Formula = "234,6";
            //nov_metal_balance_template.SaveAs(newFilename);
            //balance.SaveAs(METALBALANCE);




        }
    }
}

            //workbook = excelApp.Workbooks.Open(template);
            //excelApp.SheetSelectionChange += ExcelApp_SheetSelectionChange;


       
        //DateTime datumSP;
        //for (int j = 6; j < broj_denovi + 6; j++)
        //{
        //    datumSP = SP.Cell(j, 0).ValueAsDateTime;

        //    if (datumProverka == datumSP)
        //    {
        //        SP.Cell(j, 6).Value = dresiren_pocinkalna_230_vlez;
        //        SP.Cell(j, 9).Value = dresiren_pocinkalna_240_vlez;
        //        SP.Cell(j, 7).Value = dresiren_ramnalka_230_vlez;   
        //        SP.Cell(j, 11).Value = dresiren_ramnalka_240_vlez;
        //        SP.Cell(j, 8).Value = dresiren_stranichen_obrez_230_vlez;
        //        SP.Cell(j, 12).Value = dresiren_stranichen_obrez_240_vlez;
        //        SP.Cell(j, 40).Value = dresiren_230_izlez;
        //        SP.Cell(j, 42).Value = dresiren_240_izlez;
        //        SP.Cell(j, 39).Value = dresiren_pocinkalna_230_vlez + dresiren_ramnalka_230_vlez + dresiren_stranichen_obrez_230_vlez;
        //        SP.Cell(j, 41).Value = dresiren_stranichen_obrez_240_vlez + dresiren_ramnalka_240_vlez + dresiren_pocinkalna_240_vlez; 
        //    }
        //}
        

        
            
    


        
    

