using System;
using System.Drawing;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Drawing;

class Program
{
    static void Main()
    {
        string filePath = "C:/Documenti/Conversioni_BD_ARGB_Mem.xlsx";
        using (var workbook = new XLWorkbook())

        {
            // inizio codice conversione binario-esadecimale
            var ws = workbook.Worksheets.Add("Conversioni_DB_ARGB_Mem");

            ws.Range("A1:H1").Merge().Value = "Inserire in Binario";
            ws.Range("A1:H1").Style.Font.Bold = true;
            ws.Range("A1:H1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Range("A1:H1").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            for (int i = 0; i < 8; i++)
            {
                var cella = ws.Cell(2, i + 1);
                Console.Write(("Inserisci un numero binario a 8 bit, n: " + (i + 1)) + "\n");
                string inputBit = (Console.ReadLine());

                if (inputBit.Length > 0)
                {

                    cella.Value = inputBit[0].ToString();
                }

                cella.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cella.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            }

            Console.Write("Inserisci un valore esadecimale: ");
            string inputEsadecimale = (Console.ReadLine() ?? "").Trim().ToUpper();

            ws.Range("A4:D4").Merge().Value = "Decimale";
            ws.Range("A4:D4").Style.Font.Bold = true;
            ws.Range("A4:D4").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Range("A4:D4").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;


            var rangeDec = ws.Range("A5:D5");
            rangeDec.Merge();
            rangeDec.FirstCell().FormulaA1 = "=IF(COUNTA(A2:H2)=8, BIN2DEC(CONCATENATE(A2,B2,C2,D2,E2,F2,G2,H2)))";
            rangeDec.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            rangeDec.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;


            ws.Range("A7:D7").Merge().Value = "Esadecimale";
            ws.Range("A7:D7").Style.Font.Bold = true;
            ws.Range("A7:D7").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Range("A7:D7").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;


            var rangeHex = ws.Range("A8:D8");
            rangeHex.Merge();
            rangeHex.FirstCell().FormulaA1 = "=IF(COUNTA(A2:H2)=8, BIN2HEX(CONCATENATE(A2,B2,C2,D2,E2,F2,G2,H2)))";
            rangeHex.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            rangeHex.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;


            ws.Range("K1:R1").Merge().Value = "Inserire le cifre in esadecimale";
            ws.Range("K1:R1").Style.Font.Bold = true;
            ws.Range("K1:R1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Range("K1:R1").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;


            var rangeInputHex = ws.Range("K2:R2");
            rangeInputHex.Merge();
            rangeInputHex.FirstCell().Style.NumberFormat.Format = "@";
            rangeInputHex.FirstCell().Value = inputEsadecimale;
            rangeInputHex.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            rangeInputHex.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;


            ws.Range("K4:R4").Merge().Value = "Binario";
            ws.Range("K4:R4").Style.Font.Bold = true;
            ws.Range("K4:R4").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Range("K4:R4").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;


            var rangeBin = ws.Range("K5:R5");
            rangeBin.Merge();
            rangeBin.FirstCell().FormulaA1 = "=IF(K2<>\"\", HEX2BIN(K2, 8), \"\")";
            rangeBin.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            rangeBin.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            //fine codice conversione binario-esadecimale

            // inizio codice ARGB
            var ws2 = workbook.Worksheets.Add("Conversione_ARGB");
            ws2.Cell("A1").Value = "A";
            ws2.Cell("B1").Value = "R";
            ws2.Cell("C1").Value = "G";
            ws2.Cell("D1").Value = "B";
            ws2.Range("A1:D1").Style.Font.Bold = true;
            ws2.Range("A1:D1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Range("A1:D1").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            // NUOVA VARIABILE: serve per accumulare i 4 valori hex (es. FF + 00 + AA + 11)
            string hexCompleto = "";

            for (int i = 0; i < 4; i++)
            {
                var cella = ws2.Cell(2, i + 1);

                Console.Write("Inserire i valori dell'ARGB (da 0 a 255 ciascuno): ");
                string argb = Console.ReadLine();

                string hex = ConvertiInEsadecimale(argb);

                hexCompleto += hex;

                cella.Value = hex;

                cella.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cella.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            }

            ws2.Range("A3").Value = "NOTA: i valori vanno da 0 a 255";

            ws2.Range("G1:H1").Merge().Value = "COLORE";
            ws2.Range("G1:H1").Style.Font.Bold = true;
            ws2.Range("G1:H1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Range("G1:H1").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            ws2.Cell("F2").Value = "#HEX";
            ws2.Cell("F2").Style.Font.Bold = true;
            ws2.Cell("F2").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("F2").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            var rangeColore = ws2.Range("G2:H2");
            rangeColore.Merge();
            rangeColore.FirstCell().Value = "#" + hexCompleto; 
            rangeColore.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            rangeColore.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
           
            

            static string ConvertiInEsadecimale(string valore)
            {
                if (byte.TryParse(valore, out byte numero))
                {
                    return numero.ToString("X2");
                }

                return "00";
            }

            var areaSfondo = ws2.Range("G3:H3"); 
            areaSfondo.Merge();
            areaSfondo.Style.Fill.PatternType = XLFillPatternValues.Solid; 
            areaSfondo.Style.Fill.BackgroundColor = XLColor.FromHtml("#" + hexCompleto.Substring(2)); 
            areaSfondo.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            // conversione hex-argb

            ws2.Range("A6:D6").Merge().Value = "HEX (#)";
            ws2.Range("A6:D6").Style.Font.Bold = true;
            ws2.Range("A6:D6").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Range("A6:D6").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            
            string hex1 = Console.ReadLine();
            string riconversione = ConvertiInDecimale(hex1);
            ws2.Cell("A7").Value=riconversione;
            ws2.Cell("A7").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("A7").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            string hex2 = Console.ReadLine();
            string riconversione2 = ConvertiInDecimale(hex1);
            ws2.Cell("B7").Value = riconversione2;
            ws2.Cell("B7").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("B7").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            string hex3 = Console.ReadLine();
            string riconversione3 = ConvertiInDecimale(hex1);
            ws2.Cell("C7").Value = riconversione3;
            ws2.Cell("C7").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("C7").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            string hex4 = Console.ReadLine();
            string riconversione4 = ConvertiInDecimale(hex1);
            ws2.Cell("D7").Value = riconversione4;
            ws2.Cell("D7").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("D7").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            

            ws2.Cell("A9").Value = " A ";
            ws2.Cell("A9").Style.Font.Bold = true;
            ws2.Cell("A9").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("A9").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            ws2.Cell("B9").Value = " R ";
            ws2.Cell("B9").Style.Font.Bold = true;
            ws2.Cell("B9").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("B9").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            ws2.Cell("C9").Value = " G ";
            ws2.Cell("C9").Style.Font.Bold = true;
            ws2.Cell("C9").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("C9").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            ws2.Cell("D9").Value = " B ";
            ws2.Cell("D9").Style.Font.Bold = true;
            ws2.Cell("D9").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("D9").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            static string ConvertiInDecimale(string valoreHex)
            {
                valoreHex = (valoreHex ?? "").Trim();

                if (valoreHex.Length > 2)
                {
                    valoreHex = valoreHex.Substring(0, 2);
                }
                if (byte.TryParse(valoreHex, System.Globalization.NumberStyles.HexNumber, null, out byte numeroDecimale))
                {
                    return numeroDecimale.ToString();
                }

                return "0";
            }

            ws2.Cell("A10").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("A10").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            ws2.Cell("B10").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("B10").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            ws2.Cell("C10").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("C10").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

            ws2.Cell("D10").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws2.Cell("D10").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;



            // salvataggio dei file
            workbook.SaveAs(filePath);
            Console.WriteLine($"\nFile creato con successo in: {filePath}");
        }
    }
}

