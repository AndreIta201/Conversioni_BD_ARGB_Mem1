using ClosedXML.Excel;
class Program
{
    static void Main()
    {
        string filePath = "C:/Documenti/Conversioni_BD_ARGB_Mem.xlsx";

        using (var workbook = new XLWorkbook())
        {   //dichiarazione conversione binario-esadecimale  e viceversa
            var ws = workbook.Worksheets.Add("Conversioni_DB_ARGB_Mem");
            //dichiarazione convesione ARGB
            var ws2 = workbook.Worksheets.Add("Conversione_ARGB");
            //dichiarazione conversione memoria
            var ws3 = workbook.Worksheets.Add("Conversione Memoria");
            int scelta = 0;
            while (scelta != 4)
            {
                Console.WriteLine("Benvenuto! Scegliere quale conversione effettuare: \n1). Binario-Esadecimale/Esadecimale-Binario\n2). ARGB\n3). Memoria\n4). Esci");
                scelta = Convert.ToInt32(Console.ReadLine());
                if (scelta == 1)
                {
                    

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
                }
                else if (scelta == 2)
                {
                    
                    ws2.Cell("A1").Value = "A";
                    ws2.Cell("B1").Value = "R";
                    ws2.Cell("C1").Value = "G";
                    ws2.Cell("D1").Value = "B";
                    ws2.Range("A1:D1").Style.Font.Bold = true;
                    ws2.Range("A1:D1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws2.Range("A1:D1").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;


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


                    ws2.Range("A6:D6").Merge().Value = "HEX (#)";
                    ws2.Range("A6:D6").Style.Font.Bold = true;
                    ws2.Range("A6:D6").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws2.Range("A6:D6").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    Console.Write("Inserisci HEX per A: ");
                    string hex1 = Console.ReadLine();
                    ws2.Cell("A7").Value = hex1;
                    ws2.Cell("A7").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws2.Cell("A7").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;


                    Console.Write("Inserisci HEX per R: ");
                    string hex2 = Console.ReadLine();
                    ws2.Cell("B7").Value = hex2;
                    ws2.Cell("B7").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws2.Cell("B7").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    Console.Write("Inserisci HEX per G: ");
                    string hex3 = Console.ReadLine();
                    ws2.Cell("C7").Value = hex3;
                    ws2.Cell("C7").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws2.Cell("C7").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;


                    Console.Write("Inserisci HEX per B: ");
                    string hex4 = Console.ReadLine();
                    ws2.Cell("D7").Value = hex4;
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


                    ws2.Cell("A10").Value = ConvertiInDecimale(hex1);
                    ws2.Cell("A10").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws2.Cell("A10").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    ws2.Cell("B10").Value = ConvertiInDecimale(hex2);
                    ws2.Cell("B10").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws2.Cell("B10").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    ws2.Cell("C10").Value = ConvertiInDecimale(hex3);
                    ws2.Cell("C10").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws2.Cell("C10").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    ws2.Cell("D10").Value = ConvertiInDecimale(hex4);
                    ws2.Cell("D10").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws2.Cell("D10").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    static int ConvertiInDecimale(string valoreHex)
                    {
                        if (valoreHex == null)
                        {
                            return 0;
                        }

                        valoreHex = valoreHex.Trim();

                        if (valoreHex.Length > 2)
                        {
                            valoreHex = valoreHex.Substring(0, 2);
                        }

                        if (byte.TryParse(valoreHex, System.Globalization.NumberStyles.HexNumber, null, out byte numeroDecimale))
                        {
                            return numeroDecimale;
                        }

                        return 0;
                    }
                }
                else if (scelta == 3)
                {
                    Console.WriteLine("Hai scelto la conversione Memoria");

                    Console.Write("Inserisci la grandezza della memoria: ");
                    string inputGrandezza = Console.ReadLine();
                    double grandezza = double.TryParse(inputGrandezza, out double val) ? val : 0;

                    var unitaMisura = new List<string> { "Kilobyte", "Megabyte", "Gigabyte", "Terabyte", "Petabyte" };

                    Console.WriteLine("Seleziona l'unità di misura:");
                    for (int i = 0; i < unitaMisura.Count; i++)
                    {
                        Console.WriteLine($"{i + 1}. {unitaMisura[i]}");
                    }

                    Console.Write("Scelta (numero): ");
                    string inputScelta = Console.ReadLine();
                    string umScelta = int.TryParse(inputScelta, out int idx) && idx >= 1 && idx <= unitaMisura.Count
                        ? unitaMisura[idx - 1]
                        : unitaMisura[0];

                    

                    var grandezzaHeader = ws3.Range("A1:C1");
                    grandezzaHeader.Merge();
                    grandezzaHeader.Value = "Grandezza memoria";
                    grandezzaHeader.Style.Font.Bold = true;
                    grandezzaHeader.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    grandezzaHeader.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    var grandezzaInput = ws3.Range("A2:C2");
                    grandezzaInput.Merge();
                    grandezzaInput.Value = grandezza;
                    grandezzaInput.Style.Font.Bold = true;
                    grandezzaInput.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    grandezzaInput.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    ws3.Cell("D1").Value = "U.M";
                    ws3.Cell("D1").Style.Font.Bold = true;
                    ws3.Cell("D1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws3.Cell("D1").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    string listaUm = $"\"{string.Join(",", unitaMisura)}\"";

                    var dvUm = ws3.Cell("D2").CreateDataValidation();
                    dvUm.List(listaUm, true);
                    dvUm.ErrorStyle = XLErrorStyle.Stop;
                    dvUm.ErrorTitle = "Unità non valida";
                    dvUm.ErrorMessage = "Seleziona un'unità di misura dalla tendina (es. Kilobyte, Megabyte, Gigabyte, Terabyte, Petabyte).";

                    ws3.Cell("D2").Value = umScelta;
                    ws3.Cell("D2").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws3.Cell("D2").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    var convHeader = ws3.Range("F1:G1");
                    convHeader.Merge();
                    convHeader.Value = "CONVERSIONE";
                    convHeader.Style.Font.Bold = true;
                    convHeader.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    convHeader.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    var convRisultato = ws3.Range("F2:G2");
                    convRisultato.Merge();
                    convRisultato.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    convRisultato.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                    ws3.Cell("V2").FormulaA1 = "=LOG(A2)/LOG(2)";
                    ws3.Cell("V3").FormulaA1 =
                        "=2^V2 * IF(D2=\"Kilobyte\", 2^10, " +
                        "IF(D2=\"Megabyte\", 2^20, " +
                        "IF(D2=\"Gigabyte\", 2^30, " +
                        "IF(D2=\"Terabyte\", 2^40, " +
                        "IF(D2=\"Petabyte\", 2^50, 1)))))";
                    ws3.Cell("V4").FormulaA1 = "=LOG(V3, 2)";

                    ws3.Cell("F2").FormulaA1 = "=REPT(\"0\", V4/4) & \"...\" & REPT(\"F\", V4/4)";
                    ws3.Range("V2:V4").Style.Font.FontColor = XLColor.White;
                }
                else if (scelta == 4)
                {
                    Console.WriteLine("Uscita dal programma.");
                    break;
                }
                else
                {
                    Console.WriteLine("Scelta non valida. Riprova.");
                }
            }

            workbook.SaveAs(filePath);
            Console.WriteLine($"\nFile creato con successo in: {filePath}");
        }
    }
}