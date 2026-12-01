using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.IO;

namespace excelmerge
{
    class Program
    {
        static void Main(string[] args)
        {
            string ordner = Directory.GetCurrentDirectory();
            string heute = DateTime.Now.ToString("yyyyMMdd");

            // Gesamtdatei vorbereiten
            XLWorkbook gesamt = new XLWorkbook();
            IXLWorksheet blatt = gesamt.AddWorksheet("Gesamt");
            blatt.Cell(1, 1).Value = "Fahrtenbuch - Gesamt";
            blatt.Cell(1, 1).Style.Font.Bold = true;

            string[] ueberschriften = { "Fahrzeug", "Datum", "MitarbeiterNr", "Fahrt", "UhrzeitVon",
                                        "UhrzeitBis", "Dauer", "kmVon", "kmBis", "Strecke" };
            for (int i = 0; i < ueberschriften.Length; i++)
            {
                blatt.Cell(3, i + 1).Value = ueberschriften[i];
                blatt.Cell(3, i + 1).Style.Font.Bold = true;
            }

            int ausgabeZeile = 4;
            List<string> fehlerhafteDateien = new List<string>();

            string[] dateien = Directory.GetFiles(ordner, "*.xlsx");

            foreach (string pfad in dateien)
            {
                string dateiname = Path.GetFileName(pfad);

                // Gesamtdatei und Excel-Temporaerdateien ueberspringen
                if (dateiname.StartsWith("Fahrtenbuch_Gesamt") || dateiname.StartsWith("~$"))
                {
                    continue;
                }

                // Kennzeichen aus dem Dateinamen holen (kennzeichen_lfdnr.xlsx)
                string ohneEndung = Path.GetFileNameWithoutExtension(dateiname);
                string kennzeichen = ohneEndung.Substring(0, ohneEndung.LastIndexOf('_'));

                bool dateiHatFehler = false;
                List<string> gesehen = new List<string>(); // fuer Doubletten

                XLWorkbook wb = new XLWorkbook(pfad);
                IXLWorksheet ws = wb.Worksheet(1);

                // Zeile mit der Ueberschrift "Datum" suchen
                int start = 1;
                while (ws.Cell(start, 1).GetString() != "Datum")
                {
                    start++;
                }
                int letzteZeile = ws.LastRowUsed().RowNumber();

                for (int r = start + 1; r <= letzteZeile; r++)
                {
                    // ---- Doubletten pruefen ----
                    string zeilenText = "";
                    for (int c = 1; c <= 9; c++)
                    {
                        zeilenText = zeilenText + ws.Cell(r, c).GetFormattedString() + "|";
                    }
                    if (gesehen.Contains(zeilenText))
                    {
                        continue; // Doublette -> nicht nochmal schreiben
                    }
                    gesehen.Add(zeilenText);

                    // ---- Fahrzeug ----
                    blatt.Cell(ausgabeZeile, 1).Value = kennzeichen;

                    // ---- Datum (Spalte A) ----
                    if (ws.Cell(r, 1).IsEmpty())
                    {
                        blatt.Cell(ausgabeZeile, 2).Value = "error";
                        dateiHatFehler = true;
                    }
                    else
                    {
                        blatt.Cell(ausgabeZeile, 2).Value = ws.Cell(r, 1).GetDateTime();
                        blatt.Cell(ausgabeZeile, 2).Style.NumberFormat.Format = "dd.MM.yyyy";
                    }

                    // ---- MitarbeiterNr (Spalte B) ----
                    if (ws.Cell(r, 2).IsEmpty())
                    {
                        blatt.Cell(ausgabeZeile, 3).Value = "error";
                        dateiHatFehler = true;
                    }
                    else
                    {
                        blatt.Cell(ausgabeZeile, 3).Value = ws.Cell(r, 2).GetDouble();
                    }

                    // ---- Fahrt (Spalte C) ----
                    if (ws.Cell(r, 3).IsEmpty())
                    {
                        blatt.Cell(ausgabeZeile, 4).Value = "error";
                        dateiHatFehler = true;
                    }
                    else
                    {
                        blatt.Cell(ausgabeZeile, 4).Value = ws.Cell(r, 3).GetString();
                    }

                    // ---- Uhrzeiten (Spalte D und E) ----
                    bool vonFehlt = ws.Cell(r, 4).IsEmpty();
                    bool bisFehlt = ws.Cell(r, 5).IsEmpty();
                    TimeSpan von = TimeSpan.Zero;
                    TimeSpan bis = TimeSpan.Zero;

                    if (!vonFehlt) { von = ws.Cell(r, 4).GetTimeSpan(); }
                    if (!bisFehlt) { bis = ws.Cell(r, 5).GetTimeSpan(); }

                    // vertauscht? dann tauschen
                    if (!vonFehlt && !bisFehlt && von > bis)
                    {
                        TimeSpan hilf = von;
                        von = bis;
                        bis = hilf;
                        dateiHatFehler = true;
                    }

                    if (vonFehlt)
                    {
                        blatt.Cell(ausgabeZeile, 5).Value = "error";
                        dateiHatFehler = true;
                    }
                    else
                    {
                        blatt.Cell(ausgabeZeile, 5).Value = von;
                        blatt.Cell(ausgabeZeile, 5).Style.NumberFormat.Format = "h:mm";
                    }

                    if (bisFehlt)
                    {
                        blatt.Cell(ausgabeZeile, 6).Value = "error";
                        dateiHatFehler = true;
                    }
                    else
                    {
                        blatt.Cell(ausgabeZeile, 6).Value = bis;
                        blatt.Cell(ausgabeZeile, 6).Style.NumberFormat.Format = "h:mm";
                    }

                    // Dauer = Bis - Von (nur wenn beide da sind)
                    if (vonFehlt || bisFehlt)
                    {
                        blatt.Cell(ausgabeZeile, 7).Value = "error";
                    }
                    else
                    {
                        blatt.Cell(ausgabeZeile, 7).Value = bis - von;
                        blatt.Cell(ausgabeZeile, 7).Style.NumberFormat.Format = "h:mm";
                    }

                    // ---- Kilometer (Spalte G und H) ----
                    bool kmVonFehlt = ws.Cell(r, 7).IsEmpty();
                    bool kmBisFehlt = ws.Cell(r, 8).IsEmpty();
                    double kmVon = 0;
                    double kmBis = 0;

                    if (!kmVonFehlt) { kmVon = ws.Cell(r, 7).GetDouble(); }
                    if (!kmBisFehlt) { kmBis = ws.Cell(r, 8).GetDouble(); }

                    // vertauscht? dann tauschen
                    if (!kmVonFehlt && !kmBisFehlt && kmVon > kmBis)
                    {
                        double hilf = kmVon;
                        kmVon = kmBis;
                        kmBis = hilf;
                        dateiHatFehler = true;
                    }

                    if (kmVonFehlt)
                    {
                        blatt.Cell(ausgabeZeile, 8).Value = "error";
                        dateiHatFehler = true;
                    }
                    else
                    {
                        blatt.Cell(ausgabeZeile, 8).Value = kmVon;
                    }

                    if (kmBisFehlt)
                    {
                        blatt.Cell(ausgabeZeile, 9).Value = "error";
                        dateiHatFehler = true;
                    }
                    else
                    {
                        blatt.Cell(ausgabeZeile, 9).Value = kmBis;
                    }

                    // Strecke = kmBis - kmVon
                    if (kmVonFehlt || kmBisFehlt)
                    {
                        blatt.Cell(ausgabeZeile, 10).Value = "error";
                    }
                    else
                    {
                        blatt.Cell(ausgabeZeile, 10).Value = kmBis - kmVon;
                    }

                    ausgabeZeile++;
                }

                wb.Dispose();

                if (dateiHatFehler)
                {
                    fehlerhafteDateien.Add(dateiname);
                }
            }

            // Spaltenbreite anpassen und speichern
            blatt.Columns().AdjustToContents();
            gesamt.SaveAs(Path.Combine(ordner, "Fahrtenbuch_Gesamt_" + heute + ".xlsx"));

            // ErrorLog schreiben
            File.WriteAllLines(Path.Combine(ordner, "ErrorLog_" + heute + ".log"), fehlerhafteDateien);

            Console.WriteLine("Fertig. " + (ausgabeZeile - 4) + " Zeilen geschrieben, "
                              + fehlerhafteDateien.Count + " fehlerhafte Datei(en).");
        }
    }
}