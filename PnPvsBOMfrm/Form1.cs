using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO;
using OfficeOpenXml;

namespace PnPvsBOMfrm
{
    public partial class Form1 : Form
    {
        //List<Komponenta> dpZbirka = new List<Komponenta>();
        Dictionary<String, String> dpZbirka = new Dictionary<string, string>();
        //List<Komponenta> xlsxZbirka = new List<Komponenta>();
        Dictionary<String, String> xlsxZbirka = new Dictionary<string, string>();

        String[] dp;
        Point ident = new Point(0);
        Point pozicija = new Point(0);
        Point x = new Point(0);

        public Form1()
        {
            if (int.Parse(System.DateTime.Now.ToString("yyyy")) > 2028)
            {
                MessageBox.Show("License expired. Contact developer at robert.zagar@gmail.com to resolve the issue.");
                Environment.Exit(1);
            }
            InitializeComponent();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            // reset
            dpZbirka = new Dictionary<string, string>();


            // Displays an OpenFileDialog so the user can select a Cursor.  
            OpenFileDialog openFileDialog1 = new OpenFileDialog();
            openFileDialog1.Filter = "DP datoteke (*.dp)|*.dp";
            openFileDialog1.Title = "Izberi DP datoteko";

            // Show the Dialog.
            if (openFileDialog1.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                dp = File.ReadAllLines(openFileDialog1.FileName);
                foreach(String s in dp)
                {
                    if(s.StartsWith("#C "))
                    {
                        Preveri(s);
                    }
                }
                label3.Text = "Datoteka je naložena: najdenih " + dpZbirka.Count() + " komponent";
                label3.ForeColor = Color.Green;
            }
        }

        private void Preveri(String s)
        {
            string a, b;
            a = s.Substring(3, s.IndexOf(" ;") - 3);
            b = s.Substring(s.IndexOf(" ;") + 2);
            b = b.Substring(0, b.IndexOf(" ;"));
            dpZbirka.Add(b, a);
        }



        private void button2_Click(object sender, EventArgs e)
        {
            // reset
            xlsxZbirka = new Dictionary<string, string>();
            ident = new Point(0);
            pozicija = new Point(0);
            x = new Point(0);

            // Displays an OpenFileDialog so the user can select a Cursor.  
            OpenFileDialog openFileDialog1 = new OpenFileDialog();
            openFileDialog1.Filter = "XLSX datoteke (*.xlsx)|*.xlsx";
            openFileDialog1.Title = "Izberi XLSX datoteko";

            // Show the Dialog.  
            if (openFileDialog1.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                FileInfo existingFile = new FileInfo(openFileDialog1.FileName);
                using (ExcelPackage package = new ExcelPackage(existingFile))
                {
                    // get the first worksheet in the workbook
                    ExcelWorksheet worksheet = package.Workbook.Worksheets[1];
                    //Cells only contains references to cells with actual data
                    var cells = worksheet.Cells;
                    var dictionary = cells
                        .GroupBy(c => new { c.Start.Row, c.Start.Column })
                        .ToDictionary(
                            rcg => new KeyValuePair<int, int>(rcg.Key.Row, rcg.Key.Column),
                            rcg => cells[rcg.Key.Row, rcg.Key.Column].Value);

                    foreach (var kvp in dictionary)
                    {
                        try
                        {
                            if ((String)kvp.Value == "IDENT")
                            {
                                ident = new Point(kvp.Key.Key, kvp.Key.Value);
                            }
                        }
                        catch { }
                        try
                        {
                            if ((String)kvp.Value == "POZICIJA")
                            {
                                pozicija = new Point(kvp.Key.Key, kvp.Key.Value);
                            }
                        }
                        catch { }
                        /*
                        try
                        {
                            if ((String)kvp.Value == "TIP")
                            {
                                tip = new Point(kvp.Key.Key, kvp.Key.Value);
                            }
                        }
                        catch { }
                        */
                        if (ident != x && pozicija != x /*&& tip != x*/ )
                            break;
                    }
                    int n = 1;
                    while (n + ident.X < worksheet.Dimension.End.Row)
                    {
                        try
                        {
                            if (preveriPar(dictionary[new KeyValuePair<int, int>(ident.X + n, ident.Y)].ToString(), dictionary[new KeyValuePair<int, int>(pozicija.X + n, pozicija.Y)].ToString()))
                                break;
                        }
                        catch { };
                        n++;
                    }
                }
            }
            label4.Text = "Datoteka je naložena: najdenih " + xlsxZbirka.Count() + " komponent";
            label4.ForeColor = Color.Green;
        }

        private Boolean preveriPar(String i, String p)
        {
            if (i == "IDENT")
                return true;
            if(p == "PCB" || p == "pcb" || p == "Pcb" || p.StartsWith("PCB") || p.StartsWith("pcb") || p.StartsWith("Pcb"))
            {
                //ignore
            }
            else
            {
                string[] cleanp;
                cleanp = p.Split(',');
                for(int m = 0; m < cleanp.Count(); m++)
                {
                    cleanp[m] = RemoveWhitespace(cleanp[m]);
                }
                foreach (String s in cleanp)
                    xlsxZbirka.Add(s,i);
            }

            return false;
        }
        private string RemoveWhitespace(string input)
        {
            return new string(input.ToCharArray()
                .Where(c => !Char.IsWhiteSpace(c))
                .ToArray());
        }

        private void button3_Click(object sender, EventArgs e)
        {
            //reset
            richTextBox1.Clear();

            var diff = dpZbirka.Except(xlsxZbirka).Concat(xlsxZbirka.Except(dpZbirka));

            Dictionary<string, string> finalDiff = new Dictionary<string, string>();
            foreach (KeyValuePair<string, string> kvp in diff)
            {
                if(!finalDiff.ContainsKey(kvp.Key))
                {
                    finalDiff.Add(kvp.Key, kvp.Value);
                }
            }

            if (finalDiff.Count() == 0)
            {
                richTextBox1.AppendText("P&P in kosovnica se popolnoma ujemata." + Environment.NewLine, Color.DarkGreen);
            }
            foreach (KeyValuePair<string, string> kvp in finalDiff)
            {
                    if (dpZbirka.ContainsKey(kvp.Key) && xlsxZbirka.ContainsKey(kvp.Key))
                    {
                        richTextBox1.AppendText("Različna identa na poziciji: " + kvp.Key + " .........P&P ident: " + dpZbirka[kvp.Key] + " .........Kosovnica ident: " + xlsxZbirka[kvp.Key] + Environment.NewLine, Color.Red);
                    }
                    else if (dpZbirka.ContainsKey(kvp.Key) && !(xlsxZbirka.ContainsKey(kvp.Key)))
                    {
                        richTextBox1.AppendText("Pozicija: " + kvp.Key + " je prisotna v P&P in je ni v originalni kosovnici." + Environment.NewLine, Color.DarkRed);
                    }
                    else if (!(dpZbirka.ContainsKey(kvp.Key)) && xlsxZbirka.ContainsKey(kvp.Key))
                    {
                        richTextBox1.AppendText("Pozicija: " + kvp.Key + " je prisotna v originalni kosovnici in je ni v P&P." + Environment.NewLine, Color.DarkMagenta);
                    }
            }


        }
    }

    public static class RichTextBoxExtensions
    {
        public static void AppendText(this RichTextBox box, string text, Color color)
        {
            box.SelectionStart = box.TextLength;
            box.SelectionLength = 0;

            box.SelectionColor = color;
            box.AppendText(text);
            box.SelectionColor = box.ForeColor;
        }
    }
}
