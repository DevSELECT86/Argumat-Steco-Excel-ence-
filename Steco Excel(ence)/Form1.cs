using Microsoft.Office.Interop.Excel;
using System;
using System.Windows;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.OleDb;
using System.Diagnostics.Eventing.Reader;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Collections;
using System.Diagnostics;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using System.Net.NetworkInformation;
using System.Threading;
using System.Reflection;
using System.Media;



namespace Steco_Excel_ence_
{
    public partial class Form : System.Windows.Forms.Form
    {
        string nomdutexte;
        string dateAsText;
        string heureateAsText;
        int recordCount;
        string filename;
        string s;
        int counter;
        string pathes;
        int nombredePDF;
        int nombredeDXF;
        int nombredeTAG;
        int nombredeJPEG;




        public Form()
        {
            InitializeComponent();
            this.colonne.SelectedIndex = 0;
            this.bibliotheque.SelectedIndex = 0;
            pathes = "E:\\Documents\\appli arcade\\Steco Excel(ence)\\Test PDF"; // l'adresse de la bibliothèque, à changer ou à ajouter si besoin
            //pathes = "O:\\3_Standards_Clients\\" + bibliotheque.Text; //"O:\\3_Standards_Clients\\Argumat"; l'adresse de la bibliothèque, à changer ou à ajouter si besoin


        }



        private void ouvrir_Click(object sender, EventArgs e)
        {
            readExcel();

        }

        public void killprocess()
        {

            Process[] prc = Process.GetProcesses();

            for (int i = 0, loopTo = prc.Length - 1; i <= loopTo; i++)
            {
                if (prc[i].ProcessName == "EXCEL")
                {
                    prc[i].Kill();
                }
            }
            return;
        }


        public static int GetTableRows(string fileName)
        {
            Microsoft.Office.Interop.Excel.Application xlApp = new Microsoft.Office.Interop.Excel.Application();

            var xlWorkbook = xlApp.Workbooks.Open(@fileName);

            Microsoft.Office.Interop.Excel._Worksheet xlWorksheet = xlWorkbook.Sheets[1];
            Microsoft.Office.Interop.Excel.Range xlRange = xlWorksheet.UsedRange;
            int rowCount = xlRange.Rows.Count;
            return rowCount;
        }


        private void readExcel()
        {
            ouvrir.Enabled = false;
            colonne.Enabled = false;
            bibliotheque.Enabled = false;
            OFD1.Filter = "Données|*.xlsx";
            OFD1.FileName = "";
            OFD1.Title = "Chargement du doc Excel";
            OFD1.ShowDialog();
            if (OFD1.FileName != "")
            {
                StreamReader sr = new StreamReader(OFD1.FileName);
                adresse.Text = Path.GetFileName(OFD1.FileName);
                sr.Close();
                adresse.ForeColor = Color.Red;
                adresse.Text = "en cours...";
                shoot();
                ouvrir.Enabled = true;
                colonne.Enabled = true;
                bibliotheque.Enabled = true;
                return;
            }
            else
            {
                adresse.Text = "en attente...";
                killprocess();
                Organiser.Enabled = false;
                ouvrir.Enabled = true;
                colonne.Enabled = true;
                bibliotheque.Enabled = true;
                return;
            }
        }

        private void scan_Click(object sender, EventArgs e)
        {
        }


        public void shoot()
        {
            adresse.Text = "en cours...";
            StreamReader sr = new StreamReader(OFD1.FileName);
            string filePath = Path.GetFullPath(OFD1.FileName);

            dateAsText = DateTime.Now.ToString("dddd dd MMMM yyyy"); // date
            heureateAsText = DateTime.Now.ToString("HH") + "h" + DateTime.Now.ToString("mm") + "min" + DateTime.Now.ToString("ss") + "s"; // heure

            DirectoryInfo di = Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "//" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText); // création du dossier de reception
            StreamWriter sw = new StreamWriter(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt"); //création du nom de dumpeur
            sr.Close();
            nomdutexte = Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText;

            int nombredeligne = GetTableRows(filePath); //recherche du nombre de lignes

            Microsoft.Office.Interop.Excel.Application excel = new Microsoft.Office.Interop.Excel.Application(); // pour travailler Excel
            Workbook wb; // adresse du document Excel
            Worksheet ws; // page du document Excel
            wb = excel.Workbooks.Open(filePath);
            ws = wb.Worksheets[1]; // feuille 1 

            recordCount = nombredeligne - 1; //nombre de lignes/cellules à dumper

            int counter = 1;
            while (counter <= recordCount) // début d'incrémentation
            {
                Range cell = ws.Range[colonne.Text + counter];
                if (cell.Value == null) // si cellule nulle
                {
                    sw.WriteLine("");
                }
                else
                {
                    sw.WriteLine(cell.Value);
                }
                counter++;  // on incrémente, counter = counter + 1

            }
            if (counter >= recordCount) // fin de l'incrémentation
            {
                sw.WriteLine("");
                sw.WriteLine("-----");
                sw.WriteLine("");
                sw.WriteLine("Fichier dumpé : " + Path.GetFileName(OFD1.FileName)); // indique le nom du fichier texte
                sw.WriteLine("Colonne dumpée : " + colonne.Text); // indique le colonne dumpée dans le fichier texte
                sw.WriteLine("Date du dump : " + dateAsText); // indique la date du dump du fichier texte
                sw.WriteLine("Heure du dump : " + heureateAsText); // indique l'heure du dump du fichier texte
                sw.WriteLine("");
                sw.WriteLine("-----");
                sw.WriteLine("");
                sw.Close();
                wb.Close();
                killprocess(); // on tue tous les processus EXCEL en cours
                Organiser.Enabled = true;
                adresse.ForeColor = System.Drawing.SystemColors.WindowText;
                adresse.Text = Path.GetFileName(OFD1.FileName);
                action.ForeColor = System.Drawing.SystemColors.WindowText;
                action.Text = "en attente..."; // affichage de l'action en cours
                return;
            }

        }
      
        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void Organiser_Click(object sender, EventArgs e)
        {
            action.ForeColor = Color.Red;
            ouvrir.Enabled = false;
            Organiser.Enabled = false;
            colonne.Enabled = false;
            bibliotheque.Enabled = false;

            Stopwatch stopWatch = new Stopwatch();
            stopWatch.Start();

            nombredePDF = 0;
            nombredePDF = 0;
            nombredePDF = 0;
            nombredeJPEG = 0;
            action.Text = ("en cours PDF..."); // affichage de l'action en cours
            Thread PDFer = new Thread(CopiedesfichiersPDF); // évite les freezes
            PDFer.Start();
            PDFer.Join();
            action.Text = ("en cours DXF...\n" + nombredePDF + " PDF récupéré(s)"); // affichage de l'action en cours
            Thread DXFer = new Thread(CopiedesfichiersDXF); // évite les freezes
            DXFer.Start();
            DXFer.Join();
            action.Text = ("en cours TAG...\n" + nombredePDF + " PDF récupéré(s)\n" + nombredeDXF + " DXF récupéré(s)"); // affichage de l'action en cours
            Thread TAGer = new Thread(CopiedesfichiersTAG); // évite les freezes
            TAGer.Start();
            TAGer.Join();
            action.Text = ("en cours JPEG...\n" + nombredePDF + " PDF récupéré(s)\n" + nombredeDXF + " DXF récupéré(s)\n" + nombredeTAG + " TAG récupéré(s)"); // affichage de l'action en cours
            Thread JPEGer = new Thread(CopiedesfichiersJPEG); // évite les freezes
            JPEGer.Start();
            JPEGer.Join();

            action.ForeColor = System.Drawing.SystemColors.WindowText;
            action.Text = ("\n" + nombredePDF + " PDF récupéré(s)\n" + nombredeDXF + " DXF récupéré(s)\n" + nombredeTAG + " TAG récupéré(s)\n" + nombredeJPEG + " JPEG récupéré(s)"); // affichage de l'action en cours
            stopWatch.Stop();
            TimeSpan ts = stopWatch.Elapsed;
            string elapsedTime = String.Format("{0:00}min {1:00}s", ts.Minutes, ts.Seconds); //définition du chrono
            MessageBox.Show("Terminé en " + elapsedTime);
            colonne.Enabled = true;
            bibliotheque.Enabled=true;
            ouvrir.Enabled = true;


        }

            private void CopiedesfichiersPDF()
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/PDF"); // création du dossier de réception

            while (counter <= recordCount)
            {
                filename = sr.ReadLine(); // le nom de fichier à chercher
                string[] fileses = Directory.GetFiles(pathes, filename, SearchOption.AllDirectories);
                foreach (string s in fileses)
                {
                    File.Copy(s, System.Windows.Forms.Application.StartupPath + "/" + nomdutexte  +"/PDF"  + "/" + filename, true);
                    nombredePDF = nombredePDF + 1;

                }
                counter++;

            }
        }
        private void CopiedesfichiersDXF()
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/DXF"); // création du dossier de réception

            while (counter <= recordCount)
            {
                filename = sr.ReadLine(); // le nom de fichier à chercher
                filename = Path.GetFileNameWithoutExtension(filename) + ".dxf"; // le nom de fichier à chercher avec .dxf
                string[] fileses = Directory.GetFiles(pathes, filename, SearchOption.AllDirectories);
                foreach (string s in fileses)
                {
                    File.Copy(s, System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/DXF" + "/" + filename, true);
                    nombredeDXF = nombredeDXF + 1;
                }
                counter++;

            }
        }
        private void CopiedesfichiersTAG()
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/TAG"); // création du dossier de réception

            while (counter <= recordCount)
            {
                filename = sr.ReadLine(); // le nom de fichier à chercher
                filename = Path.GetFileNameWithoutExtension(filename) + ".tag"; // le nom de fichier à chercher avec .tag
                string[] fileses = Directory.GetFiles(pathes, filename, SearchOption.AllDirectories);
                foreach (string s in fileses)
                {
                    File.Copy(s, System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/TAG" + "/" + filename, true);
                    nombredeTAG = nombredeTAG + 1;
                }
                counter++;
                
            }
        }

        private void CopiedesfichiersJPEG()
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/JPEG"); // création du dossier de réception

            while (counter <= recordCount)
            {
                filename = sr.ReadLine(); // le nom de fichier à chercher
                filename = Path.GetFileNameWithoutExtension(filename) + ".JPEG"; // le nom de fichier à chercher avec .JPEG
                string[] fileses = Directory.GetFiles(pathes, filename, SearchOption.AllDirectories);
                foreach (string s in fileses)
                {
                    File.Copy(s, System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/JPEG" + "/" + filename, true);
                    nombredeJPEG = nombredeJPEG + 1;
                }
                counter++;

            }
        }


    }
    }
