using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.OleDb;
using System.Diagnostics;
using System.Diagnostics.Eventing.Reader;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Media;
using System.Net.NetworkInformation;
using System.Reflection;
using System.Runtime.Remoting.Contexts;
using System.Runtime.Remoting.Lifetime;
using System.Security.Policy;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web;
using System.Windows;
using System.Windows.Forms;
using Microsoft.Office.Interop.Excel;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Button;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.TrackBar;


namespace Steco_Excel_ence_
{
    public partial class Form : System.Windows.Forms.Form
    {
        string nomdutexte;
        string dateAsText;
        string heureateAsText;
        int recordCount;
        string filename;
        string filename2;
        string filename3;
        string filenameXLS;
        string filenameDWG;
        string s;
        int counter;
        string pathes;
        int nombredePDF;
        int nombredeDXF;
        int nombredeTAG;
        int nombredeJPEG;
        int nombredeST;
        int nombredelignetraitée;
        int nombre;
        StreamWriter st;
        string choix;
        int controle;
        string dossierBase;
        int pourcentage;
        int nombreDeLignessourcePath;
        int nombreDeLignesdestinationPath;
        int nombreDeLignesdestinationPat;


        public Form()
        {
            InitializeComponent();
            this.colonne.SelectedIndex = 5;
            this.argumat.SelectedIndex = 17;
            this.numéro.SelectedIndex = 8;
           // pathes = "O:\\3_Standards_Clients\\Argumat"; // l'adresse de la bibliothèque, à changer ou à ajouter si besoin
            argumat.DropDownStyle = ComboBoxStyle.DropDown;
            argumat.ForeColor = Color.Red;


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
            argumat.Enabled = false;
            numéro.Enabled = false;
            tpstracé.Enabled = false;
            tpsàtracer.Enabled = false;
            groupBox1.Enabled = false;

            action.Text = "en attente...";
            Temps.Text = "";
            OFD1.Filter = "Données|*.xlsx||*.xls";
            OFD1.FileName = "";
            OFD1.Title = "Chargement du doc Excel";
            OFD1.ShowDialog();
            if (OFD1.FileName != "")
            {

                adresse.ForeColor = Color.Blue; 
                adresse.Text = OFD1.FileName;
                Stopwatch stopWatch = new Stopwatch();
                stopWatch.Start();
                killprocess();
                StreamReader sr = new StreamReader(OFD1.FileName);
                adresse.ForeColor = Color.Green;
                adresse.Text = Path.GetFileName(OFD1.FileName);
                sr.Close();
                shoot();
                var lines = File.ReadLines(@System.Windows.Forms.Application.StartupPath + "//" + nomdutexte + "//Liste.txt").Count();
                nombre = lines - 3;
                action.Text = "en attente de " + nombre + " numéros à traiter";
                Go();
                ouvrir.Enabled = true;
                colonne.Enabled = true;
                argumat.Enabled = true;
                numéro.Enabled = true;
                ArecupererBOX.Enabled = true;
                action.Enabled = true;
                Temps.Enabled = true;
                tpstracé.Enabled = true;
                tpsàtracer.Enabled = true;
                groupBox1.Enabled = true;

                stopWatch.Stop();
                TimeSpan ts = stopWatch.Elapsed;
                string elapsedTime = String.Format("{0:00}min {1:00}s", ts.Minutes, ts.Seconds); //définition du chrono
                MessageBox.Show("Opérations terminées en :\n" + elapsedTime, "Steco Excel(ence)");

                return;
            }
            else
            {
                adresse.Text = "en attente...";
                killprocess();
                action.Enabled = false;
                Temps.Enabled = false;
                ArecupererBOX.Enabled = true;
                ouvrir.Enabled = true;
                colonne.Enabled = true;
                argumat.Enabled = true;
                numéro.Enabled = true;
                tpstracé.Enabled = true;
                tpsàtracer.Enabled = true;
                groupBox1.Enabled = true;
                return;
            }
        }

        private void scan_Click(object sender, EventArgs e)
        {
        }


        public void shoot()
        {
            adresse.Text = "création de la Liste des plans de la nomenclature...";
            pathes = BiblioAdresse.Text;
            StreamReader sr = new StreamReader(OFD1.FileName);
            string filePath = Path.GetFullPath(OFD1.FileName);

            dateAsText = DateTime.Now.ToString("dddd dd MMMM yyyy"); // date
            heureateAsText = DateTime.Now.ToString("HH") + "h" + DateTime.Now.ToString("mm") + "min" + DateTime.Now.ToString("ss") + "s"; // heure

            DirectoryInfo di = Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "//" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText); // création du dossier de reception
            StreamWriter sw = new StreamWriter(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt"); //création du nom de dumpeur
            
            using (FileStream fs = File.Create(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien 2.txt")) // création du fichier récap des plans tracé
            {
                // Rien à écrire, on le laisse vide, sera rempli plus tard
            }
            
            sr.Close();
            nomdutexte = Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText;

            int nombredeligne = GetTableRows(filePath); //recherche du nombre de lignes

            Microsoft.Office.Interop.Excel.Application excel = new Microsoft.Office.Interop.Excel.Application(); // pour travailler Excel
            Workbook wb; // adresse du document Excel
            Worksheet ws; // page du document Excel
            wb = excel.Workbooks.Open(filePath);
            ws = wb.Worksheets[1]; // feuille 1 

            recordCount = nombredeligne; //nombre de lignes/cellules à dumper

            int counter = Int32.Parse(numéro.Text) +1;
            while (counter <= recordCount) // début d'incrémentation
            { 
                Range cell = ws.Range[colonne.Text + counter];
                Range cellArgumat = ws.Range[argumat.Text + counter];
                if ((cell.Value != null)  && (cellArgumat.Value != "X") && (cellArgumat.Value != "x")) // si cellule nulle et pas de X dans la colonne Argumat
                {
                    sw.WriteLine(cell.Value);

                }
                counter++;  // on incrémente, counter = counter + 1

            }
            if (counter >= recordCount) // fin de l'incrémentation
            {
               
                sw.Close();
                wb.Close();
                killprocess(); // on tue tous les processus EXCEL en cours
                Reductiondutxt(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
                File.AppendAllText(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt", "-----");
                adresse.ForeColor = System.Drawing.SystemColors.WindowText;
                adresse.ForeColor = Color.Blue;
                adresse.Text = Path.GetFileName(OFD1.FileName);
                action.ForeColor = System.Drawing.SystemColors.WindowText;
                action.Text = "fichier Liste.txt nettoyé et trié, en attente..."; // affichage de l'action en cours
                return;
            }
            

        }
        private void Reductiondutxt(string cheminFichier) // tris : alphabetique et doublons
        {

            // Lire le contenu du fichier
            string contenu = File.ReadAllText(cheminFichier);

            // Supprimer tous les espaces (y compris les tabulations et les retours à la ligne si tu veux)
            string sansEspaces = contenu.Replace(" ", "");

            // Si tu veux aussi supprimer les tabulations et les retours à la ligne :
            // string sansEspaces = contenu.Replace(" ", "").Replace("\t", "").Replace("\n", "").Replace("\r", "");

            // Écrire le contenu modifié dans le même fichier ou un nouveau
            File.WriteAllText(cheminFichier, sansEspaces);

            Console.WriteLine("Tous les espaces ont été supprimés !");

        }
        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void Go()
        {
            action.ForeColor = Color.Red;
            ouvrir.Enabled = false;
            colonne.Enabled = false;
            argumat.Enabled = false;
            numéro.Enabled = false;
            ArecupererBOX.Enabled = false;
            tpstracé.Enabled = false;
            tpsàtracer.Enabled = false;
            groupBox1.Enabled = false;


            recordCount = recordCount - 6;
            nombredePDF = 0;
            nombredeDXF = 0;
            nombredeTAG = 0;
            nombredeJPEG = 0;
            nombredeST = 0;
            nombredelignetraitée = 0;

  
            if (PDF.Checked == true)
            { action.Text = ("recherche de PDF (plans client et STECO)..."); // affichage de l'action recherche de 
                Thread PDFer = new Thread(CopiedesfichiersPDF); // évite les freezes
                choix = "Plans en PDF";
                PDFer.Start();
                PDFer.Join();
            }

            if (DXF.Checked == true) // DXF et DWG
            {
                action.Text = ("recherche de DXF (plan client)...\n\n   " + nombredePDF + " PDF récupéré(s) (plans client et STECO)"); // affichage de l'action recherche de 
                Thread DXFer = new Thread(CopiedesfichiersDXF); // évite les freezes
                choix = "Plans en DXF";
                DXFer.Start();
                DXFer.Join();
            }


            if (TAG.Checked == true)
            {
                action.Text = ("recherche de TAG (traçage informatique)...\n\n   " + nombredePDF + " PDF récupéré(s) (plans client et STECO)\n   " + nombredeDXF + " DXF récupéré(s) (plans client)"); // affichage de l'action recherche de 
                Thread TAGer = new Thread(CopiedesfichiersTag); // évite les freezes
                choix = "Traçages informatiques en TAG";
                TAGer.Start();
                TAGer.Join();
            }

            if (Tracagepapier.Checked == true) // Traçage papier
            {
                action.Text = ("recherche de XLS / JPG (traçage papier)...\n\n   " + nombredePDF + " PDF récupéré(s) (plans client et STECO)\n   " + nombredeDXF + " DXF récupéré(s) (plans client)\n   " + nombredeTAG + " TAG récupéré(s) (traçages informatiques)"); // affichage de l'action recherche de 
                Thread JPEGer = new Thread(CopiedesfichiersJPEG); // évite les freezes Thread JPEGer = new Thread(CopiedesfichiersJPEG); // évite les freezes
                choix = "Traçage papier en XLS et JPG";
                JPEGer.Start();
                JPEGer.Join();
            }

            if (ST.Checked == true) // sous traitance
            {
                action.Text = ("recherche de sous-traitance...\n\n   " + nombredePDF + " PDF récupéré(s) (plans client et STECO)\n   " + nombredeDXF + " DXF récupéré(s) (plans client)\n   " + nombredeTAG + " TAG récupéré(s) (traçages informatiques)\n   " + nombredeST + " XLS / JPG récupéré(s) (traçages papiers) "); // affichage de l'action recherche de
                Thread DWGer = new Thread(CopiefichiersDWG); // évite les freezes Thread DWGer = new Thread(CopiedesfichiersDWG); // évite les freezes
                choix = "Sous-traitance en DWG";
                DWGer.Start();
                DWGer.Join();
            }
            int total = nombredePDF + nombredeDXF + nombredeTAG + nombredeJPEG + nombredeST;


            

                string sourcePath = System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt";
                string destinationPath = System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/---- Liste des plans à tracer.txt";

                try
                {
                    // Copie le fichier. Le second paramètre indique si l'on écrase le fichier destination s'il existe.
                    File.Copy(sourcePath, destinationPath, true);
                    Console.WriteLine("Fichier copié avec succès !");
                }
                catch (IOException ex)
                {
                    Console.WriteLine("Erreur lors de la copie : " + ex.Message);
                }
                dossierBase = BiblioAdresse.Text;
                string cheminFichier = destinationPath;
                FiltrerFichier(cheminFichier, BiblioAdresse.Text);

                nombreDeLignessourcePath = File.ReadAllLines(sourcePath).Length;
                Console.WriteLine($"Le fichier contient {nombreDeLignessourcePath} lignes.");

                nombreDeLignesdestinationPath = File.ReadAllLines(destinationPath).Length;
                Console.WriteLine($"Le fichier contient {destinationPath} lignes.");

                nombreDeLignesdestinationPat = nombreDeLignesdestinationPath - 1;
                pourcentage = nombreDeLignesdestinationPath * 100 / nombreDeLignessourcePath;
            

            SystemSounds.Beep.Play(); 
            action.ForeColor = System.Drawing.SystemColors.WindowText;
            if (Tracagepapier.Checked == true)

            {

                string input1 = tpstracé.Text.Replace(',', '.');
                string input2 = tpsàtracer.Text.Replace(',', '.');

                decimal tpstracéInt;
                if (decimal.TryParse(input1, NumberStyles.Any, CultureInfo.InvariantCulture, out tpstracéInt))
                {
                    int valeurEntiere = (int)tpstracéInt;
                    int valeurArrondie = (int)Math.Round(tpstracéInt);
                }
                else
                {
                    // Le texte n'était pas un nombre valide
                }

                decimal tpsàtracerInt;
                if (decimal.TryParse(input2, NumberStyles.Any, CultureInfo.InvariantCulture, out tpsàtracerInt))
                {
                    int valeurEntiere = (int)tpsàtracerInt;
                    int valeurArrondie = (int)Math.Round(tpsàtracerInt);
                }
                else
                {
                    // Le texte n'était pas un nombre valide
                }



                decimal valeur = ((nombreDeLignessourcePath - nombreDeLignesdestinationPath) * tpstracéInt + tpstracéInt)+ (nombreDeLignesdestinationPath * tpsàtracerInt - tpsàtracerInt);
                TimeSpan temps = TimeSpan.FromMinutes(Convert.ToDouble(valeur));
                Console.WriteLine($"{temps.Hours:D2}:{temps.Minutes:D2}");
                // Résultat : "02:15"



                action.Text = (nombreDeLignessourcePath) + " lignes à traiter (sans ligne de fourniture Argumat mais avec doublons)\n\n"
                    +"Fichier(s) récupéré(s) :     " + total + " fichiers\n   " 
                    + nombredePDF + " PDF récupéré(s) (plans client et STECO)\n   " 
                    + nombredeDXF + " DXF récupéré(s) (plans client)\n   " 
                    + nombredeTAG + " TAG récupéré(s) (traçages informatiques)\n   " 
                    + nombredeJPEG + " XLS / JPG récupéré(s) (traçages papiers) \n   "
                    + nombredeST + " DWG récupéré(s) (sous-traitance)\n\n" 
                    + "Il reste " + pourcentage + "% soit " + nombreDeLignesdestinationPat + " ligne(s) à tracer"; // affichage de l'action recherche de
                Temps.ForeColor = Color.Red; 
                Temps.Text = "Temps de préparation : \n   "
                    + ((nombreDeLignessourcePath - nombreDeLignesdestinationPat) * tpstracéInt) + " min à préparer les plans déjà tracés (doublons inclus)\n   "
                    + (nombreDeLignesdestinationPat * tpsàtracerInt)  + " min à préparer les plans NON tracés (doublons inclus)\n   "
                    + "Soit " + (((nombreDeLignessourcePath - nombreDeLignesdestinationPat) * tpstracéInt) + (nombreDeLignesdestinationPat * tpsàtracerInt)) + " min de prépa total (" + Math.Round((decimal)((((nombreDeLignessourcePath - nombreDeLignesdestinationPath) * tpstracéInt + tpstracéInt) + (nombreDeLignesdestinationPath * tpsàtracerInt - tpsàtracerInt))/60), 2) + " h)"
                    ; // affichage de l'action recherche de 
            }

            pourcentage = nombreDeLignesdestinationPath * 100 / nombreDeLignessourcePath;

            if (Tracagepapier.Checked == false)
            {
                action.Text = ("Fichier(s) récupéré(s) :     " + total + " fichiers\n\n   " + nombredePDF + " PDF récupéré(s) (plans client et STECO)\n   " + nombredeDXF + " DXF récupéré(s) (plans client)\n   " + nombredeTAG + " TAG récupéré(s) (traçages informatiques)\n   " + nombredeJPEG + " XLS / JPG récupéré(s) (traçages papiers) \n   " + nombredeST + " DWG récupéré(s) (sous-traitance)\n"); // affichage de l'action recherche de 
            }

            string cheminFichier1 = System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt";
            string cheminFichier2 = System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien 2.txt";
            using (FileStream fs = File.Create(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien.txt")) // création du fichier récap des plans tracé
            {
                // Rien à écrire, on le laisse vide, sera rempli plus tard
            }

            string cheminFichierDiff = System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien.txt";

            // Lire les lignes des deux fichiers
            var lignes1 = File.ReadAllLines(cheminFichier1).Select(l => l.Trim()).ToHashSet();
            var lignes2 = File.ReadAllLines(cheminFichier2).Select(l => l.Trim()).ToHashSet();

            // Trouver les lignes uniques à chaque fichier
            var differences = lignes1.Except(lignes2).Concat(lignes2.Except(lignes1));

            // Écrire les différences dans le fichier de sortie
            File.WriteAllLines(cheminFichierDiff, differences);

            Console.WriteLine("✅ Lignes différentes enregistrées dans : " + cheminFichierDiff);


            colonne.Enabled = true;
            argumat.Enabled = true;
            numéro.Enabled = true;
            ouvrir.Enabled = true;
            tpstracé.Enabled = true;
            tpsàtracer.Enabled = true;
            groupBox1.Enabled = true;
        }

        public void FiltrerFichier(string cheminFichier, string dossierBase)
        {
            var lignes = File.ReadAllLines(cheminFichier);
            var lignesFiltrees = new List<string>();

            foreach (var ligne in lignes)
            {
                string suffixe = ligne.Length >= 6 ? ligne.Substring(ligne.Length - 6).Trim() : ligne.Trim();
                string cheminDossier = Path.Combine(dossierBase.Trim(), suffixe);

                bool dossierExiste = Directory.Exists(cheminDossier);
                Console.WriteLine($"Test dossier: \"{cheminDossier}\" → Existe: {dossierExiste}");

                if (!dossierExiste)
                {
                    lignesFiltrees.Add(ligne);
                }
                else
                {
                    Console.WriteLine($"Ligne supprimée : \"{ligne}\"");
                }
            }

            File.WriteAllLines(cheminFichier, lignesFiltrees);
            Console.WriteLine("Fichier mis à jour.");
        }





        private void CopiedesfichiersPDF() // plan PDF
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/" + choix); // création du dossier de réception

            while (counter <= recordCount)
            {

                filename = sr.ReadLine(); // le nom de fichier à chercher

                if (filename == ("-----"))
                {
                    return;
                }
                if (filename.Length >= 6)
                { filename = filename.Substring(filename.Length - 6, 6); }

                string folder = pathes + "\\" + filename; //source


                if (Directory.Exists(folder) && filename!= "Thumbs.db")
                {                  

                    List<string> PDF = new List<string> (Directory.GetFiles(folder, "*.pdf"));

                    foreach (string f in PDF)
                    {
                        string fName = f.Substring(pathes.Length + 8);
                        string fNamesource = f.Substring(pathes.Length + 1);
                        string backupDir = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + choix + "\\" + fName;

                        if (!File.Exists(backupDir) == true)
                        {
                            File.Copy(Path.Combine(pathes, fNamesource), backupDir, false);
                            nombredePDF = nombredePDF + 1;
                        }
                    }         
                }            
                counter++;
            }
            sr.Close();
        }

        private void CopiedesfichiersDXF() // plan DXF
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/" + choix); // création du dossier de réception

            while (counter <= recordCount)
            {
                filename = sr.ReadLine(); // le nom de fichier à chercher

                if (filename == ("-----"))
                {
                    return;
                }
                if (filename.Length >= 6)
                { filename = filename.Substring(filename.Length - 6, 6); }

                string folder = pathes + "\\" + filename; //source


                if (Directory.Exists(folder) && filename != "Thumbs.db")
                {               
                    //string[] DXF = Directory.GetFiles(folder, "*.DXF");
                    List<string> DXF = new List<string>(Directory.GetFiles(folder, "*.DXF"));


                    foreach (string f in DXF)
                    {
                        
                        string fName = f.Substring(pathes.Length + 8);
                        string fNamesource = f.Substring(pathes.Length + 1);
                        string backupDir = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + choix + "\\" + fName;

                        if (!File.Exists(backupDir) == true)
                        {
                            File.Copy(Path.Combine(pathes, fNamesource), backupDir, false);
                            nombredeDXF = nombredeDXF + 1;

                        }
                    }
                }
                counter++;
            }
            sr.Close();
        }

        private void CopiedesfichiersTag() // tag informatique
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/" + choix); // création du dossier de réception

            while (counter <= recordCount)
            {

                filename = sr.ReadLine(); // le nom de fichier à chercher

                if (filename == ("-----"))
                {
                    return;
                }
                if (filename.Length >= 6)
                { filename = filename.Substring(filename.Length - 6, 6); }

                string folder = pathes + "\\" + filename; //source


                if (Directory.Exists(folder) && filename != "Thumbs.db")
                {               
                    //string[] TAG = Directory.GetFiles(folder, "*.TAG");
                    List<string> TAG = new List<string>(Directory.GetFiles(folder, "*.TAG"));

                    foreach (string f in TAG)
                    {                        
                        string fName = f.Substring(pathes.Length + 8);
                        string fNamesource = f.Substring(pathes.Length + 1);
                        string backupDir = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + choix + "\\" + fName;

                        if (!File.Exists(backupDir) == true)
                        {
                            File.Copy(Path.Combine(pathes, fNamesource), backupDir, false);
                            nombredeTAG = nombredeTAG + 1;
                        }
                    }
                }
                counter++;
            }
            sr.Close();
        }


        private void CopiedesfichiersJPEG() // Traçage papier
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/" + choix); // création du dossier de réception

    
            while (counter <= recordCount)
            {

                filename2 = sr.ReadLine(); // le nom de fichier à chercher

                if (filename2 == ("-----"))
                {
                    return;
                }
                if (filename2.Length >= 6)
                { filename = filename2.Substring(filename2.Length - 6, 6); 
                
                }

                string folder = pathes + "\\" + filename; //source



                if (Directory.Exists(folder) && filename2 != "Thumbs.db")
                {

                    List<string> JPG= new List<string>(Directory.GetFiles(folder, "*.JPG"));


                    foreach (string f in JPG)
                    {

                        string fName = f.Substring(pathes.Length + 8);
                        string fNamesource = f.Substring(pathes.Length + 1);
                        string backupDir = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + choix + "\\" + fName;

                        if (!File.Exists(backupDir) == true)
                        {
                            File.Copy(Path.Combine(pathes, fNamesource), backupDir, false);
                            nombredeJPEG = nombredeJPEG + 1;
                            string contenuNettoye = filename2.Replace(" ", "");
                            File.AppendAllText(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien 2.txt", contenuNettoye + Environment.NewLine);
                        }
                        nombredelignetraitée = nombredelignetraitée + 1;



                    }


                }
                if (Directory.Exists(folder) && filename2 != "Thumbs.db")
                {                    
                   // string[] XLS = Directory.GetFiles(folder, "*.XLS");
                    List<string> XLS = new List<string>(Directory.GetFiles(folder, "*.XLS"));

                    foreach (string f in XLS)
                    {
                        
                        string fName = f.Substring(pathes.Length + 8);
                        string fNamesource = f.Substring(pathes.Length + 1);
                        string backupDir = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + choix + "\\" + fName;

                        if (!File.Exists(backupDir) == true)
                        {
                            File.Copy(Path.Combine(pathes, fNamesource), backupDir, false);
                            nombredeJPEG = nombredeJPEG + 1;
                            string contenuNettoye = filename2.Replace(" ", "");
                            File.AppendAllText(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien 2.txt", contenuNettoye + Environment.NewLine);
                        }
                        nombredelignetraitée = nombredelignetraitée + 1;

                      }


                }


                counter++;
            }

            

            sr.Close();


           
              
        }
    


        private void CopiefichiersDWG() // sous-traitance
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/" + choix); // création du dossier de réception

            while (counter <= recordCount)
            {
                filename = sr.ReadLine(); // le nom de fichier à chercher

                if (filename == ("-----"))
                {
                    return;
                }
                if (filename.Length >= 6)
                { filename = filename.Substring(filename.Length - 6, 6); }

                string folder = pathes + "\\" + filename; //source


                if (Directory.Exists(folder) && filename != "Thumbs.db")
                {
                   // string[] DWG = Directory.GetFiles(folder, "*.DWG");
                    List<string> DWG = new List<string>(Directory.GetFiles(folder, "*.DWG"));


                    foreach (string f in DWG)
                    {
                        
                        string fName = f.Substring(pathes.Length + 8);
                        string fNamesource = f.Substring(pathes.Length + 1);
                        string backupDir = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + choix + "\\" + fName;

                        if (!File.Exists(backupDir) == true)
                        {
                            File.Copy(Path.Combine(pathes, fNamesource), backupDir, false); 
                            nombredeST = nombredeST + 1;
                        }

                        


                    }
                }
                counter++;
            }
            sr.Close();


        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void label7_Click(object sender, EventArgs e)
        {

        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void label8_Click(object sender, EventArgs e)
        {

        }
    }
    }







