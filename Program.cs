using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using SplashScreenApp;

namespace Steco_Excel_ence_
{
    internal static class Program
    {
        /// <summary>
        /// Point d'entrée principal de l'application.
        /// </summary>
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            // Affiche le splash screen
            SplashForm splash = new SplashForm();
            splash.Show();
            Application.DoEvents(); // Permet d'afficher le splash immédiatement

            System.Threading.Thread.Sleep(3000); // Durée d'affichage du splash

            splash.Close();

            // Lance le formulaire principal
           Application.Run(new Form());
        }
    }
}
