using System;
using System.Drawing;
using System.Windows.Forms;

namespace SplashScreenApp
{
    public partial class SplashForm : Form
    {
        private Label label1;
        private Timer splashTimer;
        private Timer blinkTimer;
        private bool isVisible = true;

        public SplashForm()
        {
            InitializeComponent();

            this.FormBorderStyle = FormBorderStyle.None;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Shown += SplashForm_Shown; // ← déclenche après affichage
        }

        private void SplashForm_Shown(object sender, EventArgs e)
        {
            // Timer pour fermer le splash après 3 secondes
            splashTimer = new Timer();
            splashTimer.Interval = 3000;
            splashTimer.Tick += (s, args) =>
            {
                splashTimer.Stop();
                blinkTimer.Stop();
                this.Hide();
            };
            splashTimer.Start();

            // Timer pour clignoter le label
            blinkTimer = new Timer();
            blinkTimer.Interval = 50;
            blinkTimer.Tick += (s, args) =>
            {
                label1.Visible = isVisible;
                isVisible = !isVisible;
            };
            blinkTimer.Start();
        }

        private void InitializeComponent()
        {
            this.label1 = new Label();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.Font = new Font("Microsoft Sans Serif", 20F, FontStyle.Bold);
            this.label1.ForeColor = Color.White;
            this.label1.BackColor = Color.Transparent;
            this.label1.Location = new Point(50, 30);
            this.label1.Size = new Size(500, 140);
            this.label1.Text = "⚠️ Fermez Excel avant utilisation\net\nPlacez la page Excel à travailler en 1ère position ⚠️";
            this.label1.TextAlign = ContentAlignment.MiddleCenter;
            // 
            // SplashForm
            // 
            this.BackColor = Color.Black;
            this.ClientSize = new Size(600, 200);
            this.Controls.Add(this.label1);
            this.ResumeLayout(false);
        }
    }
}
