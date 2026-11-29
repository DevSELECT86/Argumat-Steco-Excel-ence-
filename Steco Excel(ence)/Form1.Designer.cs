namespace Steco_Excel_ence_
{
    partial class Form
    {
        /// <summary>
        /// Variable nécessaire au concepteur.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Nettoyage des ressources utilisées.
        /// </summary>
        /// <param name="disposing">true si les ressources managées doivent être supprimées ; sinon, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Code généré par le Concepteur Windows Form

        /// <summary>
        /// Méthode requise pour la prise en charge du concepteur - ne modifiez pas
        /// le contenu de cette méthode avec l'éditeur de code.
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form));
            this.ouvrir = new System.Windows.Forms.Button();
            this.adresse = new System.Windows.Forms.Label();
            this.OFD1 = new System.Windows.Forms.OpenFileDialog();
            this.colonne = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.Organiser = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.action = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.bibliotheque = new System.Windows.Forms.ComboBox();
            this.timer1 = new System.Windows.Forms.Timer(this.components);
            this.SuspendLayout();
            // 
            // ouvrir
            // 
            resources.ApplyResources(this.ouvrir, "ouvrir");
            this.ouvrir.Name = "ouvrir";
            this.ouvrir.UseVisualStyleBackColor = true;
            this.ouvrir.Click += new System.EventHandler(this.ouvrir_Click);
            // 
            // adresse
            // 
            resources.ApplyResources(this.adresse, "adresse");
            this.adresse.Name = "adresse";
            // 
            // OFD1
            // 
            this.OFD1.FileName = "openFileDialog1";
            // 
            // colonne
            // 
            this.colonne.AllowDrop = true;
            this.colonne.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.FileSystem;
            this.colonne.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            resources.ApplyResources(this.colonne, "colonne");
            this.colonne.ForeColor = System.Drawing.SystemColors.WindowText;
            this.colonne.FormattingEnabled = true;
            this.colonne.Items.AddRange(new object[] {
            resources.GetString("colonne.Items"),
            resources.GetString("colonne.Items1"),
            resources.GetString("colonne.Items2"),
            resources.GetString("colonne.Items3"),
            resources.GetString("colonne.Items4"),
            resources.GetString("colonne.Items5"),
            resources.GetString("colonne.Items6"),
            resources.GetString("colonne.Items7"),
            resources.GetString("colonne.Items8"),
            resources.GetString("colonne.Items9"),
            resources.GetString("colonne.Items10"),
            resources.GetString("colonne.Items11"),
            resources.GetString("colonne.Items12"),
            resources.GetString("colonne.Items13"),
            resources.GetString("colonne.Items14"),
            resources.GetString("colonne.Items15"),
            resources.GetString("colonne.Items16"),
            resources.GetString("colonne.Items17"),
            resources.GetString("colonne.Items18"),
            resources.GetString("colonne.Items19"),
            resources.GetString("colonne.Items20"),
            resources.GetString("colonne.Items21"),
            resources.GetString("colonne.Items22"),
            resources.GetString("colonne.Items23"),
            resources.GetString("colonne.Items24"),
            resources.GetString("colonne.Items25")});
            this.colonne.Name = "colonne";
            // 
            // label1
            // 
            resources.ApplyResources(this.label1, "label1");
            this.label1.Name = "label1";
            this.label1.Click += new System.EventHandler(this.label1_Click);
            // 
            // Organiser
            // 
            resources.ApplyResources(this.Organiser, "Organiser");
            this.Organiser.Name = "Organiser";
            this.Organiser.UseVisualStyleBackColor = true;
            this.Organiser.Click += new System.EventHandler(this.Organiser_Click);
            // 
            // label2
            // 
            resources.ApplyResources(this.label2, "label2");
            this.label2.Name = "label2";
            // 
            // action
            // 
            resources.ApplyResources(this.action, "action");
            this.action.Name = "action";
            // 
            // label3
            // 
            resources.ApplyResources(this.label3, "label3");
            this.label3.Name = "label3";
            // 
            // bibliotheque
            // 
            this.bibliotheque.AllowDrop = true;
            this.bibliotheque.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.FileSystem;
            this.bibliotheque.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            resources.ApplyResources(this.bibliotheque, "bibliotheque");
            this.bibliotheque.ForeColor = System.Drawing.SystemColors.WindowText;
            this.bibliotheque.FormattingEnabled = true;
            this.bibliotheque.Items.AddRange(new object[] {
            resources.GetString("bibliotheque.Items"),
            resources.GetString("bibliotheque.Items1")});
            this.bibliotheque.Name = "bibliotheque";
            // 
            // Form
            // 
            resources.ApplyResources(this, "$this");
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.bibliotheque);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.action);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.Organiser);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.colonne);
            this.Controls.Add(this.adresse);
            this.Controls.Add(this.ouvrir);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Name = "Form";
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion
        private System.Windows.Forms.Button ouvrir;
        private System.Windows.Forms.Label adresse;
        private System.Windows.Forms.OpenFileDialog OFD1;
        public System.Windows.Forms.ComboBox colonne;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button Organiser;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label action;
        private System.Windows.Forms.Label label3;
        public System.Windows.Forms.ComboBox bibliotheque;
        private System.Windows.Forms.Timer timer1;
    }
}

