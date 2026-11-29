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
            this.label2 = new System.Windows.Forms.Label();
            this.action = new System.Windows.Forms.Label();
            this.timer1 = new System.Windows.Forms.Timer(this.components);
            this.PDF = new System.Windows.Forms.CheckBox();
            this.DXF = new System.Windows.Forms.CheckBox();
            this.TAG = new System.Windows.Forms.CheckBox();
            this.Tracagepapier = new System.Windows.Forms.CheckBox();
            this.ArecupererBOX = new System.Windows.Forms.GroupBox();
            this.ST = new System.Windows.Forms.CheckBox();
            this.label4 = new System.Windows.Forms.Label();
            this.argumat = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.BiblioAdresse = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.numéro = new System.Windows.Forms.ComboBox();
            this.label8 = new System.Windows.Forms.Label();
            this.tpstracé = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.tpsàtracer = new System.Windows.Forms.TextBox();
            this.label12 = new System.Windows.Forms.Label();
            this.Temps = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.ArecupererBOX.SuspendLayout();
            this.groupBox1.SuspendLayout();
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
            resources.GetString("colonne.Items25"),
            resources.GetString("colonne.Items26"),
            resources.GetString("colonne.Items27"),
            resources.GetString("colonne.Items28"),
            resources.GetString("colonne.Items29"),
            resources.GetString("colonne.Items30"),
            resources.GetString("colonne.Items31")});
            this.colonne.Name = "colonne";
            // 
            // label1
            // 
            resources.ApplyResources(this.label1, "label1");
            this.label1.Name = "label1";
            this.label1.Click += new System.EventHandler(this.label1_Click);
            // 
            // label2
            // 
            resources.ApplyResources(this.label2, "label2");
            this.label2.Name = "label2";
            this.label2.Click += new System.EventHandler(this.label2_Click);
            // 
            // action
            // 
            resources.ApplyResources(this.action, "action");
            this.action.Name = "action";
            // 
            // PDF
            // 
            resources.ApplyResources(this.PDF, "PDF");
            this.PDF.Checked = true;
            this.PDF.CheckState = System.Windows.Forms.CheckState.Checked;
            this.PDF.Name = "PDF";
            this.PDF.UseVisualStyleBackColor = true;
            // 
            // DXF
            // 
            resources.ApplyResources(this.DXF, "DXF");
            this.DXF.Checked = true;
            this.DXF.CheckState = System.Windows.Forms.CheckState.Checked;
            this.DXF.Name = "DXF";
            this.DXF.UseVisualStyleBackColor = true;
            // 
            // TAG
            // 
            resources.ApplyResources(this.TAG, "TAG");
            this.TAG.Checked = true;
            this.TAG.CheckState = System.Windows.Forms.CheckState.Checked;
            this.TAG.Name = "TAG";
            this.TAG.UseVisualStyleBackColor = true;
            // 
            // Tracagepapier
            // 
            resources.ApplyResources(this.Tracagepapier, "Tracagepapier");
            this.Tracagepapier.Checked = true;
            this.Tracagepapier.CheckState = System.Windows.Forms.CheckState.Checked;
            this.Tracagepapier.Name = "Tracagepapier";
            this.Tracagepapier.UseVisualStyleBackColor = true;
            // 
            // ArecupererBOX
            // 
            this.ArecupererBOX.Controls.Add(this.ST);
            this.ArecupererBOX.Controls.Add(this.PDF);
            this.ArecupererBOX.Controls.Add(this.DXF);
            this.ArecupererBOX.Controls.Add(this.Tracagepapier);
            this.ArecupererBOX.Controls.Add(this.TAG);
            resources.ApplyResources(this.ArecupererBOX, "ArecupererBOX");
            this.ArecupererBOX.Name = "ArecupererBOX";
            this.ArecupererBOX.TabStop = false;
            // 
            // ST
            // 
            resources.ApplyResources(this.ST, "ST");
            this.ST.Checked = true;
            this.ST.CheckState = System.Windows.Forms.CheckState.Checked;
            this.ST.Name = "ST";
            this.ST.UseVisualStyleBackColor = true;
            // 
            // label4
            // 
            resources.ApplyResources(this.label4, "label4");
            this.label4.ForeColor = System.Drawing.Color.Red;
            this.label4.Name = "label4";
            // 
            // argumat
            // 
            this.argumat.AllowDrop = true;
            this.argumat.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.FileSystem;
            this.argumat.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.argumat.ForeColor = System.Drawing.SystemColors.MenuHighlight;
            this.argumat.FormattingEnabled = true;
            this.argumat.Items.AddRange(new object[] {
            resources.GetString("argumat.Items"),
            resources.GetString("argumat.Items1"),
            resources.GetString("argumat.Items2"),
            resources.GetString("argumat.Items3"),
            resources.GetString("argumat.Items4"),
            resources.GetString("argumat.Items5"),
            resources.GetString("argumat.Items6"),
            resources.GetString("argumat.Items7"),
            resources.GetString("argumat.Items8"),
            resources.GetString("argumat.Items9"),
            resources.GetString("argumat.Items10"),
            resources.GetString("argumat.Items11"),
            resources.GetString("argumat.Items12"),
            resources.GetString("argumat.Items13"),
            resources.GetString("argumat.Items14"),
            resources.GetString("argumat.Items15"),
            resources.GetString("argumat.Items16"),
            resources.GetString("argumat.Items17"),
            resources.GetString("argumat.Items18"),
            resources.GetString("argumat.Items19"),
            resources.GetString("argumat.Items20"),
            resources.GetString("argumat.Items21"),
            resources.GetString("argumat.Items22"),
            resources.GetString("argumat.Items23"),
            resources.GetString("argumat.Items24"),
            resources.GetString("argumat.Items25"),
            resources.GetString("argumat.Items26"),
            resources.GetString("argumat.Items27"),
            resources.GetString("argumat.Items28"),
            resources.GetString("argumat.Items29"),
            resources.GetString("argumat.Items30"),
            resources.GetString("argumat.Items31")});
            resources.ApplyResources(this.argumat, "argumat");
            this.argumat.Name = "argumat";
            // 
            // label3
            // 
            resources.ApplyResources(this.label3, "label3");
            this.label3.Name = "label3";
            // 
            // label5
            // 
            resources.ApplyResources(this.label5, "label5");
            this.label5.Name = "label5";
            // 
            // BiblioAdresse
            // 
            resources.ApplyResources(this.BiblioAdresse, "BiblioAdresse");
            this.BiblioAdresse.Name = "BiblioAdresse";
            // 
            // label6
            // 
            resources.ApplyResources(this.label6, "label6");
            this.label6.Name = "label6";
            // 
            // label7
            // 
            resources.ApplyResources(this.label7, "label7");
            this.label7.Name = "label7";
            this.label7.Click += new System.EventHandler(this.label7_Click);
            // 
            // numéro
            // 
            this.numéro.AllowDrop = true;
            this.numéro.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.FileSystem;
            this.numéro.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.numéro.ForeColor = System.Drawing.SystemColors.WindowText;
            this.numéro.FormattingEnabled = true;
            this.numéro.Items.AddRange(new object[] {
            resources.GetString("numéro.Items"),
            resources.GetString("numéro.Items1"),
            resources.GetString("numéro.Items2"),
            resources.GetString("numéro.Items3"),
            resources.GetString("numéro.Items4"),
            resources.GetString("numéro.Items5"),
            resources.GetString("numéro.Items6"),
            resources.GetString("numéro.Items7"),
            resources.GetString("numéro.Items8"),
            resources.GetString("numéro.Items9"),
            resources.GetString("numéro.Items10"),
            resources.GetString("numéro.Items11"),
            resources.GetString("numéro.Items12"),
            resources.GetString("numéro.Items13"),
            resources.GetString("numéro.Items14"),
            resources.GetString("numéro.Items15"),
            resources.GetString("numéro.Items16"),
            resources.GetString("numéro.Items17"),
            resources.GetString("numéro.Items18"),
            resources.GetString("numéro.Items19")});
            resources.ApplyResources(this.numéro, "numéro");
            this.numéro.Name = "numéro";
            this.numéro.SelectedIndexChanged += new System.EventHandler(this.comboBox1_SelectedIndexChanged);
            // 
            // label8
            // 
            resources.ApplyResources(this.label8, "label8");
            this.label8.Name = "label8";
            this.label8.Click += new System.EventHandler(this.label8_Click);
            // 
            // tpstracé
            // 
            resources.ApplyResources(this.tpstracé, "tpstracé");
            this.tpstracé.Name = "tpstracé";
            // 
            // label10
            // 
            resources.ApplyResources(this.label10, "label10");
            this.label10.Name = "label10";
            // 
            // label11
            // 
            resources.ApplyResources(this.label11, "label11");
            this.label11.Name = "label11";
            // 
            // tpsàtracer
            // 
            resources.ApplyResources(this.tpsàtracer, "tpsàtracer");
            this.tpsàtracer.Name = "tpsàtracer";
            // 
            // label12
            // 
            resources.ApplyResources(this.label12, "label12");
            this.label12.Name = "label12";
            // 
            // Temps
            // 
            resources.ApplyResources(this.Temps, "Temps");
            this.Temps.Name = "Temps";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label10);
            this.groupBox1.Controls.Add(this.tpstracé);
            this.groupBox1.Controls.Add(this.tpsàtracer);
            this.groupBox1.Controls.Add(this.label11);
            resources.ApplyResources(this.groupBox1, "groupBox1");
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.TabStop = false;
            // 
            // Form
            // 
            resources.ApplyResources(this, "$this");
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.Temps);
            this.Controls.Add(this.label12);
            this.Controls.Add(this.label8);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.numéro);
            this.Controls.Add(this.BiblioAdresse);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.argumat);
            this.Controls.Add(this.ArecupererBOX);
            this.Controls.Add(this.action);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.colonne);
            this.Controls.Add(this.adresse);
            this.Controls.Add(this.ouvrir);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Name = "Form";
            this.ArecupererBOX.ResumeLayout(false);
            this.ArecupererBOX.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion
        private System.Windows.Forms.Button ouvrir;
        private System.Windows.Forms.Label adresse;
        private System.Windows.Forms.OpenFileDialog OFD1;
        public System.Windows.Forms.ComboBox colonne;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label action;
        private System.Windows.Forms.Timer timer1;
        private System.Windows.Forms.CheckBox PDF;
        private System.Windows.Forms.CheckBox DXF;
        private System.Windows.Forms.CheckBox TAG;
        private System.Windows.Forms.CheckBox Tracagepapier;
        private System.Windows.Forms.GroupBox ArecupererBOX;
        private System.Windows.Forms.CheckBox ST;
        private System.Windows.Forms.Label label4;
        public System.Windows.Forms.ComboBox argumat;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox BiblioAdresse;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label7;
        public System.Windows.Forms.ComboBox numéro;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox tpstracé;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.TextBox tpsàtracer;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Label Temps;
        private System.Windows.Forms.GroupBox groupBox1;
    }
}

