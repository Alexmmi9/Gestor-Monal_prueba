
namespace Gestor_Monal.view
{
    partial class Progreso
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.pbEstadoMaestro = new System.Windows.Forms.ProgressBar();
            this.SuspendLayout();
            // 
            // pbEstadoMaestro
            // 
            this.pbEstadoMaestro.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.pbEstadoMaestro.Location = new System.Drawing.Point(12, 38);
            this.pbEstadoMaestro.Name = "pbEstadoMaestro";
            this.pbEstadoMaestro.Size = new System.Drawing.Size(340, 31);
            this.pbEstadoMaestro.TabIndex = 2;
            // 
            // Progreso
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(364, 105);
            this.Controls.Add(this.pbEstadoMaestro);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
            this.Name = "Progreso";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.ResumeLayout(false);

        }

        #endregion
        private System.Windows.Forms.ProgressBar pbEstadoMaestro;
    }
}