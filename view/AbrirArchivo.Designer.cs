
namespace Gestor_Monal.view
{
    partial class AbrirArchivo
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
            this.btnAbrirArchivo = new System.Windows.Forms.Button();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            this.tbNombreArchivo = new System.Windows.Forms.TextBox();
            this.btnConfirmarAbrirArchivo = new System.Windows.Forms.Button();
            this.SuspendLayout();
            // 
            // btnAbrirArchivo
            // 
            this.btnAbrirArchivo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnAbrirArchivo.Location = new System.Drawing.Point(84, 12);
            this.btnAbrirArchivo.Name = "btnAbrirArchivo";
            this.btnAbrirArchivo.Size = new System.Drawing.Size(99, 44);
            this.btnAbrirArchivo.TabIndex = 0;
            this.btnAbrirArchivo.Text = "Abrir archivo";
            this.btnAbrirArchivo.UseVisualStyleBackColor = false;
            this.btnAbrirArchivo.Click += new System.EventHandler(this.btnAbrirArchivo_Click);
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "openFileDialog1";
            // 
            // tbNombreArchivo
            // 
            this.tbNombreArchivo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbNombreArchivo.Location = new System.Drawing.Point(12, 74);
            this.tbNombreArchivo.Name = "tbNombreArchivo";
            this.tbNombreArchivo.ReadOnly = true;
            this.tbNombreArchivo.Size = new System.Drawing.Size(241, 22);
            this.tbNombreArchivo.TabIndex = 1;
            // 
            // btnConfirmarAbrirArchivo
            // 
            this.btnConfirmarAbrirArchivo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnConfirmarAbrirArchivo.Location = new System.Drawing.Point(84, 116);
            this.btnConfirmarAbrirArchivo.Name = "btnConfirmarAbrirArchivo";
            this.btnConfirmarAbrirArchivo.Size = new System.Drawing.Size(99, 30);
            this.btnConfirmarAbrirArchivo.TabIndex = 2;
            this.btnConfirmarAbrirArchivo.Text = "Importar";
            this.btnConfirmarAbrirArchivo.UseVisualStyleBackColor = false;
            this.btnConfirmarAbrirArchivo.Click += new System.EventHandler(this.btnConfirmarAbrirArchivo_Click);
            // 
            // AbrirArchivo
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(270, 158);
            this.Controls.Add(this.btnConfirmarAbrirArchivo);
            this.Controls.Add(this.tbNombreArchivo);
            this.Controls.Add(this.btnAbrirArchivo);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
            this.Name = "AbrirArchivo";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "OpenFileDialog";
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button btnAbrirArchivo;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
        private System.Windows.Forms.TextBox tbNombreArchivo;
        private System.Windows.Forms.Button btnConfirmarAbrirArchivo;
    }
}