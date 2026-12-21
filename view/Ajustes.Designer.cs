
namespace Gestor_Monal_prueba.view
{
    partial class Ajustes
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
            this.panel1 = new System.Windows.Forms.Panel();
            this.tbConfirm_pass = new System.Windows.Forms.TextBox();
            this.tbNew_pass = new System.Windows.Forms.TextBox();
            this.tbOld_pass = new System.Windows.Forms.TextBox();
            this.btnConfirmar_ajustes = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.lblUsuario_ajustes = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.panel1.SuspendLayout();
            this.SuspendLayout();
            // 
            // panel1
            // 
            this.panel1.BackColor = System.Drawing.Color.White;
            this.panel1.Controls.Add(this.tbConfirm_pass);
            this.panel1.Controls.Add(this.tbNew_pass);
            this.panel1.Controls.Add(this.tbOld_pass);
            this.panel1.Controls.Add(this.btnConfirmar_ajustes);
            this.panel1.Controls.Add(this.label4);
            this.panel1.Controls.Add(this.label3);
            this.panel1.Controls.Add(this.label2);
            this.panel1.Controls.Add(this.lblUsuario_ajustes);
            this.panel1.Controls.Add(this.label1);
            this.panel1.Location = new System.Drawing.Point(12, 12);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(435, 352);
            this.panel1.TabIndex = 0;
            // 
            // tbConfirm_pass
            // 
            this.tbConfirm_pass.Location = new System.Drawing.Point(189, 201);
            this.tbConfirm_pass.Name = "tbConfirm_pass";
            this.tbConfirm_pass.PasswordChar = '*';
            this.tbConfirm_pass.Size = new System.Drawing.Size(200, 24);
            this.tbConfirm_pass.TabIndex = 28;
            // 
            // tbNew_pass
            // 
            this.tbNew_pass.Location = new System.Drawing.Point(191, 141);
            this.tbNew_pass.Name = "tbNew_pass";
            this.tbNew_pass.PasswordChar = '*';
            this.tbNew_pass.Size = new System.Drawing.Size(200, 24);
            this.tbNew_pass.TabIndex = 27;
            // 
            // tbOld_pass
            // 
            this.tbOld_pass.Location = new System.Drawing.Point(189, 83);
            this.tbOld_pass.Name = "tbOld_pass";
            this.tbOld_pass.PasswordChar = '*';
            this.tbOld_pass.Size = new System.Drawing.Size(200, 24);
            this.tbOld_pass.TabIndex = 26;
            // 
            // btnConfirmar_ajustes
            // 
            this.btnConfirmar_ajustes.AutoSize = true;
            this.btnConfirmar_ajustes.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnConfirmar_ajustes.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnConfirmar_ajustes.Location = new System.Drawing.Point(133, 281);
            this.btnConfirmar_ajustes.Name = "btnConfirmar_ajustes";
            this.btnConfirmar_ajustes.Size = new System.Drawing.Size(179, 43);
            this.btnConfirmar_ajustes.TabIndex = 25;
            this.btnConfirmar_ajustes.Text = "Confirmar";
            this.btnConfirmar_ajustes.UseVisualStyleBackColor = false;
            this.btnConfirmar_ajustes.Click += new System.EventHandler(this.btnConfirmar_ajustes_Click);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(44, 205);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(137, 18);
            this.label4.TabIndex = 24;
            this.label4.Text = "Repetir contraseña:";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(44, 144);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(132, 18);
            this.label3.TabIndex = 23;
            this.label3.Text = "Nueva contraseña:";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(44, 86);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(138, 18);
            this.label2.TabIndex = 22;
            this.label2.Text = "Antigua contraseña:";
            // 
            // lblUsuario_ajustes
            // 
            this.lblUsuario_ajustes.AutoSize = true;
            this.lblUsuario_ajustes.Location = new System.Drawing.Point(188, 29);
            this.lblUsuario_ajustes.Name = "lblUsuario_ajustes";
            this.lblUsuario_ajustes.Size = new System.Drawing.Size(12, 18);
            this.lblUsuario_ajustes.TabIndex = 21;
            this.lblUsuario_ajustes.Text = ".";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(108, 29);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(68, 18);
            this.label1.TabIndex = 20;
            this.label1.Text = "Usuario: ";
            // 
            // Ajustes
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(9F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(459, 376);
            this.Controls.Add(this.panel1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.Name = "Ajustes";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Perfil";
            this.panel1.ResumeLayout(false);
            this.panel1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.TextBox tbConfirm_pass;
        private System.Windows.Forms.TextBox tbNew_pass;
        private System.Windows.Forms.TextBox tbOld_pass;
        private System.Windows.Forms.Button btnConfirmar_ajustes;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label lblUsuario_ajustes;
        private System.Windows.Forms.Label label1;
    }
}