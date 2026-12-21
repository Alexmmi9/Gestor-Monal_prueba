
namespace Gestor_Monal_prueba.view
{
    partial class Usuarios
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Usuarios));
            this.tabUsuarios = new System.Windows.Forms.TabControl();
            this.tabPage1 = new System.Windows.Forms.TabPage();
            this.btnConfirmar_crear = new System.Windows.Forms.Button();
            this.cmbPrivilegio_crear = new System.Windows.Forms.ComboBox();
            this.tbPass_crear = new System.Windows.Forms.TextBox();
            this.tbUser_crear = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.tabPage2 = new System.Windows.Forms.TabPage();
            this.btnConfirmar_modificar = new System.Windows.Forms.Button();
            this.label5 = new System.Windows.Forms.Label();
            this.cmbPrivilegio_modificar = new System.Windows.Forms.ComboBox();
            this.cmbUser_modificar = new System.Windows.Forms.ComboBox();
            this.label4 = new System.Windows.Forms.Label();
            this.tabPage3 = new System.Windows.Forms.TabPage();
            this.cmbUser_eliminar = new System.Windows.Forms.ComboBox();
            this.label6 = new System.Windows.Forms.Label();
            this.btnConfirmar_eliminar = new System.Windows.Forms.Button();
            this.btnResetPassword_modificar = new System.Windows.Forms.Button();
            this.tabUsuarios.SuspendLayout();
            this.tabPage1.SuspendLayout();
            this.tabPage2.SuspendLayout();
            this.tabPage3.SuspendLayout();
            this.SuspendLayout();
            // 
            // tabUsuarios
            // 
            this.tabUsuarios.Controls.Add(this.tabPage1);
            this.tabUsuarios.Controls.Add(this.tabPage2);
            this.tabUsuarios.Controls.Add(this.tabPage3);
            this.tabUsuarios.Location = new System.Drawing.Point(3, 6);
            this.tabUsuarios.Name = "tabUsuarios";
            this.tabUsuarios.SelectedIndex = 0;
            this.tabUsuarios.Size = new System.Drawing.Size(453, 357);
            this.tabUsuarios.TabIndex = 0;
            this.tabUsuarios.SelectedIndexChanged += new System.EventHandler(this.tabUsuarios_SelectedIndexChanged);
            // 
            // tabPage1
            // 
            this.tabPage1.Controls.Add(this.btnConfirmar_crear);
            this.tabPage1.Controls.Add(this.cmbPrivilegio_crear);
            this.tabPage1.Controls.Add(this.tbPass_crear);
            this.tabPage1.Controls.Add(this.tbUser_crear);
            this.tabPage1.Controls.Add(this.label3);
            this.tabPage1.Controls.Add(this.label2);
            this.tabPage1.Controls.Add(this.label1);
            this.tabPage1.Location = new System.Drawing.Point(4, 27);
            this.tabPage1.Name = "tabPage1";
            this.tabPage1.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage1.Size = new System.Drawing.Size(445, 326);
            this.tabPage1.TabIndex = 0;
            this.tabPage1.Text = "Crear";
            this.tabPage1.UseVisualStyleBackColor = true;
            // 
            // btnConfirmar_crear
            // 
            this.btnConfirmar_crear.AutoSize = true;
            this.btnConfirmar_crear.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnConfirmar_crear.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnConfirmar_crear.Location = new System.Drawing.Point(130, 246);
            this.btnConfirmar_crear.Name = "btnConfirmar_crear";
            this.btnConfirmar_crear.Size = new System.Drawing.Size(179, 43);
            this.btnConfirmar_crear.TabIndex = 17;
            this.btnConfirmar_crear.Text = "Confirmar";
            this.btnConfirmar_crear.UseVisualStyleBackColor = false;
            this.btnConfirmar_crear.Click += new System.EventHandler(this.btnConfirmar_crear_Click);
            // 
            // cmbPrivilegio_crear
            // 
            this.cmbPrivilegio_crear.BackColor = System.Drawing.Color.White;
            this.cmbPrivilegio_crear.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbPrivilegio_crear.FormattingEnabled = true;
            this.cmbPrivilegio_crear.Location = new System.Drawing.Point(174, 162);
            this.cmbPrivilegio_crear.Name = "cmbPrivilegio_crear";
            this.cmbPrivilegio_crear.Size = new System.Drawing.Size(200, 26);
            this.cmbPrivilegio_crear.TabIndex = 5;
            // 
            // tbPass_crear
            // 
            this.tbPass_crear.Location = new System.Drawing.Point(174, 112);
            this.tbPass_crear.Name = "tbPass_crear";
            this.tbPass_crear.PasswordChar = '*';
            this.tbPass_crear.Size = new System.Drawing.Size(200, 24);
            this.tbPass_crear.TabIndex = 4;
            // 
            // tbUser_crear
            // 
            this.tbUser_crear.Location = new System.Drawing.Point(174, 62);
            this.tbUser_crear.Name = "tbUser_crear";
            this.tbUser_crear.Size = new System.Drawing.Size(200, 24);
            this.tbUser_crear.TabIndex = 3;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(93, 165);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(71, 18);
            this.label3.TabIndex = 2;
            this.label3.Text = "Privilegio:";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(71, 115);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(93, 18);
            this.label2.TabIndex = 1;
            this.label2.Text = "Contraseña: ";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(29, 65);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(139, 18);
            this.label1.TabIndex = 0;
            this.label1.Text = "Nombre de usuario:";
            // 
            // tabPage2
            // 
            this.tabPage2.Controls.Add(this.btnResetPassword_modificar);
            this.tabPage2.Controls.Add(this.btnConfirmar_modificar);
            this.tabPage2.Controls.Add(this.label5);
            this.tabPage2.Controls.Add(this.cmbPrivilegio_modificar);
            this.tabPage2.Controls.Add(this.cmbUser_modificar);
            this.tabPage2.Controls.Add(this.label4);
            this.tabPage2.Location = new System.Drawing.Point(4, 27);
            this.tabPage2.Name = "tabPage2";
            this.tabPage2.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage2.Size = new System.Drawing.Size(445, 326);
            this.tabPage2.TabIndex = 1;
            this.tabPage2.Text = "Modificar";
            this.tabPage2.UseVisualStyleBackColor = true;
            // 
            // btnConfirmar_modificar
            // 
            this.btnConfirmar_modificar.AutoSize = true;
            this.btnConfirmar_modificar.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnConfirmar_modificar.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnConfirmar_modificar.Location = new System.Drawing.Point(130, 246);
            this.btnConfirmar_modificar.Name = "btnConfirmar_modificar";
            this.btnConfirmar_modificar.Size = new System.Drawing.Size(179, 43);
            this.btnConfirmar_modificar.TabIndex = 18;
            this.btnConfirmar_modificar.Text = "Confirmar";
            this.btnConfirmar_modificar.UseVisualStyleBackColor = false;
            this.btnConfirmar_modificar.Click += new System.EventHandler(this.btnConfirmar_modificar_Click);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(52, 132);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(116, 18);
            this.label5.TabIndex = 3;
            this.label5.Text = "Nuevo privilegio:";
            // 
            // cmbPrivilegio_modificar
            // 
            this.cmbPrivilegio_modificar.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbPrivilegio_modificar.FormattingEnabled = true;
            this.cmbPrivilegio_modificar.Location = new System.Drawing.Point(174, 128);
            this.cmbPrivilegio_modificar.Name = "cmbPrivilegio_modificar";
            this.cmbPrivilegio_modificar.Size = new System.Drawing.Size(200, 26);
            this.cmbPrivilegio_modificar.TabIndex = 2;
            // 
            // cmbUser_modificar
            // 
            this.cmbUser_modificar.FormattingEnabled = true;
            this.cmbUser_modificar.Location = new System.Drawing.Point(174, 65);
            this.cmbUser_modificar.Name = "cmbUser_modificar";
            this.cmbUser_modificar.Size = new System.Drawing.Size(200, 26);
            this.cmbUser_modificar.TabIndex = 1;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(29, 65);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(139, 18);
            this.label4.TabIndex = 0;
            this.label4.Text = "Nombre de usuario:";
            // 
            // tabPage3
            // 
            this.tabPage3.Controls.Add(this.cmbUser_eliminar);
            this.tabPage3.Controls.Add(this.label6);
            this.tabPage3.Controls.Add(this.btnConfirmar_eliminar);
            this.tabPage3.Location = new System.Drawing.Point(4, 27);
            this.tabPage3.Name = "tabPage3";
            this.tabPage3.Size = new System.Drawing.Size(445, 326);
            this.tabPage3.TabIndex = 2;
            this.tabPage3.Text = "Eliminar";
            this.tabPage3.UseVisualStyleBackColor = true;
            // 
            // cmbUser_eliminar
            // 
            this.cmbUser_eliminar.FormattingEnabled = true;
            this.cmbUser_eliminar.Location = new System.Drawing.Point(174, 62);
            this.cmbUser_eliminar.Name = "cmbUser_eliminar";
            this.cmbUser_eliminar.Size = new System.Drawing.Size(200, 26);
            this.cmbUser_eliminar.TabIndex = 21;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(29, 65);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(139, 18);
            this.label6.TabIndex = 20;
            this.label6.Text = "Nombre de usuario:";
            // 
            // btnConfirmar_eliminar
            // 
            this.btnConfirmar_eliminar.AutoSize = true;
            this.btnConfirmar_eliminar.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnConfirmar_eliminar.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnConfirmar_eliminar.Location = new System.Drawing.Point(130, 246);
            this.btnConfirmar_eliminar.Name = "btnConfirmar_eliminar";
            this.btnConfirmar_eliminar.Size = new System.Drawing.Size(179, 43);
            this.btnConfirmar_eliminar.TabIndex = 19;
            this.btnConfirmar_eliminar.Text = "Confirmar";
            this.btnConfirmar_eliminar.UseVisualStyleBackColor = false;
            this.btnConfirmar_eliminar.Click += new System.EventHandler(this.btnConfirmar_eliminar_Click);
            // 
            // btnResetPassword_modificar
            // 
            this.btnResetPassword_modificar.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnResetPassword_modificar.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnResetPassword_modificar.BackgroundImage")));
            this.btnResetPassword_modificar.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.btnResetPassword_modificar.Location = new System.Drawing.Point(193, 172);
            this.btnResetPassword_modificar.Name = "btnResetPassword_modificar";
            this.btnResetPassword_modificar.Size = new System.Drawing.Size(55, 52);
            this.btnResetPassword_modificar.TabIndex = 19;
            this.btnResetPassword_modificar.UseVisualStyleBackColor = false;
            this.btnResetPassword_modificar.Click += new System.EventHandler(this.btnResetPassword_modificar_Click);
            this.btnResetPassword_modificar.MouseHover += new System.EventHandler(this.btnResetPassword_modificar_MouseHover);
            // 
            // Usuarios
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(9F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(459, 376);
            this.Controls.Add(this.tabUsuarios);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.Name = "Usuarios";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Usuarios";
            this.tabUsuarios.ResumeLayout(false);
            this.tabPage1.ResumeLayout(false);
            this.tabPage1.PerformLayout();
            this.tabPage2.ResumeLayout(false);
            this.tabPage2.PerformLayout();
            this.tabPage3.ResumeLayout(false);
            this.tabPage3.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabUsuarios;
        private System.Windows.Forms.TabPage tabPage1;
        private System.Windows.Forms.TabPage tabPage2;
        private System.Windows.Forms.TabPage tabPage3;
        private System.Windows.Forms.ComboBox cmbPrivilegio_crear;
        private System.Windows.Forms.TextBox tbPass_crear;
        private System.Windows.Forms.TextBox tbUser_crear;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button btnConfirmar_crear;
        private System.Windows.Forms.Button btnConfirmar_modificar;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.ComboBox cmbPrivilegio_modificar;
        private System.Windows.Forms.ComboBox cmbUser_modificar;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button btnConfirmar_eliminar;
        private System.Windows.Forms.ComboBox cmbUser_eliminar;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Button btnResetPassword_modificar;
    }
}