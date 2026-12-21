
namespace Gestor_Monal_prueba.view
{
    partial class Mostrar_Familias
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
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Mostrar_Familias));
            this.pnlMostrarFamilias = new System.Windows.Forms.Panel();
            this.dgvFamilias = new System.Windows.Forms.DataGridView();
            this.id_familia = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.nombre_familia = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.pnlMaestro = new System.Windows.Forms.Panel();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.dgvMaestro_maestro = new System.Windows.Forms.DataGridView();
            this.cmmf_maestro = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.referencia_maestro = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.descripcion_maestro = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.btnBuscarDescripcion_maestro = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.tbDescripcion_maestro = new System.Windows.Forms.TextBox();
            this.pnlMostrarFamilias.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvFamilias)).BeginInit();
            this.pnlMaestro.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvMaestro_maestro)).BeginInit();
            this.SuspendLayout();
            // 
            // pnlMostrarFamilias
            // 
            this.pnlMostrarFamilias.Controls.Add(this.dgvFamilias);
            this.pnlMostrarFamilias.Location = new System.Drawing.Point(12, 12);
            this.pnlMostrarFamilias.Name = "pnlMostrarFamilias";
            this.pnlMostrarFamilias.Size = new System.Drawing.Size(729, 357);
            this.pnlMostrarFamilias.TabIndex = 1;
            this.pnlMostrarFamilias.Visible = false;
            // 
            // dgvFamilias
            // 
            this.dgvFamilias.AllowUserToAddRows = false;
            this.dgvFamilias.AllowUserToDeleteRows = false;
            this.dgvFamilias.AllowUserToOrderColumns = true;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dgvFamilias.AlternatingRowsDefaultCellStyle = dataGridViewCellStyle1;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dgvFamilias.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.dgvFamilias.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvFamilias.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.id_familia,
            this.nombre_familia});
            this.dgvFamilias.Location = new System.Drawing.Point(13, 11);
            this.dgvFamilias.Name = "dgvFamilias";
            this.dgvFamilias.ReadOnly = true;
            this.dgvFamilias.Size = new System.Drawing.Size(703, 343);
            this.dgvFamilias.TabIndex = 1;
            // 
            // id_familia
            // 
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.id_familia.DefaultCellStyle = dataGridViewCellStyle3;
            this.id_familia.HeaderText = "Número";
            this.id_familia.Name = "id_familia";
            this.id_familia.ReadOnly = true;
            // 
            // nombre_familia
            // 
            this.nombre_familia.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            dataGridViewCellStyle4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.nombre_familia.DefaultCellStyle = dataGridViewCellStyle4;
            this.nombre_familia.HeaderText = "Familia";
            this.nombre_familia.Name = "nombre_familia";
            this.nombre_familia.ReadOnly = true;
            // 
            // pnlMaestro
            // 
            this.pnlMaestro.Controls.Add(this.label2);
            this.pnlMaestro.Controls.Add(this.label1);
            this.pnlMaestro.Controls.Add(this.dgvMaestro_maestro);
            this.pnlMaestro.Controls.Add(this.btnBuscarDescripcion_maestro);
            this.pnlMaestro.Controls.Add(this.label3);
            this.pnlMaestro.Controls.Add(this.tbDescripcion_maestro);
            this.pnlMaestro.Location = new System.Drawing.Point(12, 12);
            this.pnlMaestro.Name = "pnlMaestro";
            this.pnlMaestro.Size = new System.Drawing.Size(729, 357);
            this.pnlMaestro.TabIndex = 2;
            this.pnlMaestro.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(212, 336);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(303, 13);
            this.label2.TabIndex = 67;
            this.label2.Text = "Solo cargará las que en algún momento han pasado por Monal";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(104, 323);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(533, 13);
            this.label1.TabIndex = 66;
            this.label1.Text = "Actualmente pueden no salir algunas descripciones, debido a que todavía no se ha " +
    "modificado todo el maestro.";
            // 
            // dgvMaestro_maestro
            // 
            this.dgvMaestro_maestro.AllowUserToAddRows = false;
            this.dgvMaestro_maestro.AllowUserToDeleteRows = false;
            this.dgvMaestro_maestro.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.dgvMaestro_maestro.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvMaestro_maestro.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.cmmf_maestro,
            this.referencia_maestro,
            this.descripcion_maestro});
            this.dgvMaestro_maestro.Location = new System.Drawing.Point(13, 48);
            this.dgvMaestro_maestro.Name = "dgvMaestro_maestro";
            this.dgvMaestro_maestro.ReadOnly = true;
            this.dgvMaestro_maestro.Size = new System.Drawing.Size(703, 272);
            this.dgvMaestro_maestro.TabIndex = 65;
            // 
            // cmmf_maestro
            // 
            this.cmmf_maestro.HeaderText = "CMMF";
            this.cmmf_maestro.Name = "cmmf_maestro";
            this.cmmf_maestro.ReadOnly = true;
            this.cmmf_maestro.Width = 150;
            // 
            // referencia_maestro
            // 
            this.referencia_maestro.HeaderText = "Referencia";
            this.referencia_maestro.Name = "referencia_maestro";
            this.referencia_maestro.ReadOnly = true;
            this.referencia_maestro.Width = 200;
            // 
            // descripcion_maestro
            // 
            this.descripcion_maestro.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.descripcion_maestro.HeaderText = "Descripción";
            this.descripcion_maestro.Name = "descripcion_maestro";
            this.descripcion_maestro.ReadOnly = true;
            // 
            // btnBuscarDescripcion_maestro
            // 
            this.btnBuscarDescripcion_maestro.Anchor = System.Windows.Forms.AnchorStyles.Top;
            this.btnBuscarDescripcion_maestro.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnBuscarDescripcion_maestro.BackgroundImage")));
            this.btnBuscarDescripcion_maestro.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.btnBuscarDescripcion_maestro.Location = new System.Drawing.Point(651, 11);
            this.btnBuscarDescripcion_maestro.Name = "btnBuscarDescripcion_maestro";
            this.btnBuscarDescripcion_maestro.Size = new System.Drawing.Size(34, 31);
            this.btnBuscarDescripcion_maestro.TabIndex = 64;
            this.btnBuscarDescripcion_maestro.UseVisualStyleBackColor = true;
            this.btnBuscarDescripcion_maestro.Click += new System.EventHandler(this.btnBuscarDescripcion_maestro_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(33, 18);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(91, 18);
            this.label3.TabIndex = 63;
            this.label3.Text = "Descripción:";
            // 
            // tbDescripcion_maestro
            // 
            this.tbDescripcion_maestro.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbDescripcion_maestro.Location = new System.Drawing.Point(130, 15);
            this.tbDescripcion_maestro.Name = "tbDescripcion_maestro";
            this.tbDescripcion_maestro.Size = new System.Drawing.Size(515, 24);
            this.tbDescripcion_maestro.TabIndex = 62;
            this.tbDescripcion_maestro.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.tbDescripcion_maestro_KeyPress);
            // 
            // Mostrar_Familias
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(753, 381);
            this.Controls.Add(this.pnlMaestro);
            this.Controls.Add(this.pnlMostrarFamilias);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
            this.Name = "Mostrar_Familias";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Mostrar_Familias";
            this.pnlMostrarFamilias.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dgvFamilias)).EndInit();
            this.pnlMaestro.ResumeLayout(false);
            this.pnlMaestro.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvMaestro_maestro)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion
        private System.Windows.Forms.Panel pnlMostrarFamilias;
        private System.Windows.Forms.DataGridView dgvFamilias;
        private System.Windows.Forms.DataGridViewTextBoxColumn id_familia;
        private System.Windows.Forms.DataGridViewTextBoxColumn nombre_familia;
        private System.Windows.Forms.Panel pnlMaestro;
        private System.Windows.Forms.DataGridView dgvMaestro_maestro;
        private System.Windows.Forms.DataGridViewTextBoxColumn cmmf_maestro;
        private System.Windows.Forms.DataGridViewTextBoxColumn referencia_maestro;
        private System.Windows.Forms.DataGridViewTextBoxColumn descripcion_maestro;
        private System.Windows.Forms.Button btnBuscarDescripcion_maestro;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox tbDescripcion_maestro;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
    }
}