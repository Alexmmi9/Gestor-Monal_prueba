
namespace Gestor_Monal_prueba.view
{
    partial class Mostrar_Cabeceras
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Mostrar_Cabeceras));
            this.dgv_cabeceras = new System.Windows.Forms.DataGridView();
            this.cabecera_rma = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.cabecera_udTotalesAlbaran = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.cabecera_nombre = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.lblTotalPallets_cabeceras = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.pnlQuitarRMA_cabecera = new System.Windows.Forms.Panel();
            this.pnlCabeceras = new System.Windows.Forms.Panel();
            this.pnlReferenciasFueraTiempo = new System.Windows.Forms.Panel();
            this.dgvReferenciasFueraTiempo = new System.Windows.Forms.DataGridView();
            this.label2 = new System.Windows.Forms.Label();
            this.btnValidar_referenciasFueraTiempo = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.rtbExplicacion_referenciasFueraTiempo = new System.Windows.Forms.RichTextBox();
            this.id_referenciaFueraTiempo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.referencia_referenciaFueraTiempo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tiempoMedio_referenciaFueraTiempo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tiempoTardado_referenciaFueraTiempo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tiempoExtra_referenciaFueraTiempo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.explicacion_referenciaFueraTiempo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.dgv_cabeceras)).BeginInit();
            this.pnlCabeceras.SuspendLayout();
            this.pnlReferenciasFueraTiempo.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvReferenciasFueraTiempo)).BeginInit();
            this.SuspendLayout();
            // 
            // dgv_cabeceras
            // 
            this.dgv_cabeceras.AllowUserToAddRows = false;
            this.dgv_cabeceras.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.dgv_cabeceras.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.dgv_cabeceras.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgv_cabeceras.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.cabecera_rma,
            this.cabecera_udTotalesAlbaran,
            this.cabecera_nombre});
            this.dgv_cabeceras.Location = new System.Drawing.Point(12, 41);
            this.dgv_cabeceras.Name = "dgv_cabeceras";
            this.dgv_cabeceras.Size = new System.Drawing.Size(892, 501);
            this.dgv_cabeceras.TabIndex = 1;
            // 
            // cabecera_rma
            // 
            this.cabecera_rma.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.cabecera_rma.HeaderText = "RMA";
            this.cabecera_rma.Name = "cabecera_rma";
            this.cabecera_rma.ReadOnly = true;
            // 
            // cabecera_udTotalesAlbaran
            // 
            this.cabecera_udTotalesAlbaran.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.cabecera_udTotalesAlbaran.HeaderText = "Unidades Totales";
            this.cabecera_udTotalesAlbaran.Name = "cabecera_udTotalesAlbaran";
            this.cabecera_udTotalesAlbaran.ReadOnly = true;
            // 
            // cabecera_nombre
            // 
            this.cabecera_nombre.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.cabecera_nombre.HeaderText = "Cliente";
            this.cabecera_nombre.Name = "cabecera_nombre";
            this.cabecera_nombre.ReadOnly = true;
            // 
            // lblTotalPallets_cabeceras
            // 
            this.lblTotalPallets_cabeceras.AutoSize = true;
            this.lblTotalPallets_cabeceras.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblTotalPallets_cabeceras.Location = new System.Drawing.Point(701, 11);
            this.lblTotalPallets_cabeceras.Name = "lblTotalPallets_cabeceras";
            this.lblTotalPallets_cabeceras.Size = new System.Drawing.Size(0, 20);
            this.lblTotalPallets_cabeceras.TabIndex = 5;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(580, 10);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(120, 20);
            this.label1.TabIndex = 4;
            this.label1.Text = "Total de pallets:";
            // 
            // pnlQuitarRMA_cabecera
            // 
            this.pnlQuitarRMA_cabecera.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.pnlQuitarRMA_cabecera.BackColor = System.Drawing.Color.LightCoral;
            this.pnlQuitarRMA_cabecera.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("pnlQuitarRMA_cabecera.BackgroundImage")));
            this.pnlQuitarRMA_cabecera.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.pnlQuitarRMA_cabecera.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.pnlQuitarRMA_cabecera.Cursor = System.Windows.Forms.Cursors.Hand;
            this.pnlQuitarRMA_cabecera.Location = new System.Drawing.Point(138, 12);
            this.pnlQuitarRMA_cabecera.Name = "pnlQuitarRMA_cabecera";
            this.pnlQuitarRMA_cabecera.Size = new System.Drawing.Size(25, 25);
            this.pnlQuitarRMA_cabecera.TabIndex = 50;
            this.pnlQuitarRMA_cabecera.Click += new System.EventHandler(this.pnlQuitarRMA_cabecera_Click);
            // 
            // pnlCabeceras
            // 
            this.pnlCabeceras.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.pnlCabeceras.Controls.Add(this.pnlQuitarRMA_cabecera);
            this.pnlCabeceras.Controls.Add(this.lblTotalPallets_cabeceras);
            this.pnlCabeceras.Controls.Add(this.label1);
            this.pnlCabeceras.Controls.Add(this.dgv_cabeceras);
            this.pnlCabeceras.Location = new System.Drawing.Point(0, 0);
            this.pnlCabeceras.Name = "pnlCabeceras";
            this.pnlCabeceras.Size = new System.Drawing.Size(915, 556);
            this.pnlCabeceras.TabIndex = 51;
            this.pnlCabeceras.Visible = false;
            // 
            // pnlReferenciasFueraTiempo
            // 
            this.pnlReferenciasFueraTiempo.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.pnlReferenciasFueraTiempo.Controls.Add(this.rtbExplicacion_referenciasFueraTiempo);
            this.pnlReferenciasFueraTiempo.Controls.Add(this.label3);
            this.pnlReferenciasFueraTiempo.Controls.Add(this.btnValidar_referenciasFueraTiempo);
            this.pnlReferenciasFueraTiempo.Controls.Add(this.label2);
            this.pnlReferenciasFueraTiempo.Controls.Add(this.dgvReferenciasFueraTiempo);
            this.pnlReferenciasFueraTiempo.Location = new System.Drawing.Point(0, 0);
            this.pnlReferenciasFueraTiempo.Name = "pnlReferenciasFueraTiempo";
            this.pnlReferenciasFueraTiempo.Size = new System.Drawing.Size(915, 556);
            this.pnlReferenciasFueraTiempo.TabIndex = 52;
            this.pnlReferenciasFueraTiempo.Visible = false;
            // 
            // dgvReferenciasFueraTiempo
            // 
            this.dgvReferenciasFueraTiempo.AllowUserToAddRows = false;
            this.dgvReferenciasFueraTiempo.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.dgvReferenciasFueraTiempo.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.dgvReferenciasFueraTiempo.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvReferenciasFueraTiempo.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.id_referenciaFueraTiempo,
            this.referencia_referenciaFueraTiempo,
            this.tiempoMedio_referenciaFueraTiempo,
            this.tiempoTardado_referenciaFueraTiempo,
            this.tiempoExtra_referenciaFueraTiempo,
            this.explicacion_referenciaFueraTiempo});
            this.dgvReferenciasFueraTiempo.Location = new System.Drawing.Point(12, 122);
            this.dgvReferenciasFueraTiempo.Name = "dgvReferenciasFueraTiempo";
            this.dgvReferenciasFueraTiempo.Size = new System.Drawing.Size(892, 373);
            this.dgvReferenciasFueraTiempo.TabIndex = 2;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(3, 9);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(513, 20);
            this.label2.TabIndex = 3;
            this.label2.Text = "Estas son las referencias realizadas fuera del tiempo medio establecido";
            // 
            // btnValidar_referenciasFueraTiempo
            // 
            this.btnValidar_referenciasFueraTiempo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnValidar_referenciasFueraTiempo.Location = new System.Drawing.Point(775, 504);
            this.btnValidar_referenciasFueraTiempo.Name = "btnValidar_referenciasFueraTiempo";
            this.btnValidar_referenciasFueraTiempo.Size = new System.Drawing.Size(129, 43);
            this.btnValidar_referenciasFueraTiempo.TabIndex = 75;
            this.btnValidar_referenciasFueraTiempo.Text = "VALIDAR";
            this.btnValidar_referenciasFueraTiempo.UseVisualStyleBackColor = false;
            this.btnValidar_referenciasFueraTiempo.Click += new System.EventHandler(this.btnValidar_referenciasFueraTiempo_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(12, 41);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(221, 16);
            this.label3.TabIndex = 76;
            this.label3.Text = "Puedes establecer una explicación:";
            // 
            // rtbExplicacion_referenciasFueraTiempo
            // 
            this.rtbExplicacion_referenciasFueraTiempo.Location = new System.Drawing.Point(251, 40);
            this.rtbExplicacion_referenciasFueraTiempo.Name = "rtbExplicacion_referenciasFueraTiempo";
            this.rtbExplicacion_referenciasFueraTiempo.Size = new System.Drawing.Size(653, 66);
            this.rtbExplicacion_referenciasFueraTiempo.TabIndex = 77;
            this.rtbExplicacion_referenciasFueraTiempo.Text = "";
            // 
            // id_referenciaFueraTiempo
            // 
            this.id_referenciaFueraTiempo.HeaderText = "Id";
            this.id_referenciaFueraTiempo.Name = "id_referenciaFueraTiempo";
            this.id_referenciaFueraTiempo.Visible = false;
            // 
            // referencia_referenciaFueraTiempo
            // 
            this.referencia_referenciaFueraTiempo.HeaderText = "Referencia";
            this.referencia_referenciaFueraTiempo.Name = "referencia_referenciaFueraTiempo";
            this.referencia_referenciaFueraTiempo.ReadOnly = true;
            this.referencia_referenciaFueraTiempo.Width = 120;
            // 
            // tiempoMedio_referenciaFueraTiempo
            // 
            this.tiempoMedio_referenciaFueraTiempo.HeaderText = "Tiempo medio";
            this.tiempoMedio_referenciaFueraTiempo.Name = "tiempoMedio_referenciaFueraTiempo";
            this.tiempoMedio_referenciaFueraTiempo.ReadOnly = true;
            // 
            // tiempoTardado_referenciaFueraTiempo
            // 
            this.tiempoTardado_referenciaFueraTiempo.HeaderText = "Tiempo tardado";
            this.tiempoTardado_referenciaFueraTiempo.Name = "tiempoTardado_referenciaFueraTiempo";
            this.tiempoTardado_referenciaFueraTiempo.ReadOnly = true;
            this.tiempoTardado_referenciaFueraTiempo.Width = 110;
            // 
            // tiempoExtra_referenciaFueraTiempo
            // 
            this.tiempoExtra_referenciaFueraTiempo.HeaderText = "Tiempo extra";
            this.tiempoExtra_referenciaFueraTiempo.Name = "tiempoExtra_referenciaFueraTiempo";
            this.tiempoExtra_referenciaFueraTiempo.ReadOnly = true;
            // 
            // explicacion_referenciaFueraTiempo
            // 
            this.explicacion_referenciaFueraTiempo.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.explicacion_referenciaFueraTiempo.HeaderText = "Explicación por línea (Opcional)";
            this.explicacion_referenciaFueraTiempo.Name = "explicacion_referenciaFueraTiempo";
            // 
            // Mostrar_Cabeceras
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(916, 554);
            this.Controls.Add(this.pnlReferenciasFueraTiempo);
            this.Controls.Add(this.pnlCabeceras);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
            this.Name = "Mostrar_Cabeceras";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Mostrar_Cabeceras";
            ((System.ComponentModel.ISupportInitialize)(this.dgv_cabeceras)).EndInit();
            this.pnlCabeceras.ResumeLayout(false);
            this.pnlCabeceras.PerformLayout();
            this.pnlReferenciasFueraTiempo.ResumeLayout(false);
            this.pnlReferenciasFueraTiempo.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvReferenciasFueraTiempo)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridView dgv_cabeceras;
        private System.Windows.Forms.DataGridViewTextBoxColumn cabecera_rma;
        private System.Windows.Forms.DataGridViewTextBoxColumn cabecera_udTotalesAlbaran;
        private System.Windows.Forms.DataGridViewTextBoxColumn cabecera_nombre;
        private System.Windows.Forms.Label lblTotalPallets_cabeceras;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Panel pnlQuitarRMA_cabecera;
        private System.Windows.Forms.Panel pnlCabeceras;
        private System.Windows.Forms.Panel pnlReferenciasFueraTiempo;
        private System.Windows.Forms.DataGridView dgvReferenciasFueraTiempo;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button btnValidar_referenciasFueraTiempo;
        private System.Windows.Forms.RichTextBox rtbExplicacion_referenciasFueraTiempo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DataGridViewTextBoxColumn id_referenciaFueraTiempo;
        private System.Windows.Forms.DataGridViewTextBoxColumn referencia_referenciaFueraTiempo;
        private System.Windows.Forms.DataGridViewTextBoxColumn tiempoMedio_referenciaFueraTiempo;
        private System.Windows.Forms.DataGridViewTextBoxColumn tiempoTardado_referenciaFueraTiempo;
        private System.Windows.Forms.DataGridViewTextBoxColumn tiempoExtra_referenciaFueraTiempo;
        private System.Windows.Forms.DataGridViewTextBoxColumn explicacion_referenciaFueraTiempo;
    }
}