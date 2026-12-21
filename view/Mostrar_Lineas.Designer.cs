
namespace Gestor_Monal_prueba.view
{
    partial class Mostrar_Lineas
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
            this.dgv_lineas = new System.Windows.Forms.DataGridView();
            this.lineas_rma = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.lineas_cmmf = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.lineas_referencia = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.lineas_descripcion = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.lineas_udAlbaran = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.pnlMostrarLineas = new System.Windows.Forms.Panel();
            this.pnlMostrarHojasRutaRMA = new System.Windows.Forms.Panel();
            this.dgvHojasRutaRMA = new System.Windows.Forms.DataGridView();
            this.rma_relacion = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.hojaRuta_relacion = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.dgv_lineas)).BeginInit();
            this.pnlMostrarLineas.SuspendLayout();
            this.pnlMostrarHojasRutaRMA.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvHojasRutaRMA)).BeginInit();
            this.SuspendLayout();
            // 
            // dgv_lineas
            // 
            this.dgv_lineas.AllowUserToAddRows = false;
            this.dgv_lineas.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgv_lineas.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.lineas_rma,
            this.lineas_cmmf,
            this.lineas_referencia,
            this.lineas_descripcion,
            this.lineas_udAlbaran});
            this.dgv_lineas.Location = new System.Drawing.Point(8, 8);
            this.dgv_lineas.Name = "dgv_lineas";
            this.dgv_lineas.Size = new System.Drawing.Size(729, 357);
            this.dgv_lineas.TabIndex = 0;
            // 
            // lineas_rma
            // 
            this.lineas_rma.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.lineas_rma.HeaderText = "RMA";
            this.lineas_rma.Name = "lineas_rma";
            this.lineas_rma.ReadOnly = true;
            // 
            // lineas_cmmf
            // 
            this.lineas_cmmf.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.lineas_cmmf.HeaderText = "CMMF";
            this.lineas_cmmf.Name = "lineas_cmmf";
            this.lineas_cmmf.ReadOnly = true;
            // 
            // lineas_referencia
            // 
            this.lineas_referencia.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.lineas_referencia.HeaderText = "Referencia";
            this.lineas_referencia.Name = "lineas_referencia";
            this.lineas_referencia.ReadOnly = true;
            // 
            // lineas_descripcion
            // 
            this.lineas_descripcion.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.lineas_descripcion.HeaderText = "Descripción";
            this.lineas_descripcion.Name = "lineas_descripcion";
            this.lineas_descripcion.ReadOnly = true;
            // 
            // lineas_udAlbaran
            // 
            this.lineas_udAlbaran.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.lineas_udAlbaran.HeaderText = "Unidades pedido";
            this.lineas_udAlbaran.Name = "lineas_udAlbaran";
            this.lineas_udAlbaran.ReadOnly = true;
            // 
            // pnlMostrarLineas
            // 
            this.pnlMostrarLineas.Controls.Add(this.dgv_lineas);
            this.pnlMostrarLineas.Location = new System.Drawing.Point(4, 4);
            this.pnlMostrarLineas.Name = "pnlMostrarLineas";
            this.pnlMostrarLineas.Size = new System.Drawing.Size(745, 374);
            this.pnlMostrarLineas.TabIndex = 1;
            this.pnlMostrarLineas.Visible = false;
            // 
            // pnlMostrarHojasRutaRMA
            // 
            this.pnlMostrarHojasRutaRMA.Controls.Add(this.dgvHojasRutaRMA);
            this.pnlMostrarHojasRutaRMA.Location = new System.Drawing.Point(4, 3);
            this.pnlMostrarHojasRutaRMA.Name = "pnlMostrarHojasRutaRMA";
            this.pnlMostrarHojasRutaRMA.Size = new System.Drawing.Size(745, 374);
            this.pnlMostrarHojasRutaRMA.TabIndex = 2;
            this.pnlMostrarHojasRutaRMA.Visible = false;
            // 
            // dgvHojasRutaRMA
            // 
            this.dgvHojasRutaRMA.AllowUserToAddRows = false;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dgvHojasRutaRMA.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.dgvHojasRutaRMA.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvHojasRutaRMA.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.rma_relacion,
            this.hojaRuta_relacion});
            this.dgvHojasRutaRMA.Location = new System.Drawing.Point(8, 8);
            this.dgvHojasRutaRMA.Name = "dgvHojasRutaRMA";
            this.dgvHojasRutaRMA.Size = new System.Drawing.Size(729, 357);
            this.dgvHojasRutaRMA.TabIndex = 0;
            // 
            // rma_relacion
            // 
            this.rma_relacion.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.rma_relacion.DefaultCellStyle = dataGridViewCellStyle2;
            this.rma_relacion.HeaderText = "RMA";
            this.rma_relacion.Name = "rma_relacion";
            this.rma_relacion.ReadOnly = true;
            // 
            // hojaRuta_relacion
            // 
            this.hojaRuta_relacion.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.hojaRuta_relacion.DefaultCellStyle = dataGridViewCellStyle3;
            this.hojaRuta_relacion.HeaderText = "Identificador hoja de ruta";
            this.hojaRuta_relacion.Name = "hojaRuta_relacion";
            this.hojaRuta_relacion.ReadOnly = true;
            // 
            // Mostrar_Lineas
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.AutoSize = true;
            this.ClientSize = new System.Drawing.Size(753, 381);
            this.Controls.Add(this.pnlMostrarHojasRutaRMA);
            this.Controls.Add(this.pnlMostrarLineas);
            this.Cursor = System.Windows.Forms.Cursors.Default;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
            this.Name = "Mostrar_Lineas";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Mostrar líneas";
            ((System.ComponentModel.ISupportInitialize)(this.dgv_lineas)).EndInit();
            this.pnlMostrarLineas.ResumeLayout(false);
            this.pnlMostrarHojasRutaRMA.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dgvHojasRutaRMA)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridView dgv_lineas;
        private System.Windows.Forms.DataGridViewTextBoxColumn lineas_rma;
        private System.Windows.Forms.DataGridViewTextBoxColumn lineas_cmmf;
        private System.Windows.Forms.DataGridViewTextBoxColumn lineas_referencia;
        private System.Windows.Forms.DataGridViewTextBoxColumn lineas_descripcion;
        private System.Windows.Forms.DataGridViewTextBoxColumn lineas_udAlbaran;
        private System.Windows.Forms.Panel pnlMostrarLineas;
        private System.Windows.Forms.Panel pnlMostrarHojasRutaRMA;
        private System.Windows.Forms.DataGridView dgvHojasRutaRMA;
        private System.Windows.Forms.DataGridViewTextBoxColumn rma_relacion;
        private System.Windows.Forms.DataGridViewTextBoxColumn hojaRuta_relacion;
    }
}