
namespace Gestor_Monal.view
{
    partial class Mostrar_CabecerasPallet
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Mostrar_CabecerasPallet));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.dgv_cabecerasPallet = new System.Windows.Forms.DataGridView();
            this.idPallet_cabecerasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.nombrePallet_cabecerasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tipoPallet_cabecerasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.unidades_cabecerasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.unidadesVarios_cabecerasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.unidadesChManual_cabecerasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.unidadesTratadas_cabecerasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.fechaApertura_cabecerasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.fechaCierre_cabecerasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.pnlCabecerasPallet = new System.Windows.Forms.Panel();
            this.label5 = new System.Windows.Forms.Label();
            this.cmbEstado_cabecerasPallet = new System.Windows.Forms.ComboBox();
            this.label9 = new System.Windows.Forms.Label();
            this.cmbTipo_cabecerasPallet = new System.Windows.Forms.ComboBox();
            this.btnMovCh_cabecerasPallet = new System.Windows.Forms.Button();
            this.label8 = new System.Windows.Forms.Label();
            this.cmbProcedencia_cabecerasPallet = new System.Windows.Forms.ComboBox();
            this.lblNombreCamion_cabecerasPallet = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.pnlLineasPallet = new System.Windows.Forms.Panel();
            this.lblPallet_lineasPallet = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.lblCamion_lineasPallet = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.lblInfoMovCh_lineasPallet = new System.Windows.Forms.Label();
            this.btnMovCh_lineasPallet = new System.Windows.Forms.Button();
            this.cbSeleccionarTodo_lineasPallet = new System.Windows.Forms.CheckBox();
            this.label3 = new System.Windows.Forms.Label();
            this.cmbEstado_lineasPallet = new System.Windows.Forms.ComboBox();
            this.btnBuscar_lineasPallet = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.cmbProcedencia_lineasPallet = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.cmbTipo_lineasPallet = new System.Windows.Forms.ComboBox();
            this.pnlAtras_lineasPallet = new System.Windows.Forms.Panel();
            this.dgvLineasPallet = new System.Windows.Forms.DataGridView();
            this.id_lineasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.contador_lineasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.rma_lineasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.cmmf_lineasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.referencia_lineasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.fechaEntrada_lineasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.fechaTest_lineasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.fechaAbono_lineasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.numeroAbono_lineasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.movCHManual_lineasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.fechaMovChManual_lineasPallet = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.dgv_cabecerasPallet)).BeginInit();
            this.pnlCabecerasPallet.SuspendLayout();
            this.pnlLineasPallet.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvLineasPallet)).BeginInit();
            this.SuspendLayout();
            // 
            // dgv_cabecerasPallet
            // 
            this.dgv_cabecerasPallet.AllowUserToAddRows = false;
            this.dgv_cabecerasPallet.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dgv_cabecerasPallet.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.dgv_cabecerasPallet.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgv_cabecerasPallet.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.idPallet_cabecerasPallet,
            this.nombrePallet_cabecerasPallet,
            this.tipoPallet_cabecerasPallet,
            this.unidades_cabecerasPallet,
            this.unidadesVarios_cabecerasPallet,
            this.unidadesChManual_cabecerasPallet,
            this.unidadesTratadas_cabecerasPallet,
            this.fechaApertura_cabecerasPallet,
            this.fechaCierre_cabecerasPallet});
            this.dgv_cabecerasPallet.Location = new System.Drawing.Point(9, 56);
            this.dgv_cabecerasPallet.Name = "dgv_cabecerasPallet";
            this.dgv_cabecerasPallet.Size = new System.Drawing.Size(1169, 494);
            this.dgv_cabecerasPallet.TabIndex = 2;
            this.dgv_cabecerasPallet.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgv_cabecerasPallet_CellDoubleClick);
            // 
            // idPallet_cabecerasPallet
            // 
            this.idPallet_cabecerasPallet.FillWeight = 60F;
            this.idPallet_cabecerasPallet.HeaderText = "Id pallet";
            this.idPallet_cabecerasPallet.Name = "idPallet_cabecerasPallet";
            this.idPallet_cabecerasPallet.ReadOnly = true;
            this.idPallet_cabecerasPallet.Width = 150;
            // 
            // nombrePallet_cabecerasPallet
            // 
            this.nombrePallet_cabecerasPallet.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.nombrePallet_cabecerasPallet.HeaderText = "Nombre pallet";
            this.nombrePallet_cabecerasPallet.Name = "nombrePallet_cabecerasPallet";
            this.nombrePallet_cabecerasPallet.ReadOnly = true;
            // 
            // tipoPallet_cabecerasPallet
            // 
            this.tipoPallet_cabecerasPallet.HeaderText = "Tipo";
            this.tipoPallet_cabecerasPallet.Name = "tipoPallet_cabecerasPallet";
            this.tipoPallet_cabecerasPallet.ReadOnly = true;
            // 
            // unidades_cabecerasPallet
            // 
            this.unidades_cabecerasPallet.HeaderText = "Unidades Totales";
            this.unidades_cabecerasPallet.Name = "unidades_cabecerasPallet";
            this.unidades_cabecerasPallet.ReadOnly = true;
            this.unidades_cabecerasPallet.Width = 75;
            // 
            // unidadesVarios_cabecerasPallet
            // 
            this.unidadesVarios_cabecerasPallet.HeaderText = "Unidades varios";
            this.unidadesVarios_cabecerasPallet.Name = "unidadesVarios_cabecerasPallet";
            this.unidadesVarios_cabecerasPallet.ReadOnly = true;
            this.unidadesVarios_cabecerasPallet.Width = 75;
            // 
            // unidadesChManual_cabecerasPallet
            // 
            this.unidadesChManual_cabecerasPallet.HeaderText = "Unidades Ch Manual";
            this.unidadesChManual_cabecerasPallet.Name = "unidadesChManual_cabecerasPallet";
            this.unidadesChManual_cabecerasPallet.ReadOnly = true;
            this.unidadesChManual_cabecerasPallet.Width = 85;
            // 
            // unidadesTratadas_cabecerasPallet
            // 
            this.unidadesTratadas_cabecerasPallet.HeaderText = "Unidades tratadas";
            this.unidadesTratadas_cabecerasPallet.Name = "unidadesTratadas_cabecerasPallet";
            this.unidadesTratadas_cabecerasPallet.ReadOnly = true;
            this.unidadesTratadas_cabecerasPallet.Width = 85;
            // 
            // fechaApertura_cabecerasPallet
            // 
            this.fechaApertura_cabecerasPallet.HeaderText = "Fecha apertura";
            this.fechaApertura_cabecerasPallet.Name = "fechaApertura_cabecerasPallet";
            this.fechaApertura_cabecerasPallet.ReadOnly = true;
            this.fechaApertura_cabecerasPallet.Width = 120;
            // 
            // fechaCierre_cabecerasPallet
            // 
            this.fechaCierre_cabecerasPallet.HeaderText = "Fecha cierre";
            this.fechaCierre_cabecerasPallet.Name = "fechaCierre_cabecerasPallet";
            this.fechaCierre_cabecerasPallet.ReadOnly = true;
            this.fechaCierre_cabecerasPallet.Width = 120;
            // 
            // pnlCabecerasPallet
            // 
            this.pnlCabecerasPallet.Controls.Add(this.label5);
            this.pnlCabecerasPallet.Controls.Add(this.cmbEstado_cabecerasPallet);
            this.pnlCabecerasPallet.Controls.Add(this.label9);
            this.pnlCabecerasPallet.Controls.Add(this.cmbTipo_cabecerasPallet);
            this.pnlCabecerasPallet.Controls.Add(this.btnMovCh_cabecerasPallet);
            this.pnlCabecerasPallet.Controls.Add(this.label8);
            this.pnlCabecerasPallet.Controls.Add(this.cmbProcedencia_cabecerasPallet);
            this.pnlCabecerasPallet.Controls.Add(this.lblNombreCamion_cabecerasPallet);
            this.pnlCabecerasPallet.Controls.Add(this.label7);
            this.pnlCabecerasPallet.Controls.Add(this.dgv_cabecerasPallet);
            this.pnlCabecerasPallet.Location = new System.Drawing.Point(3, 3);
            this.pnlCabecerasPallet.Name = "pnlCabecerasPallet";
            this.pnlCabecerasPallet.Size = new System.Drawing.Size(1181, 570);
            this.pnlCabecerasPallet.TabIndex = 3;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(809, 23);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(54, 16);
            this.label5.TabIndex = 70;
            this.label5.Text = "Estado:";
            // 
            // cmbEstado_cabecerasPallet
            // 
            this.cmbEstado_cabecerasPallet.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbEstado_cabecerasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbEstado_cabecerasPallet.FormattingEnabled = true;
            this.cmbEstado_cabecerasPallet.Items.AddRange(new object[] {
            "Todos",
            "Pendientes",
            "Tratados"});
            this.cmbEstado_cabecerasPallet.Location = new System.Drawing.Point(869, 20);
            this.cmbEstado_cabecerasPallet.Name = "cmbEstado_cabecerasPallet";
            this.cmbEstado_cabecerasPallet.Size = new System.Drawing.Size(202, 24);
            this.cmbEstado_cabecerasPallet.TabIndex = 69;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(298, 23);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(39, 16);
            this.label9.TabIndex = 68;
            this.label9.Text = "Tipo:";
            // 
            // cmbTipo_cabecerasPallet
            // 
            this.cmbTipo_cabecerasPallet.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbTipo_cabecerasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbTipo_cabecerasPallet.FormattingEnabled = true;
            this.cmbTipo_cabecerasPallet.Items.AddRange(new object[] {
            "Todos",
            "Test",
            "Parcel",
            "Market Place",
            "Acer",
            "Roturas",
            "Agora manual",
            "No Seb"});
            this.cmbTipo_cabecerasPallet.Location = new System.Drawing.Point(343, 20);
            this.cmbTipo_cabecerasPallet.Name = "cmbTipo_cabecerasPallet";
            this.cmbTipo_cabecerasPallet.Size = new System.Drawing.Size(177, 24);
            this.cmbTipo_cabecerasPallet.TabIndex = 67;
            // 
            // btnMovCh_cabecerasPallet
            // 
            this.btnMovCh_cabecerasPallet.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.btnMovCh_cabecerasPallet.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnMovCh_cabecerasPallet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.btnMovCh_cabecerasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnMovCh_cabecerasPallet.Location = new System.Drawing.Point(1077, 10);
            this.btnMovCh_cabecerasPallet.Name = "btnMovCh_cabecerasPallet";
            this.btnMovCh_cabecerasPallet.Size = new System.Drawing.Size(100, 40);
            this.btnMovCh_cabecerasPallet.TabIndex = 66;
            this.btnMovCh_cabecerasPallet.Text = "Mov CH";
            this.btnMovCh_cabecerasPallet.UseVisualStyleBackColor = false;
            this.btnMovCh_cabecerasPallet.Click += new System.EventHandler(this.btnMovCh_cabecerasPallet_Click);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(530, 23);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(88, 16);
            this.label8.TabIndex = 62;
            this.label8.Text = "Procedencia:";
            // 
            // cmbProcedencia_cabecerasPallet
            // 
            this.cmbProcedencia_cabecerasPallet.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbProcedencia_cabecerasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbProcedencia_cabecerasPallet.FormattingEnabled = true;
            this.cmbProcedencia_cabecerasPallet.Items.AddRange(new object[] {
            "Todos",
            "España",
            "Portugal"});
            this.cmbProcedencia_cabecerasPallet.Location = new System.Drawing.Point(624, 20);
            this.cmbProcedencia_cabecerasPallet.Name = "cmbProcedencia_cabecerasPallet";
            this.cmbProcedencia_cabecerasPallet.Size = new System.Drawing.Size(170, 24);
            this.cmbProcedencia_cabecerasPallet.TabIndex = 61;
            // 
            // lblNombreCamion_cabecerasPallet
            // 
            this.lblNombreCamion_cabecerasPallet.AutoSize = true;
            this.lblNombreCamion_cabecerasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblNombreCamion_cabecerasPallet.Location = new System.Drawing.Point(95, 17);
            this.lblNombreCamion_cabecerasPallet.Name = "lblNombreCamion_cabecerasPallet";
            this.lblNombreCamion_cabecerasPallet.Size = new System.Drawing.Size(0, 24);
            this.lblNombreCamion_cabecerasPallet.TabIndex = 58;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(9, 17);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(80, 24);
            this.label7.TabIndex = 57;
            this.label7.Text = "Camión:";
            // 
            // pnlLineasPallet
            // 
            this.pnlLineasPallet.Controls.Add(this.lblPallet_lineasPallet);
            this.pnlLineasPallet.Controls.Add(this.label6);
            this.pnlLineasPallet.Controls.Add(this.lblCamion_lineasPallet);
            this.pnlLineasPallet.Controls.Add(this.label4);
            this.pnlLineasPallet.Controls.Add(this.lblInfoMovCh_lineasPallet);
            this.pnlLineasPallet.Controls.Add(this.btnMovCh_lineasPallet);
            this.pnlLineasPallet.Controls.Add(this.cbSeleccionarTodo_lineasPallet);
            this.pnlLineasPallet.Controls.Add(this.label3);
            this.pnlLineasPallet.Controls.Add(this.cmbEstado_lineasPallet);
            this.pnlLineasPallet.Controls.Add(this.btnBuscar_lineasPallet);
            this.pnlLineasPallet.Controls.Add(this.label2);
            this.pnlLineasPallet.Controls.Add(this.cmbProcedencia_lineasPallet);
            this.pnlLineasPallet.Controls.Add(this.label1);
            this.pnlLineasPallet.Controls.Add(this.cmbTipo_lineasPallet);
            this.pnlLineasPallet.Controls.Add(this.pnlAtras_lineasPallet);
            this.pnlLineasPallet.Controls.Add(this.dgvLineasPallet);
            this.pnlLineasPallet.Location = new System.Drawing.Point(2, 3);
            this.pnlLineasPallet.Name = "pnlLineasPallet";
            this.pnlLineasPallet.Size = new System.Drawing.Size(1181, 570);
            this.pnlLineasPallet.TabIndex = 4;
            this.pnlLineasPallet.Visible = false;
            // 
            // lblPallet_lineasPallet
            // 
            this.lblPallet_lineasPallet.AutoSize = true;
            this.lblPallet_lineasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblPallet_lineasPallet.Location = new System.Drawing.Point(440, 10);
            this.lblPallet_lineasPallet.Name = "lblPallet_lineasPallet";
            this.lblPallet_lineasPallet.Size = new System.Drawing.Size(0, 24);
            this.lblPallet_lineasPallet.TabIndex = 58;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(374, 10);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(60, 24);
            this.label6.TabIndex = 57;
            this.label6.Text = "Pallet:";
            // 
            // lblCamion_lineasPallet
            // 
            this.lblCamion_lineasPallet.AutoSize = true;
            this.lblCamion_lineasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblCamion_lineasPallet.Location = new System.Drawing.Point(149, 10);
            this.lblCamion_lineasPallet.Name = "lblCamion_lineasPallet";
            this.lblCamion_lineasPallet.Size = new System.Drawing.Size(0, 24);
            this.lblCamion_lineasPallet.TabIndex = 56;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(63, 10);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(80, 24);
            this.label4.TabIndex = 55;
            this.label4.Text = "Camión:";
            // 
            // lblInfoMovCh_lineasPallet
            // 
            this.lblInfoMovCh_lineasPallet.AutoSize = true;
            this.lblInfoMovCh_lineasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblInfoMovCh_lineasPallet.Location = new System.Drawing.Point(718, 17);
            this.lblInfoMovCh_lineasPallet.Name = "lblInfoMovCh_lineasPallet";
            this.lblInfoMovCh_lineasPallet.Size = new System.Drawing.Size(354, 13);
            this.lblInfoMovCh_lineasPallet.TabIndex = 54;
            this.lblInfoMovCh_lineasPallet.Text = "(Especificarás el movimiento de CH Manual a los artículos seleccionados)";
            this.lblInfoMovCh_lineasPallet.Visible = false;
            // 
            // btnMovCh_lineasPallet
            // 
            this.btnMovCh_lineasPallet.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.btnMovCh_lineasPallet.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnMovCh_lineasPallet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.btnMovCh_lineasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnMovCh_lineasPallet.Location = new System.Drawing.Point(1078, 3);
            this.btnMovCh_lineasPallet.Name = "btnMovCh_lineasPallet";
            this.btnMovCh_lineasPallet.Size = new System.Drawing.Size(100, 40);
            this.btnMovCh_lineasPallet.TabIndex = 53;
            this.btnMovCh_lineasPallet.Text = "Mov CH";
            this.btnMovCh_lineasPallet.UseVisualStyleBackColor = false;
            this.btnMovCh_lineasPallet.Click += new System.EventHandler(this.btnMovCh_lineasPallet_Click);
            this.btnMovCh_lineasPallet.MouseEnter += new System.EventHandler(this.btnMovCh_lineasPallet_MouseEnter);
            this.btnMovCh_lineasPallet.MouseLeave += new System.EventHandler(this.btnMovCh_lineasPallet_MouseLeave);
            // 
            // cbSeleccionarTodo_lineasPallet
            // 
            this.cbSeleccionarTodo_lineasPallet.AutoSize = true;
            this.cbSeleccionarTodo_lineasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cbSeleccionarTodo_lineasPallet.Location = new System.Drawing.Point(1049, 74);
            this.cbSeleccionarTodo_lineasPallet.Name = "cbSeleccionarTodo_lineasPallet";
            this.cbSeleccionarTodo_lineasPallet.RightToLeft = System.Windows.Forms.RightToLeft.Yes;
            this.cbSeleccionarTodo_lineasPallet.Size = new System.Drawing.Size(129, 20);
            this.cbSeleccionarTodo_lineasPallet.TabIndex = 52;
            this.cbSeleccionarTodo_lineasPallet.Text = "Seleccionar todo";
            this.cbSeleccionarTodo_lineasPallet.UseVisualStyleBackColor = true;
            this.cbSeleccionarTodo_lineasPallet.CheckedChanged += new System.EventHandler(this.cbSeleccionarTodo_lineasPallet_CheckedChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(547, 57);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(54, 16);
            this.label3.TabIndex = 51;
            this.label3.Text = "Estado:";
            // 
            // cmbEstado_lineasPallet
            // 
            this.cmbEstado_lineasPallet.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbEstado_lineasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbEstado_lineasPallet.FormattingEnabled = true;
            this.cmbEstado_lineasPallet.Items.AddRange(new object[] {
            "Todos",
            "Pendientes",
            "Tratados"});
            this.cmbEstado_lineasPallet.Location = new System.Drawing.Point(607, 54);
            this.cmbEstado_lineasPallet.Name = "cmbEstado_lineasPallet";
            this.cmbEstado_lineasPallet.Size = new System.Drawing.Size(202, 24);
            this.cmbEstado_lineasPallet.TabIndex = 50;
            // 
            // btnBuscar_lineasPallet
            // 
            this.btnBuscar_lineasPallet.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.btnBuscar_lineasPallet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnBuscar_lineasPallet.BackgroundImage")));
            this.btnBuscar_lineasPallet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.btnBuscar_lineasPallet.Location = new System.Drawing.Point(826, 50);
            this.btnBuscar_lineasPallet.Name = "btnBuscar_lineasPallet";
            this.btnBuscar_lineasPallet.Size = new System.Drawing.Size(34, 31);
            this.btnBuscar_lineasPallet.TabIndex = 49;
            this.btnBuscar_lineasPallet.UseVisualStyleBackColor = true;
            this.btnBuscar_lineasPallet.Click += new System.EventHandler(this.btnBuscar_lineasPallet_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(248, 57);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(88, 16);
            this.label2.TabIndex = 48;
            this.label2.Text = "Procedencia:";
            // 
            // cmbProcedencia_lineasPallet
            // 
            this.cmbProcedencia_lineasPallet.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbProcedencia_lineasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbProcedencia_lineasPallet.FormattingEnabled = true;
            this.cmbProcedencia_lineasPallet.Items.AddRange(new object[] {
            "Todos",
            "España",
            "Portugal"});
            this.cmbProcedencia_lineasPallet.Location = new System.Drawing.Point(342, 54);
            this.cmbProcedencia_lineasPallet.Name = "cmbProcedencia_lineasPallet";
            this.cmbProcedencia_lineasPallet.Size = new System.Drawing.Size(170, 24);
            this.cmbProcedencia_lineasPallet.TabIndex = 47;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(9, 57);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(39, 16);
            this.label1.TabIndex = 46;
            this.label1.Text = "Tipo:";
            // 
            // cmbTipo_lineasPallet
            // 
            this.cmbTipo_lineasPallet.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbTipo_lineasPallet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbTipo_lineasPallet.FormattingEnabled = true;
            this.cmbTipo_lineasPallet.Items.AddRange(new object[] {
            "Todos",
            "Test",
            "Parcel",
            "Market Place",
            "Acer",
            "Roturas",
            "Agora manual",
            "No Seb"});
            this.cmbTipo_lineasPallet.Location = new System.Drawing.Point(54, 54);
            this.cmbTipo_lineasPallet.Name = "cmbTipo_lineasPallet";
            this.cmbTipo_lineasPallet.Size = new System.Drawing.Size(177, 24);
            this.cmbTipo_lineasPallet.TabIndex = 45;
            // 
            // pnlAtras_lineasPallet
            // 
            this.pnlAtras_lineasPallet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("pnlAtras_lineasPallet.BackgroundImage")));
            this.pnlAtras_lineasPallet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.pnlAtras_lineasPallet.Cursor = System.Windows.Forms.Cursors.Hand;
            this.pnlAtras_lineasPallet.Location = new System.Drawing.Point(1, 0);
            this.pnlAtras_lineasPallet.Name = "pnlAtras_lineasPallet";
            this.pnlAtras_lineasPallet.Size = new System.Drawing.Size(35, 34);
            this.pnlAtras_lineasPallet.TabIndex = 44;
            this.pnlAtras_lineasPallet.Click += new System.EventHandler(this.pnlAtras_lineasPallet_Click);
            // 
            // dgvLineasPallet
            // 
            this.dgvLineasPallet.AllowUserToAddRows = false;
            this.dgvLineasPallet.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dgvLineasPallet.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.dgvLineasPallet.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvLineasPallet.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.id_lineasPallet,
            this.contador_lineasPallet,
            this.rma_lineasPallet,
            this.cmmf_lineasPallet,
            this.referencia_lineasPallet,
            this.fechaEntrada_lineasPallet,
            this.fechaTest_lineasPallet,
            this.fechaAbono_lineasPallet,
            this.numeroAbono_lineasPallet,
            this.movCHManual_lineasPallet,
            this.fechaMovChManual_lineasPallet});
            this.dgvLineasPallet.Location = new System.Drawing.Point(9, 100);
            this.dgvLineasPallet.Name = "dgvLineasPallet";
            this.dgvLineasPallet.Size = new System.Drawing.Size(1169, 467);
            this.dgvLineasPallet.TabIndex = 2;
            // 
            // id_lineasPallet
            // 
            this.id_lineasPallet.HeaderText = "idArticulo";
            this.id_lineasPallet.Name = "id_lineasPallet";
            this.id_lineasPallet.Visible = false;
            // 
            // contador_lineasPallet
            // 
            this.contador_lineasPallet.HeaderText = "";
            this.contador_lineasPallet.Name = "contador_lineasPallet";
            this.contador_lineasPallet.ReadOnly = true;
            this.contador_lineasPallet.Width = 50;
            // 
            // rma_lineasPallet
            // 
            this.rma_lineasPallet.HeaderText = "RMA";
            this.rma_lineasPallet.Name = "rma_lineasPallet";
            // 
            // cmmf_lineasPallet
            // 
            this.cmmf_lineasPallet.HeaderText = "CMMF";
            this.cmmf_lineasPallet.Name = "cmmf_lineasPallet";
            // 
            // referencia_lineasPallet
            // 
            this.referencia_lineasPallet.HeaderText = "Referencia";
            this.referencia_lineasPallet.Name = "referencia_lineasPallet";
            // 
            // fechaEntrada_lineasPallet
            // 
            this.fechaEntrada_lineasPallet.HeaderText = "Fecha entrada";
            this.fechaEntrada_lineasPallet.Name = "fechaEntrada_lineasPallet";
            // 
            // fechaTest_lineasPallet
            // 
            this.fechaTest_lineasPallet.HeaderText = "Fecha test";
            this.fechaTest_lineasPallet.Name = "fechaTest_lineasPallet";
            // 
            // fechaAbono_lineasPallet
            // 
            this.fechaAbono_lineasPallet.HeaderText = "Fecha abono";
            this.fechaAbono_lineasPallet.Name = "fechaAbono_lineasPallet";
            // 
            // numeroAbono_lineasPallet
            // 
            this.numeroAbono_lineasPallet.HeaderText = "Num. Abono";
            this.numeroAbono_lineasPallet.Name = "numeroAbono_lineasPallet";
            // 
            // movCHManual_lineasPallet
            // 
            this.movCHManual_lineasPallet.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.movCHManual_lineasPallet.HeaderText = "Mov. CH Manual";
            this.movCHManual_lineasPallet.Name = "movCHManual_lineasPallet";
            // 
            // fechaMovChManual_lineasPallet
            // 
            this.fechaMovChManual_lineasPallet.HeaderText = "Fecha movimiento";
            this.fechaMovChManual_lineasPallet.Name = "fechaMovChManual_lineasPallet";
            // 
            // Mostrar_CabecerasPallet
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1195, 585);
            this.Controls.Add(this.pnlLineasPallet);
            this.Controls.Add(this.pnlCabecerasPallet);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
            this.Name = "Mostrar_CabecerasPallet";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Mostrar_CabecerasPallet";
            ((System.ComponentModel.ISupportInitialize)(this.dgv_cabecerasPallet)).EndInit();
            this.pnlCabecerasPallet.ResumeLayout(false);
            this.pnlCabecerasPallet.PerformLayout();
            this.pnlLineasPallet.ResumeLayout(false);
            this.pnlLineasPallet.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvLineasPallet)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridView dgv_cabecerasPallet;
        private System.Windows.Forms.Panel pnlCabecerasPallet;
        private System.Windows.Forms.Panel pnlLineasPallet;
        private System.Windows.Forms.DataGridView dgvLineasPallet;
        private System.Windows.Forms.Panel pnlAtras_lineasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn id_lineasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn contador_lineasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn rma_lineasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn cmmf_lineasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn referencia_lineasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn fechaEntrada_lineasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn fechaTest_lineasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn fechaAbono_lineasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn numeroAbono_lineasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn movCHManual_lineasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn fechaMovChManual_lineasPallet;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox cmbTipo_lineasPallet;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox cmbProcedencia_lineasPallet;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ComboBox cmbEstado_lineasPallet;
        private System.Windows.Forms.Button btnBuscar_lineasPallet;
        private System.Windows.Forms.CheckBox cbSeleccionarTodo_lineasPallet;
        private System.Windows.Forms.Button btnMovCh_lineasPallet;
        private System.Windows.Forms.Label lblInfoMovCh_lineasPallet;
        private System.Windows.Forms.Label lblPallet_lineasPallet;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label lblCamion_lineasPallet;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label lblNombreCamion_cabecerasPallet;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Button btnMovCh_cabecerasPallet;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.ComboBox cmbProcedencia_cabecerasPallet;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.ComboBox cmbTipo_cabecerasPallet;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.ComboBox cmbEstado_cabecerasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn idPallet_cabecerasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn nombrePallet_cabecerasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn tipoPallet_cabecerasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn unidades_cabecerasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn unidadesVarios_cabecerasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn unidadesChManual_cabecerasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn unidadesTratadas_cabecerasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn fechaApertura_cabecerasPallet;
        private System.Windows.Forms.DataGridViewTextBoxColumn fechaCierre_cabecerasPallet;
    }
}