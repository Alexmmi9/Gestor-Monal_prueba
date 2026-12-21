
namespace Gestor_Monal.view
{
    partial class SearchRMA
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(SearchRMA));
            this.dgvRMAs_busquedaRMA = new System.Windows.Forms.DataGridView();
            this.rma_busquedaRMA = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.lblIdentificador_busquedaRMA = new System.Windows.Forms.Label();
            this.btnCargarRMA_busquedaRMA = new System.Windows.Forms.Button();
            this.tbRMA_busquedaRMA = new System.Windows.Forms.TextBox();
            this.pnlBuscarRMA = new System.Windows.Forms.Panel();
            this.pnlDestinoParcel = new System.Windows.Forms.Panel();
            this.lblConclusionFinal_destinoParcel = new System.Windows.Forms.Label();
            this.cmbConclusionFinal_destinoParcel = new System.Windows.Forms.ComboBox();
            this.btnCerrarPallet_destinoParcel = new System.Windows.Forms.Button();
            this.btnAbrirPallet_destinoParcel = new System.Windows.Forms.Button();
            this.btnConfirmar_destinoParcel = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.cmbPalletDestino_destinoParcel = new System.Windows.Forms.ComboBox();
            this.pnlParcel = new System.Windows.Forms.Panel();
            this.label3 = new System.Windows.Forms.Label();
            this.cbNo_parcel = new System.Windows.Forms.CheckBox();
            this.cbSi_parcel = new System.Windows.Forms.CheckBox();
            this.tbNombreCliente_parcel = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.dtpFechaEntrada_parcel = new System.Windows.Forms.DateTimePicker();
            this.label7 = new System.Windows.Forms.Label();
            this.dtpEmail_parcel = new System.Windows.Forms.DateTimePicker();
            this.tbAlbaran_parcel = new System.Windows.Forms.TextBox();
            this.tbReferencia_parcel = new System.Windows.Forms.TextBox();
            this.tbSitelicon_parcel = new System.Windows.Forms.TextBox();
            this.btnConfirmar_parcel = new System.Windows.Forms.Button();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.lblFecha_parcel = new System.Windows.Forms.Label();
            this.PARCEL = new System.Windows.Forms.Label();
            this.pnlBuscarCliente = new System.Windows.Forms.Panel();
            this.label10 = new System.Windows.Forms.Label();
            this.tbCliente_buscarCliente = new System.Windows.Forms.TextBox();
            this.btnBuscar_buscarCliente = new System.Windows.Forms.Button();
            this.label9 = new System.Windows.Forms.Label();
            this.dgvBuscarCliente = new System.Windows.Forms.DataGridView();
            this.cliente_buscarCliente = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.pnlWoPortugal = new System.Windows.Forms.Panel();
            this.label11 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.dgvWoPortugal = new System.Windows.Forms.DataGridView();
            this.wo_woPortugal = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.referencia_woPortugal = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.dgvRMAs_busquedaRMA)).BeginInit();
            this.pnlBuscarRMA.SuspendLayout();
            this.pnlDestinoParcel.SuspendLayout();
            this.pnlParcel.SuspendLayout();
            this.pnlBuscarCliente.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvBuscarCliente)).BeginInit();
            this.pnlWoPortugal.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvWoPortugal)).BeginInit();
            this.SuspendLayout();
            // 
            // dgvRMAs_busquedaRMA
            // 
            this.dgvRMAs_busquedaRMA.AllowUserToAddRows = false;
            this.dgvRMAs_busquedaRMA.AllowUserToDeleteRows = false;
            this.dgvRMAs_busquedaRMA.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvRMAs_busquedaRMA.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.rma_busquedaRMA});
            this.dgvRMAs_busquedaRMA.Location = new System.Drawing.Point(11, 78);
            this.dgvRMAs_busquedaRMA.Name = "dgvRMAs_busquedaRMA";
            this.dgvRMAs_busquedaRMA.ReadOnly = true;
            this.dgvRMAs_busquedaRMA.RowHeadersWidth = 51;
            this.dgvRMAs_busquedaRMA.Size = new System.Drawing.Size(426, 281);
            this.dgvRMAs_busquedaRMA.TabIndex = 0;
            this.dgvRMAs_busquedaRMA.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvRMAs_busquedaRMA_CellDoubleClick);
            // 
            // rma_busquedaRMA
            // 
            this.rma_busquedaRMA.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.rma_busquedaRMA.HeaderText = "RMA";
            this.rma_busquedaRMA.MinimumWidth = 6;
            this.rma_busquedaRMA.Name = "rma_busquedaRMA";
            this.rma_busquedaRMA.ReadOnly = true;
            // 
            // lblIdentificador_busquedaRMA
            // 
            this.lblIdentificador_busquedaRMA.AutoSize = true;
            this.lblIdentificador_busquedaRMA.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblIdentificador_busquedaRMA.Location = new System.Drawing.Point(15, 18);
            this.lblIdentificador_busquedaRMA.Name = "lblIdentificador_busquedaRMA";
            this.lblIdentificador_busquedaRMA.Size = new System.Drawing.Size(49, 18);
            this.lblIdentificador_busquedaRMA.TabIndex = 2;
            this.lblIdentificador_busquedaRMA.Text = "RMA: ";
            // 
            // btnCargarRMA_busquedaRMA
            // 
            this.btnCargarRMA_busquedaRMA.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnCargarRMA_busquedaRMA.BackgroundImage")));
            this.btnCargarRMA_busquedaRMA.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.btnCargarRMA_busquedaRMA.Location = new System.Drawing.Point(406, 11);
            this.btnCargarRMA_busquedaRMA.Name = "btnCargarRMA_busquedaRMA";
            this.btnCargarRMA_busquedaRMA.Size = new System.Drawing.Size(31, 31);
            this.btnCargarRMA_busquedaRMA.TabIndex = 25;
            this.btnCargarRMA_busquedaRMA.UseVisualStyleBackColor = true;
            this.btnCargarRMA_busquedaRMA.Click += new System.EventHandler(this.btnCargarRMA_busquedaRMA_Click);
            // 
            // tbRMA_busquedaRMA
            // 
            this.tbRMA_busquedaRMA.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbRMA_busquedaRMA.Location = new System.Drawing.Point(105, 15);
            this.tbRMA_busquedaRMA.Name = "tbRMA_busquedaRMA";
            this.tbRMA_busquedaRMA.Size = new System.Drawing.Size(246, 24);
            this.tbRMA_busquedaRMA.TabIndex = 0;
            this.tbRMA_busquedaRMA.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.tbRMA_busquedaRMA_KeyPress);
            // 
            // pnlBuscarRMA
            // 
            this.pnlBuscarRMA.Controls.Add(this.tbRMA_busquedaRMA);
            this.pnlBuscarRMA.Controls.Add(this.btnCargarRMA_busquedaRMA);
            this.pnlBuscarRMA.Controls.Add(this.lblIdentificador_busquedaRMA);
            this.pnlBuscarRMA.Controls.Add(this.dgvRMAs_busquedaRMA);
            this.pnlBuscarRMA.Location = new System.Drawing.Point(7, 10);
            this.pnlBuscarRMA.Name = "pnlBuscarRMA";
            this.pnlBuscarRMA.Size = new System.Drawing.Size(451, 369);
            this.pnlBuscarRMA.TabIndex = 26;
            this.pnlBuscarRMA.Visible = false;
            // 
            // pnlDestinoParcel
            // 
            this.pnlDestinoParcel.Controls.Add(this.lblConclusionFinal_destinoParcel);
            this.pnlDestinoParcel.Controls.Add(this.cmbConclusionFinal_destinoParcel);
            this.pnlDestinoParcel.Controls.Add(this.btnCerrarPallet_destinoParcel);
            this.pnlDestinoParcel.Controls.Add(this.btnAbrirPallet_destinoParcel);
            this.pnlDestinoParcel.Controls.Add(this.btnConfirmar_destinoParcel);
            this.pnlDestinoParcel.Controls.Add(this.label2);
            this.pnlDestinoParcel.Controls.Add(this.cmbPalletDestino_destinoParcel);
            this.pnlDestinoParcel.Location = new System.Drawing.Point(7, 10);
            this.pnlDestinoParcel.Name = "pnlDestinoParcel";
            this.pnlDestinoParcel.Size = new System.Drawing.Size(451, 369);
            this.pnlDestinoParcel.TabIndex = 27;
            this.pnlDestinoParcel.Visible = false;
            // 
            // lblConclusionFinal_destinoParcel
            // 
            this.lblConclusionFinal_destinoParcel.AutoSize = true;
            this.lblConclusionFinal_destinoParcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblConclusionFinal_destinoParcel.Location = new System.Drawing.Point(34, 126);
            this.lblConclusionFinal_destinoParcel.Name = "lblConclusionFinal_destinoParcel";
            this.lblConclusionFinal_destinoParcel.Size = new System.Drawing.Size(124, 20);
            this.lblConclusionFinal_destinoParcel.TabIndex = 48;
            this.lblConclusionFinal_destinoParcel.Text = "Conclusión final:";
            this.lblConclusionFinal_destinoParcel.Visible = false;
            // 
            // cmbConclusionFinal_destinoParcel
            // 
            this.cmbConclusionFinal_destinoParcel.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbConclusionFinal_destinoParcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbConclusionFinal_destinoParcel.FormattingEnabled = true;
            this.cmbConclusionFinal_destinoParcel.Items.AddRange(new object[] {
            "CH",
            "PBT",
            "ST",
            "PA",
            "PPA",
            "C",
            "PNT"});
            this.cmbConclusionFinal_destinoParcel.Location = new System.Drawing.Point(178, 123);
            this.cmbConclusionFinal_destinoParcel.Name = "cmbConclusionFinal_destinoParcel";
            this.cmbConclusionFinal_destinoParcel.Size = new System.Drawing.Size(241, 28);
            this.cmbConclusionFinal_destinoParcel.TabIndex = 47;
            this.cmbConclusionFinal_destinoParcel.Visible = false;
            // 
            // btnCerrarPallet_destinoParcel
            // 
            this.btnCerrarPallet_destinoParcel.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Right)));
            this.btnCerrarPallet_destinoParcel.AutoSize = true;
            this.btnCerrarPallet_destinoParcel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnCerrarPallet_destinoParcel.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnCerrarPallet_destinoParcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnCerrarPallet_destinoParcel.Location = new System.Drawing.Point(258, 316);
            this.btnCerrarPallet_destinoParcel.Name = "btnCerrarPallet_destinoParcel";
            this.btnCerrarPallet_destinoParcel.Size = new System.Drawing.Size(179, 43);
            this.btnCerrarPallet_destinoParcel.TabIndex = 46;
            this.btnCerrarPallet_destinoParcel.Text = "Cerrar pallet";
            this.btnCerrarPallet_destinoParcel.UseVisualStyleBackColor = false;
            this.btnCerrarPallet_destinoParcel.Visible = false;
            // 
            // btnAbrirPallet_destinoParcel
            // 
            this.btnAbrirPallet_destinoParcel.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Right)));
            this.btnAbrirPallet_destinoParcel.AutoSize = true;
            this.btnAbrirPallet_destinoParcel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnAbrirPallet_destinoParcel.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnAbrirPallet_destinoParcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnAbrirPallet_destinoParcel.Location = new System.Drawing.Point(11, 316);
            this.btnAbrirPallet_destinoParcel.Name = "btnAbrirPallet_destinoParcel";
            this.btnAbrirPallet_destinoParcel.Size = new System.Drawing.Size(179, 43);
            this.btnAbrirPallet_destinoParcel.TabIndex = 45;
            this.btnAbrirPallet_destinoParcel.Text = "Abrir pallet";
            this.btnAbrirPallet_destinoParcel.UseVisualStyleBackColor = false;
            this.btnAbrirPallet_destinoParcel.Visible = false;
            // 
            // btnConfirmar_destinoParcel
            // 
            this.btnConfirmar_destinoParcel.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Right)));
            this.btnConfirmar_destinoParcel.AutoSize = true;
            this.btnConfirmar_destinoParcel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnConfirmar_destinoParcel.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnConfirmar_destinoParcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnConfirmar_destinoParcel.Location = new System.Drawing.Point(136, 215);
            this.btnConfirmar_destinoParcel.Name = "btnConfirmar_destinoParcel";
            this.btnConfirmar_destinoParcel.Size = new System.Drawing.Size(179, 43);
            this.btnConfirmar_destinoParcel.TabIndex = 44;
            this.btnConfirmar_destinoParcel.Text = "Confirmar";
            this.btnConfirmar_destinoParcel.UseVisualStyleBackColor = false;
            this.btnConfirmar_destinoParcel.Click += new System.EventHandler(this.btnConfirmar_destinoParcel_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(50, 69);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(108, 20);
            this.label2.TabIndex = 1;
            this.label2.Text = "Pallet destino:";
            // 
            // cmbPalletDestino_destinoParcel
            // 
            this.cmbPalletDestino_destinoParcel.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbPalletDestino_destinoParcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbPalletDestino_destinoParcel.FormattingEnabled = true;
            this.cmbPalletDestino_destinoParcel.Location = new System.Drawing.Point(178, 65);
            this.cmbPalletDestino_destinoParcel.Name = "cmbPalletDestino_destinoParcel";
            this.cmbPalletDestino_destinoParcel.Size = new System.Drawing.Size(241, 28);
            this.cmbPalletDestino_destinoParcel.TabIndex = 0;
            this.cmbPalletDestino_destinoParcel.DrawItem += new System.Windows.Forms.DrawItemEventHandler(this.cmbPalletDestino_destinoParcel_DrawItem);
            this.cmbPalletDestino_destinoParcel.SelectedIndexChanged += new System.EventHandler(this.cmbPalletDestino_destinoParcel_SelectedIndexChanged);
            // 
            // pnlParcel
            // 
            this.pnlParcel.Controls.Add(this.label3);
            this.pnlParcel.Controls.Add(this.cbNo_parcel);
            this.pnlParcel.Controls.Add(this.cbSi_parcel);
            this.pnlParcel.Controls.Add(this.tbNombreCliente_parcel);
            this.pnlParcel.Controls.Add(this.label8);
            this.pnlParcel.Controls.Add(this.dtpFechaEntrada_parcel);
            this.pnlParcel.Controls.Add(this.label7);
            this.pnlParcel.Controls.Add(this.dtpEmail_parcel);
            this.pnlParcel.Controls.Add(this.tbAlbaran_parcel);
            this.pnlParcel.Controls.Add(this.tbReferencia_parcel);
            this.pnlParcel.Controls.Add(this.tbSitelicon_parcel);
            this.pnlParcel.Controls.Add(this.btnConfirmar_parcel);
            this.pnlParcel.Controls.Add(this.label6);
            this.pnlParcel.Controls.Add(this.label5);
            this.pnlParcel.Controls.Add(this.label4);
            this.pnlParcel.Controls.Add(this.lblFecha_parcel);
            this.pnlParcel.Controls.Add(this.PARCEL);
            this.pnlParcel.Location = new System.Drawing.Point(7, 10);
            this.pnlParcel.Name = "pnlParcel";
            this.pnlParcel.Size = new System.Drawing.Size(451, 369);
            this.pnlParcel.TabIndex = 28;
            this.pnlParcel.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(53, 265);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(75, 16);
            this.label3.TabIndex = 56;
            this.label3.Text = "Autorizado:";
            // 
            // cbNo_parcel
            // 
            this.cbNo_parcel.AutoSize = true;
            this.cbNo_parcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cbNo_parcel.Location = new System.Drawing.Point(190, 264);
            this.cbNo_parcel.Name = "cbNo_parcel";
            this.cbNo_parcel.Size = new System.Drawing.Size(45, 20);
            this.cbNo_parcel.TabIndex = 55;
            this.cbNo_parcel.Text = "No";
            this.cbNo_parcel.UseVisualStyleBackColor = true;
            this.cbNo_parcel.CheckedChanged += new System.EventHandler(this.cbNo_parcel_CheckedChanged);
            // 
            // cbSi_parcel
            // 
            this.cbSi_parcel.AutoSize = true;
            this.cbSi_parcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cbSi_parcel.Location = new System.Drawing.Point(136, 264);
            this.cbSi_parcel.Name = "cbSi_parcel";
            this.cbSi_parcel.Size = new System.Drawing.Size(39, 20);
            this.cbSi_parcel.TabIndex = 54;
            this.cbSi_parcel.Text = "Sí";
            this.cbSi_parcel.UseVisualStyleBackColor = true;
            this.cbSi_parcel.CheckedChanged += new System.EventHandler(this.cbSi_parcel_CheckedChanged);
            // 
            // tbNombreCliente_parcel
            // 
            this.tbNombreCliente_parcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbNombreCliente_parcel.Location = new System.Drawing.Point(153, 109);
            this.tbNombreCliente_parcel.Name = "tbNombreCliente_parcel";
            this.tbNombreCliente_parcel.Size = new System.Drawing.Size(257, 22);
            this.tbNombreCliente_parcel.TabIndex = 53;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(26, 112);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(102, 16);
            this.label8.TabIndex = 52;
            this.label8.Text = "Nombre cliente:";
            // 
            // dtpFechaEntrada_parcel
            // 
            this.dtpFechaEntrada_parcel.CustomFormat = "yyyy-MM-dd";
            this.dtpFechaEntrada_parcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dtpFechaEntrada_parcel.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dtpFechaEntrada_parcel.Location = new System.Drawing.Point(11, 316);
            this.dtpFechaEntrada_parcel.Name = "dtpFechaEntrada_parcel";
            this.dtpFechaEntrada_parcel.Size = new System.Drawing.Size(107, 22);
            this.dtpFechaEntrada_parcel.TabIndex = 51;
            this.dtpFechaEntrada_parcel.Visible = false;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(15, 297);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(98, 16);
            this.label7.TabIndex = 50;
            this.label7.Text = "Fecha entrada:";
            this.label7.Visible = false;
            // 
            // dtpEmail_parcel
            // 
            this.dtpEmail_parcel.CustomFormat = "yyyy-MM-dd";
            this.dtpEmail_parcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dtpEmail_parcel.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dtpEmail_parcel.Location = new System.Drawing.Point(153, 74);
            this.dtpEmail_parcel.Name = "dtpEmail_parcel";
            this.dtpEmail_parcel.Size = new System.Drawing.Size(182, 22);
            this.dtpEmail_parcel.TabIndex = 49;
            // 
            // tbAlbaran_parcel
            // 
            this.tbAlbaran_parcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbAlbaran_parcel.Location = new System.Drawing.Point(153, 148);
            this.tbAlbaran_parcel.Name = "tbAlbaran_parcel";
            this.tbAlbaran_parcel.Size = new System.Drawing.Size(257, 22);
            this.tbAlbaran_parcel.TabIndex = 48;
            // 
            // tbReferencia_parcel
            // 
            this.tbReferencia_parcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbReferencia_parcel.Location = new System.Drawing.Point(153, 188);
            this.tbReferencia_parcel.Name = "tbReferencia_parcel";
            this.tbReferencia_parcel.Size = new System.Drawing.Size(257, 22);
            this.tbReferencia_parcel.TabIndex = 47;
            // 
            // tbSitelicon_parcel
            // 
            this.tbSitelicon_parcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbSitelicon_parcel.Location = new System.Drawing.Point(153, 226);
            this.tbSitelicon_parcel.Name = "tbSitelicon_parcel";
            this.tbSitelicon_parcel.Size = new System.Drawing.Size(257, 22);
            this.tbSitelicon_parcel.TabIndex = 46;
            // 
            // btnConfirmar_parcel
            // 
            this.btnConfirmar_parcel.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Right)));
            this.btnConfirmar_parcel.AutoSize = true;
            this.btnConfirmar_parcel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.btnConfirmar_parcel.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnConfirmar_parcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnConfirmar_parcel.Location = new System.Drawing.Point(136, 303);
            this.btnConfirmar_parcel.Name = "btnConfirmar_parcel";
            this.btnConfirmar_parcel.Size = new System.Drawing.Size(179, 43);
            this.btnConfirmar_parcel.TabIndex = 45;
            this.btnConfirmar_parcel.Text = "Confirmar";
            this.btnConfirmar_parcel.UseVisualStyleBackColor = false;
            this.btnConfirmar_parcel.Click += new System.EventHandler(this.btnConfirmar_parcel_Click);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(51, 191);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(77, 16);
            this.label6.TabIndex = 4;
            this.label6.Text = "Referencia:";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(48, 229);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(80, 16);
            this.label5.TabIndex = 3;
            this.label5.Text = "Nº Sitelicon:";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(70, 151);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(58, 16);
            this.label4.TabIndex = 2;
            this.label4.Text = "Albarán:";
            // 
            // lblFecha_parcel
            // 
            this.lblFecha_parcel.AutoSize = true;
            this.lblFecha_parcel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblFecha_parcel.Location = new System.Drawing.Point(36, 74);
            this.lblFecha_parcel.Name = "lblFecha_parcel";
            this.lblFecha_parcel.Size = new System.Drawing.Size(85, 16);
            this.lblFecha_parcel.TabIndex = 1;
            this.lblFecha_parcel.Text = "Fecha email:";
            // 
            // PARCEL
            // 
            this.PARCEL.AutoSize = true;
            this.PARCEL.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.PARCEL.Location = new System.Drawing.Point(184, 26);
            this.PARCEL.Name = "PARCEL";
            this.PARCEL.Size = new System.Drawing.Size(69, 24);
            this.PARCEL.TabIndex = 0;
            this.PARCEL.Text = "Parcel";
            // 
            // pnlBuscarCliente
            // 
            this.pnlBuscarCliente.Controls.Add(this.label10);
            this.pnlBuscarCliente.Controls.Add(this.tbCliente_buscarCliente);
            this.pnlBuscarCliente.Controls.Add(this.btnBuscar_buscarCliente);
            this.pnlBuscarCliente.Controls.Add(this.label9);
            this.pnlBuscarCliente.Controls.Add(this.dgvBuscarCliente);
            this.pnlBuscarCliente.Location = new System.Drawing.Point(7, 10);
            this.pnlBuscarCliente.Name = "pnlBuscarCliente";
            this.pnlBuscarCliente.Size = new System.Drawing.Size(451, 369);
            this.pnlBuscarCliente.TabIndex = 29;
            this.pnlBuscarCliente.Visible = false;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(88, 7);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(263, 15);
            this.label10.TabIndex = 26;
            this.label10.Text = "Busque y seleccione el cliente correspondiente";
            // 
            // tbCliente_buscarCliente
            // 
            this.tbCliente_buscarCliente.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbCliente_buscarCliente.Location = new System.Drawing.Point(122, 42);
            this.tbCliente_buscarCliente.Name = "tbCliente_buscarCliente";
            this.tbCliente_buscarCliente.Size = new System.Drawing.Size(272, 24);
            this.tbCliente_buscarCliente.TabIndex = 0;
            // 
            // btnBuscar_buscarCliente
            // 
            this.btnBuscar_buscarCliente.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnBuscar_buscarCliente.BackgroundImage")));
            this.btnBuscar_buscarCliente.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.btnBuscar_buscarCliente.Location = new System.Drawing.Point(406, 40);
            this.btnBuscar_buscarCliente.Name = "btnBuscar_buscarCliente";
            this.btnBuscar_buscarCliente.Size = new System.Drawing.Size(31, 31);
            this.btnBuscar_buscarCliente.TabIndex = 25;
            this.btnBuscar_buscarCliente.UseVisualStyleBackColor = true;
            this.btnBuscar_buscarCliente.Click += new System.EventHandler(this.btnBuscar_buscarCliente_Click);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(9, 45);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(112, 18);
            this.label9.TabIndex = 2;
            this.label9.Text = "Nombre cliente:";
            // 
            // dgvBuscarCliente
            // 
            this.dgvBuscarCliente.AllowUserToAddRows = false;
            this.dgvBuscarCliente.AllowUserToDeleteRows = false;
            this.dgvBuscarCliente.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.dgvBuscarCliente.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvBuscarCliente.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.cliente_buscarCliente});
            this.dgvBuscarCliente.Location = new System.Drawing.Point(11, 78);
            this.dgvBuscarCliente.Name = "dgvBuscarCliente";
            this.dgvBuscarCliente.ReadOnly = true;
            this.dgvBuscarCliente.RowHeadersWidth = 51;
            this.dgvBuscarCliente.Size = new System.Drawing.Size(426, 281);
            this.dgvBuscarCliente.TabIndex = 0;
            this.dgvBuscarCliente.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvBuscarCliente_CellDoubleClick);
            // 
            // cliente_buscarCliente
            // 
            this.cliente_buscarCliente.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.cliente_buscarCliente.HeaderText = "CLIENTE";
            this.cliente_buscarCliente.MinimumWidth = 6;
            this.cliente_buscarCliente.Name = "cliente_buscarCliente";
            this.cliente_buscarCliente.ReadOnly = true;
            // 
            // pnlWoPortugal
            // 
            this.pnlWoPortugal.Controls.Add(this.label11);
            this.pnlWoPortugal.Controls.Add(this.label1);
            this.pnlWoPortugal.Controls.Add(this.dgvWoPortugal);
            this.pnlWoPortugal.Location = new System.Drawing.Point(7, 10);
            this.pnlWoPortugal.Name = "pnlWoPortugal";
            this.pnlWoPortugal.Size = new System.Drawing.Size(451, 369);
            this.pnlWoPortugal.TabIndex = 30;
            this.pnlWoPortugal.Visible = false;
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(11, 45);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(427, 18);
            this.label11.TabIndex = 3;
            this.label11.Text = "(Doble click en un WO para asignárselo a la línea seleccionada)";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 15.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(67, 4);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(304, 25);
            this.label1.TabIndex = 2;
            this.label1.Text = "WO que quedan sin asignar";
            // 
            // dgvWoPortugal
            // 
            this.dgvWoPortugal.AllowUserToAddRows = false;
            this.dgvWoPortugal.AllowUserToDeleteRows = false;
            this.dgvWoPortugal.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(121)))), ((int)(((byte)(168)))), ((int)(((byte)(163)))));
            this.dgvWoPortugal.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvWoPortugal.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.wo_woPortugal,
            this.referencia_woPortugal});
            this.dgvWoPortugal.Location = new System.Drawing.Point(11, 69);
            this.dgvWoPortugal.Name = "dgvWoPortugal";
            this.dgvWoPortugal.ReadOnly = true;
            this.dgvWoPortugal.RowHeadersWidth = 51;
            this.dgvWoPortugal.Size = new System.Drawing.Size(426, 290);
            this.dgvWoPortugal.TabIndex = 0;
            this.dgvWoPortugal.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvWoPortugal_CellDoubleClick);
            // 
            // wo_woPortugal
            // 
            this.wo_woPortugal.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.wo_woPortugal.HeaderText = "WO";
            this.wo_woPortugal.MinimumWidth = 6;
            this.wo_woPortugal.Name = "wo_woPortugal";
            this.wo_woPortugal.ReadOnly = true;
            // 
            // referencia_woPortugal
            // 
            this.referencia_woPortugal.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.referencia_woPortugal.HeaderText = "Supuesta referencia";
            this.referencia_woPortugal.Name = "referencia_woPortugal";
            this.referencia_woPortugal.ReadOnly = true;
            // 
            // SearchRMA
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(470, 381);
            this.Controls.Add(this.pnlBuscarRMA);
            this.Controls.Add(this.pnlDestinoParcel);
            this.Controls.Add(this.pnlParcel);
            this.Controls.Add(this.pnlBuscarCliente);
            this.Controls.Add(this.pnlWoPortugal);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
            this.Name = "SearchRMA";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            ((System.ComponentModel.ISupportInitialize)(this.dgvRMAs_busquedaRMA)).EndInit();
            this.pnlBuscarRMA.ResumeLayout(false);
            this.pnlBuscarRMA.PerformLayout();
            this.pnlDestinoParcel.ResumeLayout(false);
            this.pnlDestinoParcel.PerformLayout();
            this.pnlParcel.ResumeLayout(false);
            this.pnlParcel.PerformLayout();
            this.pnlBuscarCliente.ResumeLayout(false);
            this.pnlBuscarCliente.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvBuscarCliente)).EndInit();
            this.pnlWoPortugal.ResumeLayout(false);
            this.pnlWoPortugal.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvWoPortugal)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridView dgvRMAs_busquedaRMA;
        private System.Windows.Forms.Label lblIdentificador_busquedaRMA;
        private System.Windows.Forms.Button btnCargarRMA_busquedaRMA;
        private System.Windows.Forms.TextBox tbRMA_busquedaRMA;
        private System.Windows.Forms.DataGridViewTextBoxColumn rma_busquedaRMA;
        private System.Windows.Forms.Panel pnlBuscarRMA;
        private System.Windows.Forms.Panel pnlDestinoParcel;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox cmbPalletDestino_destinoParcel;
        private System.Windows.Forms.Button btnCerrarPallet_destinoParcel;
        private System.Windows.Forms.Button btnAbrirPallet_destinoParcel;
        private System.Windows.Forms.Button btnConfirmar_destinoParcel;
        private System.Windows.Forms.Panel pnlParcel;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label lblFecha_parcel;
        private System.Windows.Forms.Label PARCEL;
        private System.Windows.Forms.DateTimePicker dtpEmail_parcel;
        private System.Windows.Forms.TextBox tbAlbaran_parcel;
        private System.Windows.Forms.TextBox tbReferencia_parcel;
        private System.Windows.Forms.TextBox tbSitelicon_parcel;
        private System.Windows.Forms.Button btnConfirmar_parcel;
        private System.Windows.Forms.DateTimePicker dtpFechaEntrada_parcel;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox tbNombreCliente_parcel;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Panel pnlBuscarCliente;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TextBox tbCliente_buscarCliente;
        private System.Windows.Forms.Button btnBuscar_buscarCliente;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.DataGridView dgvBuscarCliente;
        private System.Windows.Forms.DataGridViewTextBoxColumn cliente_buscarCliente;
        private System.Windows.Forms.Label lblConclusionFinal_destinoParcel;
        private System.Windows.Forms.ComboBox cmbConclusionFinal_destinoParcel;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.CheckBox cbNo_parcel;
        private System.Windows.Forms.CheckBox cbSi_parcel;
        private System.Windows.Forms.Panel pnlWoPortugal;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DataGridView dgvWoPortugal;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.DataGridViewTextBoxColumn wo_woPortugal;
        private System.Windows.Forms.DataGridViewTextBoxColumn referencia_woPortugal;
    }
}