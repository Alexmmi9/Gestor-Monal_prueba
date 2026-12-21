using Gestor_Monal.controller;
using Gestor_Monal_prueba.controller;
using Gestor_Monal_prueba.utilities;
using MySql.Data.MySqlClient;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
//using Microsoft.Office.Interop.Excel;
using Gestor_Monal.view;
using System.IO;
using System.Diagnostics;
using System.Drawing.Drawing2D;
using Gestor_Monal.model;
using System.Data;
using System.Threading;

namespace Gestor_Monal_prueba.view
{
    //Color claro = 121, 168, 163
    //Color oscuro = 133, 137, 162

    public partial class Interfaz_Principal : Form
    {
        //Variables de acceso a base de datos.
        private MySqlConnection mySqlConection, mySqlConection2;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;
        private MySqlDataReader mySqlDataReader;

        //Importacion de clases.
        Consultar consultar = new Consultar();
        Insert insert = new Insert();
        Utiles utiles = new Utiles();
        Validar validar = new Validar();
        Test test = new Test();

        ToolTip toolTipGenerico = new ToolTip();

        //Variables datos usuario registrado
        private int idUsuario;
        private int privileges;
        private String nombreUser, permisosAddMaestro, permisosCambiarNombres;

        private List<String> arrPallets = new List<string>();
        private int indexCellTest;
        //Id que se guarda para acceder en test
        private String idProducto = "";
        private String idPalletGlobal = "";

        //Variables para controlar cuanto se tarda en realizar un test
        private DateTime inicio, fin;

        public Interfaz_Principal(String user)
        {
            //Recoge el usuario y privilegio con el que se ha iniciado sesion.
            String[] dataUser = user.Split(';');
            this.idUsuario = int.Parse(dataUser[0]);
            this.privileges = int.Parse(dataUser[1]);
            this.nombreUser = dataUser[2];
            this.permisosAddMaestro = dataUser[3];
            this.permisosCambiarNombres = dataUser[4];

            String path = Directory.GetCurrentDirectory();

            InitializeComponent();

            lblVersion.Text = "Versión: " + File.ReadAllText(path + "\\Resources\\Config\\version.txt");

            //tab_consultar.TabPages.RemoveAt(8);

            //Comprueba los privilegios del usuario.
            if (privileges == 0)
            {
                pnl_usuarios.Visible = false;
                lblUsuarios_config.Visible = false;

                pnlActualizarMaestro_config.Visible = false;
                lblActualizaMaestro_config.Visible = false;

                pnl_ajustes.Left = 425;
                pnl_ajustes.Anchor = AnchorStyles.Top;
                lblAjustes_config.Left = 465;
                lblAjustes_config.Anchor = AnchorStyles.Top;

                //tab_consultar.TabPages.RemoveAt(11);
                //tab_consultar.TabPages.RemoveAt(12);

                pnlReabrirPallet_consultarPallet.Visible = false;
            }
            else
            {
                pnl_usuarios.Visible = true;
                lblUsuarios_config.Visible = true;

                pnlReabrirPallet_consultarPallet.Visible = true;
                pnlSalidaPallet_consultarPallet.Visible = true;
            }

            //tbcAlmacen.TabPages.RemoveAt(2);
        }

        //Metodo que al cerrar la aplicacion se deje de ejecutar el programa.
        private void InsertLote_FormClosed(object sender, FormClosedEventArgs e)
        {
            Application.Exit();
        }

        private int alturaInterfazPrincipal;
        private void Interfaz_Principal_Resize(object sender, EventArgs e)
        {
            //int altura = 67;
            //int newSize = 197;
            int newSize = ((131 * this.Height) / 720) + 5;
            int altura = (newSize - 131);
            int alturaActual = this.Height;
            int anchoActual = this.Width;
            if (alturaInterfazPrincipal != alturaActual)
            {
                if (this.Width == (Screen.PrimaryScreen.Bounds.Width + 16))
                {
                    BordeNegro.Height = this.Height;

                    pnl_insertar.Height = newSize;
                    pnl_consultar.Height = newSize;
                    pnl_consultar.Location = new Point(pnl_consultar.Location.X, (pnl_consultar.Location.Y + altura));
                    pnl_validar.Height = newSize;
                    pnl_validar.Location = new Point(pnl_validar.Location.X, (pnl_validar.Location.Y + (altura * 2)));
                    pnl_test.Height = newSize;
                    pnl_test.Location = new Point(pnl_test.Location.X, (pnl_test.Location.Y + (altura * 3)));
                    pnl_user.Height = newSize;
                    pnl_user.Location = new Point(pnl_user.Location.X, (pnl_user.Location.Y + (altura * 4)));

                    lblInsertar.Location = new Point(lblInsertar.Location.X, (lblInsertar.Location.Y + altura));
                    lblConsultar.Location = new Point(lblConsultar.Location.X, (lblConsultar.Location.Y + altura));
                    lblValidar.Location = new Point(lblValidar.Location.X, (lblValidar.Location.Y + altura));
                    lblTest.Location = new Point(lblTest.Location.X, (lblTest.Location.Y + altura));
                    lblAjustes.Location = new Point(lblAjustes.Location.X, (lblAjustes.Location.Y + altura));

                    //this.Height = 1056;
                    alturaInterfazPrincipal = this.Height;

                    dgvTest.Font = new Font("Microsoft Sans Serif", 12);
                    dgvAmznMkp_vo.Font = new Font("Microsoft Sans Serif", 12);
                    dgvGestionPN.Font = new Font("Microsoft Sans Serif", 12);
                    dgvLimpieza.Font = new Font("Microsoft Sans Serif", 12);

                    dgvTest.Columns["refProducto_test"].Width = 140;
                    dgvTest.Columns["cmmf_test"].Width = 140;
                    dgvTest.Columns["descripcion_test"].Width = 95;
                    dgvTest.Columns["palletDestino_test"].Width = 150;
                    dgvTest.Columns["fechaCompra_test"].Width = 75;
                    dgvTest.Columns["fechaFabricacion_test"].Width = 90;
                    dgvTest.Columns["garantia_test"].Width = 70;
                    dgvTest.Columns["conclusion_test"].Width = 90;
                    dgvTest.Columns["observ_test"].Width = 120;
                }
                else if (this.Width == 1400)
                {
                    BordeNegro.Height = this.Height; //681

                    pnl_insertar.Height = 131;
                    pnl_insertar.Location = new Point(0, 3);
                    pnl_consultar.Height = 131;
                    pnl_consultar.Location = new Point(0, 139);

                    pnl_validar.Height = 131;
                    pnl_validar.Location = new Point(0, 275);
                    pnl_test.Height = 131;
                    pnl_test.Location = new Point(0, 411);
                    pnl_user.Height = 131;
                    pnl_user.Location = new Point(0, 547);

                    lblInsertar.Location = new Point(66, 112);
                    lblConsultar.Location = new Point(60, 112);
                    lblValidar.Location = new Point(73, 111);
                    lblTest.Location = new Point(84, 111);
                    lblAjustes.Location = new Point(71, 111);


                    this.Height = 720;
                    alturaInterfazPrincipal = this.Height;

                    dgvTest.Font = new Font("Microsoft Sans Serif", 8);
                    dgvAmznMkp_vo.Font = new Font("Microsoft Sans Serif", 8);
                    dgvGestionPN.Font = new Font("Microsoft Sans Serif", 11);
                    dgvLimpieza.Font = new Font("Microsoft Sans Serif", 11);

                    dgvTest.Columns["refProducto_test"].Width = 80;
                    dgvTest.Columns["cmmf_test"].Width = 80;
                    dgvTest.Columns["descripcion_test"].Width = 70;
                    dgvTest.Columns["palletDestino_test"].Width = 100;
                    dgvTest.Columns["fechaCompra_test"].Width = 65;
                    dgvTest.Columns["fechaFabricacion_test"].Width = 60;
                    dgvTest.Columns["garantia_test"].Width = 50;
                    dgvTest.Columns["conclusion_test"].Width = 60;
                    dgvTest.Columns["observ_test"].Width = 90;
                }
                else
                {
                    this.Width = 1400;
                    this.Height = 720;
                }
            }
        }

        //Metodos que muestran la informacion por panel clickado y el controlador del tab de dentro de cada panel para cargar la información.
        private void pnl_insertar_Click(object sender, EventArgs e)
        {
            lbl_titulo.Text = "Insertar";
            pnlAsignaRMA_insertarCamion.Visible = false;

            //Cambiar entre paneles
            tab_insertar.Visible = true;
            tab_consultar.Visible = false;
            tbcAlmacen.Visible = false;
            pnl_config.Visible = false;
            tab_test.Visible = false;
            pnlTestIris.Visible = false;

            //Cambiar color de los paneles
            pnl_insertar.BackColor = Color.FromArgb(133, 137, 162);
            pnl_consultar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_validar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_test.BackColor = Color.FromArgb(121, 168, 163);
            pnl_user.BackColor = Color.FromArgb(121, 168, 163);
        }

        //Método que rellena el DataGridView oportuno dependiendo de a que TabIndex pulses en el módulo de insertar
        private void tab_insertar_SelectedIndexChanged(object sender, EventArgs e)
        {
            switch (tab_insertar.SelectedTab.Text)
            {
                case "Camión devolver":
                    insert.rellenarCamionDevolver(dgvCamionDev, "");
                    insert.cargaInfoGeneralCamionDevolver(cmbTransporte_camionDev, tbNCamion_camionDev, cmbTipoPallet_camionDev);
                    break;
                case "Camión llegada":
                    pnlAsignaRMA_insertarCamion.Visible = false;
                    insert.cargaCmbTransporteCamionLlegada(cmb_transporte);
                    break;
                case "Lote":
                    //MessageBox.Show("No se ha podido exportar los datos.",
                          //  "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void pnl_consultar_Click(object sender, EventArgs e)
        {
            //Cambiar titulo por pestaña
            lbl_titulo.Text = "Consultar";

            
            //Metodos que rellenaran con la informacion necesaria
            switch (tab_consultar.SelectedTab.Text)
            {
                case "Camión":
                    //consultar.cargaCamiones("", dgvConsultarCamion);
                    break;
                case "Pallet":
                    consultar.cargaPallets("", "", dgv_consultarPallet);
                    consultar.cargaComboBoxPallet(cmbLocalizacion_consultar, cmbTipoPallet_consultar);
                    break;
                case "RMA":
                    //consultar.cargaLotes("", "", dgvConsultarLote);
                    consultar.cargaComboBoxLote(cmbCliente_consultar, "");
                    break;
                case "Test":
                    consultar.cargaComboTest(cmbRMA_consultarTest, "AND rma NOT LIKE 'PRCL%'");
                    break;
                case "No Seb":
                    consultar.cargaMercanciaNoSeb(dgvConsultarNoSeb, "");
                    break;
            }
            

            //Cambiar entre paneles
            try
            {
                tab_insertar.Visible = false;
                tab_consultar.Visible = true;
                tbcAlmacen.Visible = false;
                pnl_config.Visible = false;
                tab_test.Visible = false;
                pnlTestIris.Visible = false;
            }
            catch (InvalidOperationException) { }

            //Cambiar color de los paneles
            pnl_insertar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_consultar.BackColor = Color.FromArgb(133, 137, 162);
            pnl_validar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_test.BackColor = Color.FromArgb(121, 168, 163);
            pnl_user.BackColor = Color.FromArgb(121, 168, 163);
        }

        //Metodo que comprueba si esta checked y habilita o no el date picker
        private void cbFecha_historico_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFecha_historico.Checked == true)
            {
                dtpFecha_historico.Enabled = true;
            }
            else
            {
                dtpFecha_historico.Enabled = false;
            }
        }

        //Método que rellena los componentes oportunos dependiendo de a que TabIndex pulses en el módulo de consultar
        private void tab_consultar_SelectedIndexChanged(object sender, EventArgs e)
        {
            switch (tab_consultar.SelectedTab.Text)
            {
                case "Camión":
                    consultar.inicializaEmpresas(cmbEmpresaTransporte_consultarCamion);
                    break;
                case "Pallet":
                    //consultar.cargaPallets("", "", dgv_consultarPallet);
                    consultar.cargaComboBoxPallet(cmbLocalizacion_consultar, cmbTipoPallet_consultar);
                    break;
                case "RMA":
                    /*
                    consultar.cargaLotes("", "", dgvConsultarLote);
                    consultar.cargaComboBoxLote(cmbCliente_consultar, "");
                    */
                    break;
                case "Histórico":
                    if(privileges == 0)
                    {
                        MessageBox.Show("No tienes los privilegios necesarios para acceder a esta información.",
                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        tab_consultar.SelectedTab = tbp_consultar_rma;
                        //consultar.cargaLotes("", "", dgvConsultarLote);
                        consultar.cargaComboBoxLote(cmbCliente_consultar, "");
                    }
                    else
                    {
                        //consultar.rellenarHistorico("", dgvHistorico_consultar, cmbUsuarios_historico, cbFecha_historico, dtpFecha_historico, cmbId_historico);                 
                    }
                    break;
                case "Test":
                    //consultar.cargaComboTest(cmbRMA_consultarTest, "AND RMA NOT LIKE 'PRCL%'");
                    break;
                case "Limpieza":
                    consultar.cargaComboBoxConsultarLimpieza(cmbConclusion_consultarLimpieza, cmbUsuario_consultarLimpieza);
                    break;
                case "No Seb":
                    //consultar.cargaMercanciaNoSeb(dgvConsultarNoSeb, "");
                    consultar.cargaComboBoxLote(cmbCliente_consultarNoSeb, "");
                    break;
                case "Parcel":
                    pnlParcel_consultarParcel.Visible = true;
                    pnlDetalles_consultarParcel.Visible = false;
                    //consultar.cargaCabecerasParcel(dgvConsultarCabecerasParcel, "");
                    //consultar.cargarComboParcel(cmbIdentificador_consultarParcel);
                    break;
                case "Acer":
                    pnlCabecerasAcer_consultarAcer.Visible = true;
                    pnlLineasAcer_consultarAcer.Visible = false;
                    //consultar.cargaCabecerasAcer(dgvCabeceras_consultarAcer, "");
                    //consultar.cargarComboParcel(cmbIdentificador_consultarParcel);
                    break;
                case "Gestión adicional":
                    //consultar.cargaGestionAdicional(dgvGestionAdicional, "");
                    consultar.cargaComboBoxGestion(cmbGestion_consultarGestionAdicional);
                    break;
                case "Producción":
                    consultar.cargaComboBoxProduccion(cmbUsuario_produccion);
                    /*consultar.cargaProduccion(dgvProduccion, cmbUsuario_produccion, dtpFecha_produccion.Text, tbTotalCh_produccion,
                        tbTotalC_produccion, tbTotalPnt_produccion, tbTotalPbt_produccion, tbTotalPa_produccion, tbTotalPpa_produccion,
                        tbTotalSt_produccion, tbTotal_produccion);
                    */
                    break;
                case "Informes":
                    consultar.cargaListaInformes(dgvInformes);
                    break;
                case "T. medios":
                    consultar.cargaTiemposMedios(dgvTiemposMedios);
                    break;
            }
        }

        private void pnl_validar_Click(object sender, EventArgs e)
        {
            //Cambiar titulo por pestaña
            lbl_titulo.Text = "Almacén";

            //Metodos que rellenaran con la informacion necesaria
            validar.cargaComboBoxValidar(cmbNumCamion_validar);

            //Cambiar entre paneles
            tab_insertar.Visible = false;
            tab_consultar.Visible = false;
            tbcAlmacen.Visible = true;
            pnl_config.Visible = false;
            tab_test.Visible = false;
            pnlTestIris.Visible = false;

            //Cambiar color de los paneles
            pnl_insertar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_consultar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_validar.BackColor = Color.FromArgb(133, 137, 162);
            pnl_test.BackColor = Color.FromArgb(121, 168, 163);
            pnl_user.BackColor = Color.FromArgb(121, 168, 163);
        }

        private void pnl_test_Click(object sender, EventArgs e)
        {

            //Cambiar titulo por pestaña
            lbl_titulo.Text = "Test";

            //Metodos que rellenaran con la informacion necesaria
            switch (tab_test.SelectedTab.Text)
            {
                //Comento las siguientes líneas para dejar "en pausa" lo que se lleve escrito en test
                case "Test":
                    //cmbRMA_test.Text = "";
                    test.cargaComboBoxTest(cmbRMA_test);
                    //dgvTest.Rows.Clear();
                    //tbFechaTest_test.Text = "";
                    //tbProveedor_test.Text = "";
                    //tbFechaEntrega_test.Text = "";
                    //lblNumTests_test.Text = "0/0";
                    break;
                case "Limpieza":
                    test.cargaInfoLimpieza(tbFecha_limpieza, tbManipulador_limpieza, idUsuario);
                    test.cargaComboBoxLimpieza(cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza);
                    break;
            }
            
            //Cambiar entre paneles
            tab_insertar.Visible = false;
            tab_consultar.Visible = false;
            tbcAlmacen.Visible = false;
            pnl_config.Visible = false;
            tab_test.Visible = true;
            pnlTestIris.Visible = false;

            //Cambiar color de los paneles
            pnl_insertar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_consultar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_validar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_test.BackColor = Color.FromArgb(133, 137, 162);
            pnl_user.BackColor = Color.FromArgb(121, 168, 163);
        }

        private void tab_test_SelectedIndexChanged(object sender, EventArgs e)
        {
            switch (tab_test.SelectedTab.Text)
            {
                //Comento las siguientes líneas para dejar "en pausa" lo que se lleve escrito en test
                case "Test":
                    //cmbRMA_test.Text = "";
                    test.cargaComboBoxTest(cmbRMA_test);
                    //dgvTest.Rows.Clear();
                    //tbFechaTest_test.Text = "";
                    //tbProveedor_test.Text = "";
                    //tbFechaEntrega_test.Text = "";
                    //lblNumTests_test.Text = "0/0";
                    break;

                case "Limpieza":
                    test.cargaInfoLimpieza(tbFecha_limpieza, tbManipulador_limpieza, idUsuario);
                    test.cargaComboBoxLimpieza(cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza);
                    break;
                case "Apartado":
                    test.cargarPalletsApartados(cmbPallet_apartado);
                    break;
                case "Acer":
                        test.cargaCombosInicialesAcer(cmbIdentificador_acer, cmbPalletDestino_acer);
                    break;
                case "Roturas":
                    if(dgvRoturas.RowCount == 0)
                    {
                        test.cargaComboIdentificadorRoturas(cmbIdentificador_roturas);
                    }
                    break;
                case "DTC":
                    if (dgvDtc.RowCount == 0)
                    {
                        test.cargaComboIdentificadorRoturas(cmbIdentificador_dtc);
                    }
                    break;
            }
        }

        private void pnl_user_Click(object sender, EventArgs e)
        {
            //Cambiar titulo por pestaña
            lbl_titulo.Text = "Configuración";

            //Cambiar entre paneles
            tab_insertar.Visible = false;
            tab_consultar.Visible = false;
            tbcAlmacen.Visible = false;
            pnl_config.Visible = true;
            tab_test.Visible = false;
            pnlTestIris.Visible = false;

            //Cambiar color de los paneles
            pnl_insertar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_consultar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_validar.BackColor = Color.FromArgb(121, 168, 163);
            pnl_test.BackColor = Color.FromArgb(121, 168, 163);
            pnl_user.BackColor = Color.FromArgb(133, 137, 162);

            utiles.compruebaRegistroEntrada(idUsuario, btnControlEntradas_ajustes);

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT permisoAddMaestro FROM usuarios WHERE idUser = '" + idUsuario + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                if(mySqlDataReader["permisoAddMaestro"].ToString() == "Si")
                {
                    btnAddReferencia_ajustes.Visible = true;
                    btnCambiarFamilia_ajustes.Visible = true;
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        //Muestra la pestaña ajustes.
        private void pnl_ajustes_Click(object sender, EventArgs e)
        {
            Ajustes ajustes = new Ajustes(nombreUser, idUsuario);
            ajustes.Show();
        }

        //Muestra la pestaña de usuarios.
        private void pnl_usuarios_Click(object sender, EventArgs e)
        {
            Usuarios usuarios = new Usuarios();
            usuarios.Show();
        }

        //Cierra sesion y te devuelve al login.
        private void pnlLogOut_config_Click(object sender, EventArgs e)
        {
            vntLogin login = new vntLogin();
            login.Show();
            this.Dispose();
            Console.WriteLine("Soy útil :)");
        }

        private Label lblTiempoRestanteEnUso;
        private int lineasEnCursoLimpieza = 0;
        private String referenciasAgrupadasLimpieza = "";
        private TimeSpan tiempoMedioTotalLimpieza = TimeSpan.Zero;

        //Función del contador cuenta atrás de test
        private void timerTiempoRestante_Tick(object sender, EventArgs e)
        {
            try
            {
                TimeSpan tiempoRestante = TimeSpan.Parse(lblTiempoRestanteEnUso.Text);
                if (tiempoRestante.TotalSeconds > 0)
                {
                    tiempoRestante = tiempoRestante.Subtract(TimeSpan.FromSeconds(1));

                    String minutos = "00", segundos = "00";

                    if (tiempoRestante.Minutes < 10)
                    {
                        minutos = "0" + tiempoRestante.Minutes;
                    }
                    else
                    {
                        minutos = "" + tiempoRestante.Minutes;
                    }

                    if (tiempoRestante.Seconds < 10)
                    {
                        segundos = "0" + tiempoRestante.Seconds;
                    }
                    else
                    {
                        segundos = "" + tiempoRestante.Seconds;
                    }

                    lblTiempoRestanteEnUso.Text = "00:" + minutos + ":" + segundos;
                }
                else
                {
                    timerTiempoRestante.Stop();
                    lblTiempoRestanteEnUso.Text = ":(";
                }
            }
            catch (Exception)
            {
                timerTiempoRestante.Stop();
            }
        }

        private void tbCodigoBarras_limpieza_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                test.cargaDgvLimpieza(dgvLimpieza, tbCodigoBarras_limpieza, tbPallet_limpieza, lblContadorRealizados_limpieza);
            }
        }

        //Metodo que inserta un nuevo camion, sus lineas, y actualiza el estado del pedido en el boton de confirmar insertar camion.
        private void btnInsertarCamion_Click(object sender, EventArgs e)
        {
            int error = 0;
            
            try
            {
                DialogResult confirm = MessageBox.Show("¿Estás seguro de que deseas confirmar el camión?",
                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if(confirm != DialogResult.Yes)
                {
                    error = -1;  goto fin_insert;
                }

                //Se comprueba que se han rellenado los campos para la cabecera.
                if (tbNCamion.Text == "" || cmb_transporte.Text == "")
                {
                    error = 1; goto fin_insert;
                } else if (dgvInsertCamion.RowCount == 0)
                {
                    error = 3; goto fin_insert;
                }

                Boolean selected = false;

                foreach(DataGridViewRow row in dgvInsertCamion.Rows)
                {
                    try
                    {
                        if (row.Cells["insertar_llegada"].Value.ToString() == "True")
                        {
                            selected = true;
                            break;
                        }
                    }
                    catch (NullReferenceException) { }   
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                String query = "";

                if (!selected)
                {
                    query = "SELECT * FROM linea_camion WHERE idCamion = 0";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (!mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Close();

                        confirm = MessageBox.Show("Se va a crear un camión vacío. ¿Estás segura de que deseas continuar?.",
                           "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation);

                        if(confirm != DialogResult.Yes)
                        {
                            error = -1; goto fin_insert;
                        }
                    }
                    mySqlDataReader.Close();
                }

                int nCamion = int.Parse(tbNCamion.Text), numEntrada = 0;
                String fecha = dtpFechaPedido.Text;
                String transporte = cmb_transporte.Text;

                int bultosTotales = 0, idTransporte = 0;

                query = "SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + transporte + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    idTransporte = int.Parse(mySqlDataReader["idTransporte"].ToString());
                }
                mySqlDataReader.Close();

                String nombreCamion = "";
                if(idTransporte == 5)
                {
                    nombreCamion = tbEspecificaciones_insertarCamion.Text;
                }

                //Insercion en la cabecera de camion.
                query = "INSERT INTO cabecera_camion (nCamion, fechaEntrega, idTransporte, bultosTotales, validado, tipoCamion, nombreCamion)" +
                       " VALUES ('" + nCamion + "', '" + fecha + "', " +
                       "'" + idTransporte + "', " + bultosTotales + ", 0, 'Llegada', '" + nombreCamion + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                for (int i = 0; i < dgvInsertCamion.RowCount; i++)
                {
                    DataGridViewRow row = dgvInsertCamion.Rows[i];
                    

                    //Try catch que captura la excepcion lanzada al comprobar que el checkbox es false
                    try
                    {
                        if (row.Cells["insertar_llegada"].Value.ToString() == "True")
                        {
                            String rma = row.Cells["insertar_RMA"].Value.ToString();

                            query = "SELECT idCamion, numEntrada FROM linea_camion " +
                                "WHERE rma = '" + dgvInsertCamion.Rows[i].Cells["insertar_RMA"].Value.ToString() + "' " +
                                "ORDER BY idLinea_camion DESC LIMIT 1";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            numEntrada = 0;
                            int idCamion = -1;
                            if (mySqlDataReader.HasRows) 
                            {
                                mySqlDataReader.Read();
                                idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                                numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString());
                            }
                            mySqlDataReader.Close();

                            query = "SELECT idCamion FROM cabecera_camion ORDER BY idCamion DESC LIMIT 1";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            int idCabeceraCamion = 0;
                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                idCabeceraCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                            }
                            mySqlDataReader.Close();

                            if (idCamion == 0)
                            {
                                query = "UPDATE linea_camion SET idCamion = '" + idCabeceraCamion + "' WHERE rma = '" + rma + "' AND numEntrada = '" + numEntrada + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                            else
                            {
                                int numBultos = int.Parse(row.Cells["numBultos_insertarCamion"].Value.ToString());

                                bultosTotales += numBultos;
                                numEntrada += 1;
                                query = "INSERT INTO linea_camion (idCamion, rma, numBultos, numEntrada) " +
                                    "VALUES('" + idCabeceraCamion + "', '" + rma + "'," + numBultos + ", '" + numEntrada + "')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }

                            if(numEntrada == 1)
                            {
                                query = "UPDATE cabeceras_rma SET estado = 'En camino', fechaEntrega = '" + fecha + "', numEntradas = '" + numEntrada + "' WHERE rma = '" + rma + "'";
                            }
                            else
                            {
                                query = "UPDATE cabeceras_rma SET estado = 'En camino', numEntradas = '" + numEntrada + "' WHERE rma = '" + rma + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "INSERT INTO entradas (rma, numEntrada, fecha, numCamion) " +
                                    "VALUES ('" + rma + "', '" + numEntrada + "', '" + fecha + "', '" + nCamion + ". " + cmb_transporte.Text + "')";
                            }
                            
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "UPDATE hoja_ruta_especiales SET idCamion = '" + idCabeceraCamion + "' WHERE rma = '" + rma + "' AND idCamion = '0'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                            "VALUES ('" + idUsuario + "', CONCAT('Asignado el RMA: " + rma + " al camión " + nCamion + "-" + cmb_transporte.Text + " y id: ', " +
                            "(SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + nCamion + "' AND idTransporte = '" + idTransporte + "' " +
                            "AND fechaEntrega LIKE '%" + DateTime.Today.ToString("yyyy") + "%')), '" + DateTime.Now + "', 'Oficina')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                    }
                    catch (NullReferenceException){}
                }

                /*
                //No sacamos los bultos por lo explicado en el siguiente comentario grande
                //Buscamos cuantos bultos hay en las líneas guardadas temporales
                query = "SELECT numBultos FROM linea_camion WHERE idCamion = '0'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                while (mySqlDataReader.Read())
                {
                    bultosTotales += int.Parse(mySqlDataReader["numBultos"].ToString());
                }

                mySqlDataReader.Close();
                */

                //Voy rectificando todos los RMA's de las líneas en el carrito, marcando cuántas entradas tiene el RMA correctamente y añadiendo las que sean necesarias
                query = "SELECT rma, numEntrada FROM linea_camion WHERE idCamion = 0";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    MySqlCommand mySqlCommand2;

                    while (mySqlDataReader.Read())
                    {
                        if (mySqlDataReader["numEntrada"].ToString() == "1")
                        {
                            query = "UPDATE cabeceras_rma SET numEntradas = '" + mySqlDataReader["numEntrada"].ToString() + "', estado = 'En camino', fechaEntrega = '" + fecha + "' " +
                                "WHERE rma = '" + mySqlDataReader["rma"].ToString() + "'";
                        }
                        else
                        {
                            query = "INSERT INTO entradas (rma, numEntrada, fecha, numCamion) " +
                                    "VALUES ('" + mySqlDataReader["rma"].ToString() + "', '" + mySqlDataReader["numEntrada"].ToString() + "', '" + fecha + "', '" + nCamion + ". " + cmb_transporte.Text + "')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            query = "UPDATE cabeceras_rma SET numEntradas = '" + mySqlDataReader["numEntrada"].ToString() + "', estado = 'En camino' " +
                                "WHERE rma = '" + mySqlDataReader["rma"].ToString() + "'";
                        }

                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();
                    }
                }
                mySqlDataReader.Close();

                //Cambio el id del camión de todas las líneas en el carrito (idCamion = 0)
                query = "UPDATE linea_camion SET idCamion = (SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + nCamion + "' AND " +
                    "idTransporte = '" + idTransporte + "' AND fechaEntrega LIKE '%" + DateTime.Today.ToString("yyyy") + "%') WHERE idCamion = 0";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

            /* Antes introduciamos los bultos, pero como siempre son uno, ya que lo guardabamos así pues simplemente está contando
               cuantos RMA's habían, ahora lo dejaremos en 0 y le daremos valor una vez validen dicho RMA
            if (bultosTotales > 0)
            {
                query = "UPDATE cabecera_camion SET bultosTotales = '" + bultosTotales + "' WHERE idCamion = (SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + nCamion + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();
            }
            */

            fin_insert:
                
                switch (error)
                {
                    case 1:
                        MessageBox.Show("Es necesario introducir todos los datos para insertarlos correctamente.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 3:
                        MessageBox.Show("No se puede crear un camión vacío.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 0:
                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                            "VALUES('" + idUsuario + "', CONCAT('Creacion del camion: " + tbNCamion.Text + "-" + cmb_transporte.Text + " con el id: " +
                            "', (SELECT idCamion FROM cabecera_camion ORDER BY idCamion DESC LIMIT 1)), '" + DateTime.Now + "')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        tbNCamion.Text = "";

                        MessageBox.Show("Datos insertados correctamente.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al insertar los datos. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                if(error == 0)
                {
                    insert.cargarRMAcamion(dgvInsertCamion, tbNCamion);
                }
            }
        }

        //Metodo que comprueba los filtros introducidos y crea la respectiva query.
        private void btn_buscar_Click(object sender, EventArgs e)
        {
            this.Cursor = Cursors.WaitCursor;
            buscarRMA();
            this.Cursor = Cursors.Default;
        }

        private void consultarRMA_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                buscarRMA();
            }
        }

        private void buscarRMA()
        {
            String whereQuery = "";
            String whereQueryEntradas = "";
            String innerQuery = "";
            String respuesta = "";
            int consulta = 1;
            lblRMAsCerrados_consultar.Visible = false;
            lblContadorRMAsCerrados_consultar.Visible = false;

            if (cmbCliente_consultar.Text != "Cliente" && cmbCliente_consultar.Text != "")
            {
                whereQuery += " AND nombre LIKE '%" + cmbCliente_consultar.Text + "%'";
                whereQueryEntradas += " AND nombre LIKE '%" + cmbCliente_consultar.Text + "%'";
            }

            if (cmbEstado_consultar.Text != "Estado" && cmbEstado_consultar.Text != "")
            {

                switch (cmbEstado_consultar.Text)
                {
                    case "En proceso":
                    case "En camino":
                    case "En almacen":
                        whereQuery += " AND estado LIKE '%" + cmbEstado_consultar.Text + "%' AND cabeceras_rma.fechaTest = '' AND numAlbaran = ''";
                        whereQueryEntradas += " AND entradas.fechaTest IS NULL AND numAbono = ''";
                        break;
                    case "Cerrado":
                        whereQuery += " AND cabeceras_rma.fechaTest != '' AND numAlbaran = ''";
                        whereQueryEntradas += " AND entradas.fechaTest IS NOT NULL AND numAbono = ''";
                        break;
                    case "Abonado":
                        whereQuery += " AND numAlbaran != ''";
                        whereQueryEntradas += " AND numAbono != ''";
                        break;
                }
            }

            if (tbNumPedido_consultar.Text != "")
            {
                whereQuery += " AND cabeceras_rma.rma LIKE '%" + tbNumPedido_consultar.Text + "%'";
                whereQueryEntradas += " AND entradas.rma LIKE '%" + tbNumPedido_consultar.Text + "%'";
            }

            if (dtpFechaEntradaDesde_consultarTest.Enabled == true)
            {
                whereQuery += " AND (fechaEntrega >= '" + dtpFechaEntradaDesde_consultarTest.Text + "' AND fechaEntrega <= '" + dtpFechaEntradaHasta_consultarTest.Text + "')";
                whereQueryEntradas += " AND (entradas.fecha >= '" + dtpFechaEntradaDesde_consultarTest.Text + "' AND entradas.fecha <= '" + dtpFechaEntradaHasta_consultarTest.Text + "')";
            }

            if(tbObservaciones_consultar.Text != "")
            {
                whereQuery += " AND cabeceras_rma.observaciones LIKE '%" + tbObservaciones_consultar.Text + "%'";
                whereQueryEntradas += " AND entradas.observacionesAbono LIKE '%" + tbObservaciones_consultar.Text + "%'";
            }

            if (tbMoPed_consultar.Text != "")
            {
                whereQuery += " AND cabeceras_rma.moPed = '" + tbMoPed_consultar.Text + "'";
                whereQueryEntradas += " AND cabeceras_rma.moPed = '" + tbMoPed_consultar.Text + "'";
            }
            /*
            if (tbNCamion_consultar.Text != "")
            {
                innerQuery = "INNER JOIN linea_camion on cabeceras_rma.rma = linea_camion.rma";
                whereQuery += " AND linea_camion.idCamion = (SELECT idCamion FROM cabecera_camion WHERE cabecera_camion.NCamion = '" + tbNCamion_consultar.Text + "')";
                consulta = consultar.caluclaIdCamion(int.Parse(tbNCamion_consultar.Text), dgvConsultarLote, whereQuery);

                
                if(consulta == false)
                {
                    whereQuery += " AND linea_camion.idCamion = (SELECT idCamion FROM cabecera_camion WHERE cabecera_camion.NCamion = '" + tbNCamion_consultar.Text + "' " +
                    "AND fechaEntrega LIKE '%" + DateTime.Today.ToString("yyyy") + "%')";
                    consulta = true;
                }
                else
                {
                    whereQuery += " AND linea_camion.idCamion = (SELECT idCamion FROM cabecera_camion WHERE cabecera_camion.NCamion = '" + tbNCamion_consultar.Text + "')";
                }
                

                lblRMAsCerrados_consultar.Visible = true;
                lblContadorRMAsCerrados_consultar.Visible = true;
            }
            */

            if (dtpFechaTest_consultar.Enabled == true)
            {
                whereQuery += " AND cabeceras_rma.fechaTest = '" + dtpFechaTest_consultar.Text + "'";
                whereQueryEntradas += " AND entradas.fechaTest = '" + dtpFechaTest_consultar.Text + "'";
            }

            if (dtpFechaAbono_consultar.Enabled == true)
            {
                String fechaAbono = dtpFechaAbono_consultar.Text.Split('/')[2] + "-" + dtpFechaAbono_consultar.Text.Split('/')[1] + "-" + dtpFechaAbono_consultar.Text.Split('/')[0];
                whereQuery += " AND cabeceras_rma.fechaAbono = '" + fechaAbono + "'";
                whereQueryEntradas += " AND entradas.fechaAbono = '" + fechaAbono + "'";
            }

            if(cbAgora_consultar.Checked == true)
            {
                if (pnlAgora_consultar.BackColor == Color.LightGreen)
                {
                    whereQuery += " AND cabeceras_rma.agora = '1'";
                    whereQueryEntradas += " AND cabeceras_rma.agora = '1'";
                }
                else
                {
                    whereQuery += " AND cabeceras_rma.agora = '0'";
                    whereQueryEntradas += " AND cabeceras_rma.agora = '0'";
                }   
            }

            if (tbNCamion_consultar.Text != "")
            {
                
                consulta = consultar.caluclaIdCamion(int.Parse(tbNCamion_consultar.Text), dgvConsultarLote, whereQuery, whereQueryEntradas);

                
                if(consulta == 1)
                {
                    innerQuery = "INNER JOIN linea_camion on cabeceras_rma.rma = linea_camion.rma";
                    whereQuery += " AND linea_camion.idCamion = (SELECT idCamion FROM cabecera_camion WHERE cabecera_camion.NCamion = '" + tbNCamion_consultar.Text + "') AND linea_camion.numEntrada < '2'";
                    whereQueryEntradas += " AND entradas.numCamion LIKE '" + tbNCamion_consultar.Text + ". %'";
                }
                else if(consulta == 2)
                {
                    innerQuery = "INNER JOIN linea_camion on cabeceras_rma.rma = linea_camion.rma";
                    whereQuery += " AND linea_camion.idCamion = (SELECT idCamion FROM cabecera_camion WHERE cabecera_camion.NCamion = '" + tbNCamion_consultar.Text + "' " +
                        "AND fechaEntrega LIKE '%" + DateTime.Today.ToString("yyyy") + "%') AND linea_camion.numEntrada < '2'";

                    if (whereQueryEntradas.Contains("entradas.fecha"))
                    {
                        whereQueryEntradas += " AND entradas.numCamion LIKE '" + tbNCamion_consultar.Text + ". %'";
                    }
                    else
                    {
                        whereQueryEntradas += " AND entradas.numCamion LIKE '" + tbNCamion_consultar.Text + ". %' AND entradas.fecha LIKE '%" + DateTime.Today.ToString("yyyy") + "%'";
                    }
                }
                
                lblRMAsCerrados_consultar.Visible = true;
                lblContadorRMAsCerrados_consultar.Visible = true;
            }

            if (consulta != 0)
            {
                respuesta = consultar.cargaLotes(whereQuery, whereQueryEntradas, innerQuery, dgvConsultarLote);
            }

            if(tbNCamion_consultar.Text != "")
            {
                lblContadorRMAsCerrados_consultar.Text = respuesta;
            }
        }

        //Metodo que muestra las lineas de la cabecera al hacer doble click en insertar camion, consultar lote y la cabecera en consultar camion.
        private void dgvInsertCamion_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            utiles.visualizar_lineas(dgvInsertCamion, e);
        }

        private void dgvConsultarLote_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            utiles.visualizar_lineas(dgvConsultarLote, e);
        }

        private void dgvConsultarCabecera_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (dgvConsultarCamion.Rows[e.RowIndex].Cells["tipoCamion_consultarCamion"].Value.ToString() == "Llegada")
                {
                    utiles.visualizar_cabecera(int.Parse(dgvConsultarCamion.Rows[e.RowIndex].Cells["idCamion_consultarCamion"].Value.ToString()));
                }
                else
                {
                    utiles.visualizar_cabeceraPallets(int.Parse(dgvConsultarCamion.Rows[e.RowIndex].Cells["idCamion_consultarCamion"].Value.ToString()));
                }
            }
            catch (ArgumentOutOfRangeException) { }  
        }

        //Aplica los filtros escritos en consultar pallets.
        private void btn_consultarPallet_buscar_Click(object sender, EventArgs e)
        {
            String whereQuery = "", innerQuery = "";

            if (tbCMMF_consultar.Text != "")
            {
                whereQuery += " AND linea_test_productos.idTest_linea = '" + tbCMMF_consultar.Text + "'";
                innerQuery += "INNER JOIN linea_test_productos ON pallets.idPallet = linea_test_productos.idPallet ";
            }

            if (cmbTipoPallet_consultar.Text != "Tipo de pallet" && cmbTipoPallet_consultar.Text != "")
            {
                if(cmbTipoPallet_consultar.Text == "PN")
                {
                    whereQuery += " AND pallets.tipoPallet LIKE 'PN %'";
                }
                else if(cmbTipoPallet_consultar.Text == "PPA")
                {
                    whereQuery += " AND pallets.tipoPallet LIKE '%PPA%'";
                }
                else
                {
                    whereQuery += " AND pallets.tipoPallet = '" + cmbTipoPallet_consultar.Text + "'";
                }
            }

            if (cmbLocalizacion_consultar.Text != "" && cmbLocalizacion_consultar.Text != "Localizacion")
            {
                whereQuery += " AND pallets.localizacion = '" + cmbLocalizacion_consultar.Text + "'";
            }

            if(tbPallet_consultar.Text != "")
            {
                whereQuery += " AND pallets.idPallet = " + tbPallet_consultar.Text;
            }

            if(tbNombrePallet_consultarPallet.Text != "")
            {
                whereQuery += " AND (pallets.nombrePallet LIKE '%" + tbNombrePallet_consultarPallet.Text + "%' OR pallets.nombrePalletAntiguo LIKE '%" + tbNombrePallet_consultarPallet.Text + "%')";
            }

            if (cbFechaApertura_consultarPallet.Checked == true)
            {
                whereQuery += " AND (pallets.fechaAbierto >= '" + dtpFechaDesde_consultarPallet.Text + "' AND pallets.fechaAbierto <= '" + dtpFechaHasta_consultarPallet.Text + "')";
            }
            else if(cbFechaCierre_consultarPallet.Checked == true)
            {
                whereQuery += " AND (pallets.fechaCerrado >= '" + dtpFechaDesde_consultarPallet.Text + "' AND pallets.fechaCerrado <= '" + dtpFechaHasta_consultarPallet.Text + "')";
            }

            consultar.cargaPallets(whereQuery, innerQuery, dgv_consultarPallet);
        }

        //Busca el camión que se va a proceder a validar
        private void btnBuscar_validar_Click(object sender, EventArgs e)
        {
            validar.rellenarDataGridView(cmbNumCamion_validar, dgv_validar, lbl_fecha_llegada, lbl_empresa_transporte);
        }

        private void btn_incidencia_validar_Click(object sender, EventArgs e)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                int nCamion = 0;

                // Comprueba si tiene líneas el dgv (si se ha seleccionado camión) para saber si la incidencia es incidencia o por agencia.
                if (dgv_validar.Rows.Count != 0)
                {
                    String rma = dgv_validar.Rows[0].Cells["validar_RMA"].Value.ToString();

                    String query = "SELECT idCamion FROM linea_camion WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        nCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                    }

                    mySqlDataReader.Close();
                }

                AgregarIncidencia_validar agregarIncidencia_validar = new AgregarIncidencia_validar(nCamion, cmbNumCamion_validar, dgv_validar, lbl_fecha_llegada, lbl_empresa_transporte, idUsuario, lblRespuesta_insertarRMAs);
                agregarIncidencia_validar.Show();
            }
            catch (Exception)
            {
                MessageBox.Show("Debes seleccionar un camión para crear una incidencia",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        //Aplica los filtros escritos en consultar camion.
        private void btnBuscarCamion_consultar_Click(object sender, EventArgs e)
        {
            String whereQuery = "", innerQuery = "";

            if (tbNumCamion_consultar.Text != "")
            {
                whereQuery += " AND (cabecera_camion.NCamion LIKE '%" + tbNumCamion_consultar.Text + "%' OR cabecera_camion.nombreCamion LIKE '%" + tbNumCamion_consultar.Text + "%')";
            }

            if (tbRMA_consultar.Text != "")
            {
                whereQuery += " AND linea_camion.rma LIKE '%" + tbRMA_consultar.Text + "%'";
                innerQuery = "INNER JOIN linea_camion ON cabecera_camion.idCamion = linea_camion.idCamion ";
            }

            if (cbFechaEntrega_consultarCamion.Checked == true)
            {
                whereQuery += " AND (cabecera_camion.fechaEntrega >= '" + dtpFechaDesde_consultarCamion.Text + "' AND cabecera_camion.fechaEntrega <= '" + dtpFechaHasta_consultarCamion.Text + "')";
            }

            if(cmbTipoCamion_consultar.Text != "")
            {
                whereQuery += " AND cabecera_camion.tipoCamion = '" + cmbTipoCamion_consultar.Text + "'";
            }

            if(cmbEmpresaTransporte_consultarCamion.Text != "")
            {
                whereQuery += " AND cabecera_camion.idTransporte = '" + cmbEmpresaTransporte_consultarCamion.Text.Split('.')[0] + "'";
            }

            consultar.cargaCamiones(whereQuery, dgvConsultarCamion, innerQuery);
        }

        private void btnCargarRMA_test_Click(object sender, EventArgs e)
        {
            buscarEntrada = false;

            if(cmbRMA_test.Text != "")
            {
                this.Cursor = Cursors.WaitCursor;
                if (cmbRMA_test.Text.StartsWith("V") || cmbRMA_test.Text.StartsWith("ND"))
                {
                    //test.rellenarDataGridViewTest(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, tbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "", 0);
                }
                else
                {
                    if (btnAgrupar_test.Tag.ToString() == "Agrupar")
                    {
                        test.rellenarDataGridViewTest(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, cmbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "", 1, tbObservacionesOficina_test);
                    }
                    else
                    {
                        test.actualizaDatosTest(dgvTest, cmbRMA_test.Text);
                        test.rellenarDataGridViewTest(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, cmbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "", 0, tbObservacionesOficina_test);
                    }
                }
                this.Cursor = Cursors.Default;
            }
            else
            {
                MessageBox.Show("Es necesario especificar un RMA.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            buscarEntrada = true;
        }

        private DataGridViewCellEventArgs ePrincipal;
        private int rehacer;
        //Recoge la familia y el cmmf del elemento seleccionado del datagrid y carga el panel del test.
        public void dgvTest_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            String query = "";
            this.ePrincipal = e;
            rehacer = 0;
            int unidadesIntroducidas = 0, error = 0;

            try
            {
                //Recoge la fecha y hora del inicio del test.
                inicio = DateTime.Now;
                btnAccionDerecha_testIris.Visible = true;
                btnAccionIzquierda_testIris.Visible = true;
                btnFinalizarTest_testIris.Visible = false;
                cmbOpciones_testIris.Visible = false;
                lblPregunta_testIris.Visible = true;
                int p = e.RowIndex;
                if (e.ColumnIndex == dgvTest.Columns["test_test"].Index)
                {
                    //Controlar si ha sido clicada la cabecera.
                    if (e.RowIndex != -1)
                    {
                        if (cmbRMA_test.Text == "")
                        {
                            error = 4; goto finDgvCellClick;
                        }

                        if (dgvTest.Columns["fechaFabricacion_test"].ReadOnly == true)
                        {
                            error = 5; goto finDgvCellClick;
                        }

                        if(cmbFechaEntrega_test.Text == "")
                        {
                            error = 6; goto finDgvCellClick;
                        }

                        try
                        {
                            if ((cmbRMA_test.Text.StartsWith("V") && dgvTest.Rows[e.RowIndex].Cells["id_test"].Value.ToString() == "") || (cmbRMA_test.Text.StartsWith("ND") && dgvTest.Rows[e.RowIndex].Cells["id_test"].Value.ToString() == ""))
                            {
                                error = -1; goto finDgvCellClick;
                            }
                        }
                        catch (NullReferenceException)
                        {
                            error = -1; goto finDgvCellClick;
                        }

                        rehacerTest:

                        try
                        {
                            if (dgvTest.Rows[e.RowIndex].Cells["cmmf_test"].Value.ToString() == "" || dgvTest.Rows[e.RowIndex].Cells["refProducto_test"].Value.ToString() == "") {}
                        }
                        catch (NullReferenceException)
                        {
                            error = 3; goto finDgvCellClick;
                        }

                        //distinto color verde y rojo (línea eliminada)
                        if (dgvTest.Rows[e.RowIndex].Cells["test_test"].Style.BackColor != Color.FromArgb(255, 40, 180, 99) && dgvTest.Rows[e.RowIndex].Cells["test_test"].Style.BackColor != Color.FromArgb(255, 245, 183, 177) ||
                            dgvTest.Rows[e.RowIndex].Cells["test_test"].Value.ToString() == "Test" || rehacer == 1)
                        {
                            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                            if (btnAgrupar_test.Tag.ToString() == "Agrupar")
                            {
                                unidadesIntroducidas = int.Parse(dgvTest.Rows[e.RowIndex].Cells["unidades_test"].Value.ToString());

                                if (unidadesIntroducidas > int.Parse(dgvTest.Rows[e.RowIndex].Cells["unidadesTotales_test"].Value.ToString()))
                                {
                                    error = 1; goto finDgvCellClick;
                                }
                                
                                query = "SELECT COUNT(*) AS unidades FROM linea_test_productos WHERE CMMF = '" +
                                    "" + dgvTest.Rows[e.RowIndex].Cells["cmmf_test"].Value.ToString() + "' " +
                                    "AND rma = '" + cmbRMA_test.Text + "' AND conclusion = ''";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();
                                    if(mySqlDataReader["unidades"].ToString() != "0")
                                    {
                                        mySqlDataReader.Close();
                                        error = 2; goto finDgvCellClick;
                                    }
                                }
                                mySqlDataReader.Close();
                            }

                            if (dgvTest.Rows[e.RowIndex].Cells["familia_test"].Value.ToString() != "")
                            {

                                if (dgvTest.Rows[e.RowIndex].Cells["familia_test"].Value.ToString() == "53. Sin test iris")
                                {
                                    //Panel con las preguntas de test
                                    pnlPreguntas_test.Visible = false;
                                }
                                else
                                {
                                    pnlPreguntas_test.Visible = true;

                                }
                                indexCellTest = e.RowIndex;

                                tbCodIris_testIris.Text = "";

                                String cmmf = dgvTest.Rows[e.RowIndex].Cells["cmmf_test"].Value.ToString();
                                String familia = dgvTest.Rows[e.RowIndex].Cells["familia_test"].Value.ToString();
                                String referencia = dgvTest.Rows[e.RowIndex].Cells["refProducto_test"].Value.ToString();

                                try
                                {
                                    idProducto = dgvTest.Rows[e.RowIndex].Cells["id_test"].Value.ToString();
                                }
                                catch (NullReferenceException)
                                {
                                    idProducto = "noTiene";
                                }

                                tbCMMF_testIris.Text = cmmf;
                                String[] datosFamilia = familia.Split('.');
                                tbFamilia_testIris.Text = datosFamilia[0];
                                tbReferencia_TestIris.Text = referencia;

                                try
                                {
                                    if (dgvTest.Rows[e.RowIndex].Cells["garantia_test"].Value.ToString() == "N")
                                    {
                                        tbCodIris_testIris.Text = "18X - 6 Y5";
                                    }
                                }
                                catch (NullReferenceException) { }

                                query = "SELECT codigoSubFamilia, familiaCorrecta, estadoSAP FROM ref_cmmf_fam WHERE cmmf = '" + cmmf + "' AND referenciaProducto = '" + referencia + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();
                                    int familiaCorrecta = int.Parse(mySqlDataReader["familiaCorrecta"].ToString());
                                    int codigoSubFamilia = int.Parse(mySqlDataReader["codigoSubFamilia"].ToString());
                                    String estadoSAP = mySqlDataReader["estadoSAP"].ToString();

                                    mySqlDataReader.Close();

                                    if (familiaCorrecta == 0)
                                    {
                                        EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(codigoSubFamilia, cmmf, referencia, e, dgvTest, idProducto, lblPregunta_testIris, btnAccionDerecha_testIris, btnAccionIzquierda_testIris, btnFinalizarTest_testIris, idUsuario, cmbRMA_test, cmbPallet_testIris, lblTiempo_medio, tab_test, pnlTestIris, tbFamilia_testIris);
                                        especificacionFamilia.Show();
                                        datosFamilia[0] = codigoSubFamilia.ToString();
                                    }
                                    else
                                    {
                                        int estadoSAPint = 0;

                                        if (estadoSAP != "")
                                        {
                                            estadoSAPint = 1;

                                            lblEstadoSAP_testIris.Visible = true;
                                            lblEstadoEnunciado_testIris.Visible = true;

                                            lblEstadoSAP_testIris.Text = estadoSAP;

                                            cmbConclusionFinal_testIris.Items.Clear();
                                            cmbConclusionFinal_testIris.Items.Add("CH");
                                        }
                                        else
                                        {
                                            lblEstadoSAP_testIris.Visible = false;
                                            lblEstadoEnunciado_testIris.Visible = false;

                                            cmbConclusionFinal_testIris.Items.Clear();

                                            query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'Test' AND nombrePallet != 'Especial'";
                                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                                            mySqlDataReader = mySqlCommand.ExecuteReader();

                                            if (mySqlDataReader.HasRows)
                                            {
                                                while (mySqlDataReader.Read())
                                                {
                                                    cmbConclusionFinal_testIris.Items.Add(mySqlDataReader["nombrePallet"].ToString());
                                                }
                                            }
                                            mySqlDataReader.Close();
                                        }

                                        //Buscamos para saber si ya se ha guardado el tiempo inicial o no del test
                                        query = "SELECT idArticulo FROM tiempo_test_aux WHERE idArticulo = '" + idProducto + "'";
                                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                                        mySqlDataReader = mySqlCommand.ExecuteReader();

                                        if (!mySqlDataReader.HasRows)
                                        {
                                            mySqlDataReader.Close();

                                            query = "INSERT INTO tiempo_test_aux (idArticulo, idFamilia, numPregunta, tiempoInicio) VALUES " +
                                                "('" + idProducto + "', '0', '0', '" + DateTime.Now + "')";
                                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                                            mySqlCommand.ExecuteNonQuery();
                                        }
                                        else
                                        {
                                            mySqlDataReader.Close();
                                        }

                                        lblTiempoRestanteEnUso = lblTiempo_medio;
                                        test.realizarTest(e, int.Parse(datosFamilia[0]), dgvTest, idProducto, lblPregunta_testIris, btnAccionDerecha_testIris, btnAccionIzquierda_testIris, btnFinalizarTest_testIris, idUsuario, cmbRMA_test, cmbPallet_testIris, lblTiempo_medio, tab_test, pnlTestIris, tbFamilia_testIris, estadoSAPint, tbCMMF_testIris.Text, timerTiempoRestante);

                                        tbCodIris_testIris.Focus();
                                    }
                                    pnlPreguntas_test.Visible = false;
                                }
                            }
                        }
                        else
                        {
                            if (dgvTest.Rows[e.RowIndex].Cells["test_test"].Style.BackColor == Color.FromArgb(255, 40, 180, 99))
                            {
                                DialogResult confirmar = MessageBox.Show("Este test ya ha sido realizado anteriormente. ¿Desea rectificar el test?",
                                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                                if (confirmar == DialogResult.Yes)
                                {
                                    rehacer = 1;
                                    goto rehacerTest;
                                }
                            }
                            else
                            {
                                MessageBox.Show("Esta línea ha sido eliminada.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            }
                        }
                    }
                }

                finDgvCellClick:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("Se han introducido más unidades de las totales que hay, por favor, selecciona una cantidad menor.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;

                    case 2:
                        MessageBox.Show("Este cmmf tiene información particular asociada a algún artículo, por favor, realiza el test individualmente.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;

                    case 3:
                        MessageBox.Show("Es necesario introducir mínimo un CMMF y una referencia correctas.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;

                    case 4:
                        MessageBox.Show("No hay ningún RMA seleccionado en el desplegable, parece que se ha debido de borrar en algún momento.\n" +
                                        "Por favor, asegúrate de especificar el RMA correcto.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;

                    case 5:
                        MessageBox.Show("No se puede realizar el test debido a que el RMA ya se encuentra abonado.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 6:
                        MessageBox.Show("Este RMA tiene más de una fecha de entrega. Es necesario antes de tratar cualquier artículo especificar la entrada, para asignar los artículos a dicha entrada.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (NullReferenceException) { }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void dgvTest_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex != -1)
            {
                if (dgvTest.Rows[e.RowIndex].Cells[e.ColumnIndex] == dgvTest.Rows[e.RowIndex].Cells["fechaFabricacion_test"])
                {
                    test.calculaGarantia(e, dgvTest);
                }
                else if (dgvTest.Rows[e.RowIndex].Cells[e.ColumnIndex] == dgvTest.Rows[e.RowIndex].Cells["refProducto_test"])
                {
                    try
                    {
                        if(dgvTest.Rows[e.RowIndex].Cells["cmmf_test"].Value.ToString() == "") { }
                    }
                    catch (NullReferenceException) 
                    {
                        try
                        {
                            String referencia = dgvTest.Rows[e.RowIndex].Cells["refProducto_test"].Value.ToString();

                            String cmmf = test.calculaCMMF(referencia);
                            dgvTest.Rows[e.RowIndex].Cells["cmmf_test"].Value = cmmf;

                            String descripcion = test.calculaDescripcion(cmmf);
                            dgvTest.Rows[e.RowIndex].Cells["descripcion_test"].Value = descripcion;

                            String familia = test.calculaFamilia(referencia);
                            dgvTest.Rows[e.RowIndex].Cells["familia_test"].Value = familia;
                        }
                        catch (NullReferenceException) { }
                    }

                }
                else if (dgvTest.Rows[e.RowIndex].Cells[e.ColumnIndex] == dgvTest.Rows[e.RowIndex].Cells["cmmf_test"])
                {
                    try
                    {
                        if(dgvTest.Rows[e.RowIndex].Cells["refProducto_test"].Value.ToString() == "") { }
                    }
                    catch (NullReferenceException) 
                    {
                        try
                        {
                            String cmmf = dgvTest.Rows[e.RowIndex].Cells["cmmf_test"].Value.ToString();

                            String referencia = test.calculaReferencia(cmmf);
                            dgvTest.Rows[e.RowIndex].Cells["refProducto_test"].Value = referencia;

                            String descripcion = test.calculaDescripcion(cmmf);
                            dgvTest.Rows[e.RowIndex].Cells["descripcion_test"].Value = descripcion;

                            String familia = test.calculaFamilia(referencia);
                            dgvTest.Rows[e.RowIndex].Cells["familia_test"].Value = familia;
                        }
                        catch (NullReferenceException) { }
                    }
                }
                else if (dgvTest.Rows[e.RowIndex].Cells[e.ColumnIndex] == dgvTest.Rows[e.RowIndex].Cells["unidades_test"] && cmbRMA_test.Text.Contains("HB-"))
                {
                    dgvTest.Rows[e.RowIndex].Cells["unidadesTotales_test"].Value = dgvTest.Rows[e.RowIndex].Cells["unidades_test"].Value.ToString();  
                }
            }    
        }

        private void dgv_consultarPallet_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if(e.ColumnIndex == dgv_consultarPallet.Columns["fechaSalida_consultarPallet"].Index)
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgv_consultarPallet, e, idUsuario);
                especificacionFamilia.ShowDialog();
            }
            else
            {
                consultar.mostrarInfoPallet(dgv_consultarPallet, e, tbCMMF_consultar.Text, idUsuario);
            }   
        }

        private void dgvLimpieza_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            int error = 0;
            try
            {
                if (e.ColumnIndex == dgvLimpieza.Columns["btnFinalizar_limpieza"].Index)
                {
                    try
                    {
                        String query = "";

                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        query = "SELECT idRegistro FROM posibles_destinos_cmmf WHERE cmmf = '" + dgvLimpieza.Rows[e.RowIndex].Cells["cmmf_limpieza"].Value.ToString() + "' " +
                            "AND destino = '" + dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Close();
                            error = 7; goto fin_dgvLimpieza_cellClick;
                        }
                        else
                        {
                            mySqlDataReader.Close();
                        }

                        String conclusion = dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString();
                        String nombrePallet = "";

                        if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() == "B")
                        {
                            if(cmbPalletDestinoB_limpieza.Text == "")
                            {
                                error = 3; goto fin_dgvLimpieza_cellClick;
                            }
                            else
                            {
                                nombrePallet = cmbPalletDestinoB_limpieza.Text;
                            }
                        }
                        else if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() == "C")
                        {
                            if (cmbPalletDestinoRe_limpieza.Text == "")
                            {
                                error = 4; goto fin_dgvLimpieza_cellClick;
                            }
                            else
                            {
                                nombrePallet = cmbPalletDestinoRe_limpieza.Text;
                            }
                        }
                        else if(dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() == "CH3")
                        {
                            if (!cmbPalletDestinoCH_limpieza.Text.Contains("CH"))
                            {
                                error = 8; goto fin_dgvLimpieza_cellClick;
                            }
                            else
                            {
                                nombrePallet = cmbPalletDestinoCH_limpieza.Text;
                            }
                        }
                        else if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() == "IST")
                        {
                            if (!cmbPalletDestinoCH_limpieza.Text.Contains("IST"))
                            {
                                error = 9; goto fin_dgvLimpieza_cellClick;
                            }
                            else
                            {
                                nombrePallet = cmbPalletDestinoCH_limpieza.Text;
                            }
                        }
                        else if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() == "AMZN C")
                        {
                            if (!cmbPalletDestinoCH_limpieza.Text.Contains("Especial"))
                            {
                                error = 10; goto fin_dgvLimpieza_cellClick;
                            }
                            else
                            {
                                nombrePallet = cmbPalletDestinoCH_limpieza.Text;
                            }
                        }
                        else if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() == "AMZN CH")
                        {
                            if (!cmbPalletDestinoCH_limpieza.Text.Contains("Especial"))
                            {
                                error = 10; goto fin_dgvLimpieza_cellClick;
                            }
                            else
                            {
                                nombrePallet = cmbPalletDestinoCH_limpieza.Text;
                            }
                        }

                        String observaciones = "";
                        String id = dgvLimpieza.Rows[e.RowIndex].Cells["id_limpieza"].Value.ToString();

                        try
                        {
                            observaciones = dgvLimpieza.Rows[e.RowIndex].Cells["comentario_limpieza"].Value.ToString();
                        }
                        catch (NullReferenceException)
                        {
                            observaciones = "";
                        }

                        query = "SELECT idPallet, cerrado FROM pallets WHERE nombrePallet = '" + nombrePallet + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        String idPallet = "";
                        Boolean cerrado = false;
                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            idPallet = mySqlDataReader["idPallet"].ToString();
                            cerrado = Boolean.Parse(mySqlDataReader["cerrado"].ToString());
                        }
                        mySqlDataReader.Close();

                        if(cerrado)
                        {
                            error = 5; goto fin_dgvLimpieza_cellClick;
                        }

                        //Sacamos el número de orden correspondiente
                        int numOrden = 0;
                        //Si está rectificando la limpieza
                        if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Style.BackColor == Color.FromArgb(212, 239, 223))
                        {
                            numOrden = test.cargaNumOrden(idPallet, id, 2, 0);

                            query = "INSERT INTO relacion_num_orden (idArticulo, idPallet, numOrden) " +
                               "VALUES ('" + id + "', '" + idPallet + "', '" + numOrden + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                        }
                        //Si está haciendo la limpieza de primeras
                        else
                        {
                            numOrden = test.cargaNumOrden(idPallet, id, 0, 0);

                            query = "INSERT INTO relacion_num_orden (idArticulo, idPallet, numOrden) " +
                                "VALUES ('" + id + "', '" + idPallet + "', '" + numOrden + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }

                        int origen = 0;

                        //Buscaremos si existe el id en las tres tablas posibles, o linea_tets_productos (viene por test / agencia), o en
                        //mercancia_parcel (viene por parcel) o en lineas_roturas (viene por roturas).
                        query = "SELECT idTest_linea FROM linea_test_productos WHERE idTest_linea = '" + id + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            origen = 1;
                        }
                        else
                        {
                            mySqlDataReader.Close();

                            query = "SELECT idProducto FROM mercancia_parcel WHERE idProducto = '" + id + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                origen = 2;
                            }
                            else
                            {
                                mySqlDataReader.Close();

                                query = "SELECT idLineasRoturas FROM lineas_roturas WHERE idLineasRoturas = '" + id + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    origen = 3;
                                }
                                else
                                {
                                    mySqlDataReader.Close();
                                    error = 6; goto fin_dgvLimpieza_cellClick;
                                }
                            }
                        }
                        mySqlDataReader.Close();

                        String campo = "";
                        
                        DateTime tiempoInicial = DateTime.Now;
                        DateTime tiempoFinal = DateTime.Now;
                        TimeSpan tiempoTardadoTotal = TimeSpan.Zero, tiempoTardado = TimeSpan.Zero;

                        //___________________________________________________Calculo del tiempo tardado___________________________________________________

                        //Solo lo haremos si la línea es distinta de verde, está haciendo un test de primeras, y no rehaciendo
                        if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Style.BackColor != Color.FromArgb(212, 239, 223))
                        {
                            query = "SELECT tiempoInicio FROM tiempo_test_aux WHERE idArticulo = '" + id + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                try
                                {
                                    tiempoInicial = DateTime.Parse(mySqlDataReader["tiempoInicio"].ToString());
                                }
                                catch (Exception) { }
                            }
                            mySqlDataReader.Close();

                            tiempoTardadoTotal = tiempoFinal - tiempoInicial;
                            tiempoTardado = tiempoFinal - tiempoInicial;

                            try
                            {
                                tiempoTardado = TimeSpan.FromSeconds(tiempoTardado.TotalSeconds / lineasEnCursoLimpieza);
                            }
                            catch (Exception) { }

                            query = "DELETE FROM tiempo_test_aux WHERE idArticulo = '" + id + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                       
                        //_________________________________________________________________________________________________________________________________

                        switch (origen)
                        {
                            case 1:
                                query = "SELECT conclusion FROM linea_test_productos WHERE idTest_linea = '" + id + "'";
                                campo = "conclusion";
                                break;
                            case 2:
                                query = "SELECT destino FROM mercancia_parcel WHERE idProducto = '" + id + "'";
                                campo = "destino";
                                break;
                            case 3:
                                query = "SELECT conclusion FROM lineas_roturas WHERE idLineasRoturas = '" + id + "'";
                                campo = "conclusion";
                                break;
                        }

                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        String conclusionQuery = "";
                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            conclusionQuery = mySqlDataReader[campo].ToString(); 
                        }
                        mySqlDataReader.Close();

                        switch (origen)
                        {
                            case 1:
                                query = "UPDATE linea_test_productos SET idPallet = '" + idPallet + "', idPalletPNT = '" + tbCodigoBarras_limpieza.Text + "', conclusion = '" + conclusion + "', " +
                                    "conclusionFinal = '" + conclusionQuery + "', observacionesLimpieza = '" + observaciones + "', idUserLimpieza = '" + idUsuario + "', numOrden = '" + numOrden + "', fechaLimpieza = '" + DateTime.Today.ToString("yyyy-MM-dd") + "', " +
                                    "horaInicioLimpieza = '" + tiempoInicial.ToString("HH:mm:ss") + "', horaFinLimpieza = '" + tiempoFinal.ToString("HH:mm:ss") + "', tiempoTardadoLimpieza = '" + tiempoTardado + "' " +
                                    "WHERE idTest_linea = '" + id + "'";
                                break;
                            case 2:
                                query = "UPDATE mercancia_parcel SET idPallet = '" + idPallet + "', idPalletPNT = '" + tbCodigoBarras_limpieza.Text + "', destino = '" + conclusion + "', " +
                                    "destinoFinal = '" + conclusionQuery + "', observacionesLimpieza = '" + observaciones + "', idUserLimpieza = '" + idUsuario + "', fechaLimpieza = '" + DateTime.Today.ToString("yyyy-MM-dd") + "', " +
                                    "horaInicioLimpieza = '" + tiempoInicial.ToString("HH:mm:ss") + "', horaFinLimpieza = '" + tiempoFinal.ToString("HH:mm:ss") + "', tiempoTardadoLimpieza = '" + tiempoTardado + "' " +
                                    "WHERE idProducto = '" + id + "'";
                                break;
                            case 3:
                                query = "UPDATE lineas_roturas SET palletDestino = '" + idPallet + "', palletDestinoAnterior = '" + tbCodigoBarras_limpieza.Text + "', destinoLimpieza = '" + conclusion + "', " +
                                    "observacionesLimpieza = '" + observaciones + "', idUserLimpieza = '" + idUsuario + "', fechaLimpieza = '" + DateTime.Today.ToString("yyyy-MM-dd") + "', numOrden = '" + numOrden + "', " +
                                    "horaInicioLimpieza = '" + tiempoInicial.ToString("HH:mm:ss") + "', horaFinLimpieza = '" + tiempoFinal.ToString("HH:mm:ss") + "', tiempoTardadoLimpieza = '" + tiempoTardado + "' " +
                                    "WHERE idLineasRoturas = '" + id + "'";
                                break;
                        }
                        
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        String referencia = dgvLimpieza.Rows[e.RowIndex].Cells["referencia_limpieza"].Value.ToString();
                        String cmmf = dgvLimpieza.Rows[e.RowIndex].Cells["cmmf_limpieza"].Value.ToString();
                        String rma = dgvLimpieza.Rows[e.RowIndex].Cells["rma_limpieza"].Value.ToString();
                            
                        utiles.imprimirEtiquetaArticulo(id, referencia, cmmf, idUsuario, nombrePallet, rma, "");

                        String palabra = "Realizada";

                        if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Style.BackColor == Color.FromArgb(212, 239, 223))
                        {
                            palabra = "Rectificada";

                            MessageBox.Show("Limpieza rectificada correctamente.",
                                       "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            test.insertHistorialArticulosHora(DateTime.Today, nombrePallet.Split('-')[0], idUsuario, 1);
                            lblContadorRealizados_limpieza.Text = (int.Parse(lblContadorRealizados_limpieza.Text.Split('/')[0]) + 1) + "/" + lblContadorRealizados_limpieza.Text.Split('/')[1];
                        }

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUsuario + "', '" + palabra + " la limpieza del artículo con id: " + id + ", CMMF: " + cmmf + " y referencia: " + referencia + " " +
                            "perteneciente al RMA: " + rma + " con conclusión: " + conclusion + " y mandado al pallet: " + nombrePallet + "', " +
                            "'" + DateTime.Now + "', 'Limpieza')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        //Comprobamos si se ha guardado ya el primer artículo, para registrar la hora en caso de no estar todavía
                        query = "SELECT horaPrimerArticulo FROM entradas_personal " +
                        "WHERE idUsuario = '" + idUsuario + "' AND fecha = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            if (mySqlDataReader["horaPrimerArticulo"].ToString() == "")
                            {
                                mySqlDataReader.Close();
                                utiles.marcarEntrada(idUsuario, "Articulo", null);
                            }
                            else
                            {
                                mySqlDataReader.Close();
                            }
                        }
                        else
                        {
                            mySqlDataReader.Close();
                        }

                        foreach (DataGridViewCell cell in dgvLimpieza.Rows[e.RowIndex].Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(212, 239, 223);
                            cell.Style.SelectionBackColor = SystemColors.Highlight;
                            cell.Style.SelectionForeColor = SystemColors.HighlightText;
                        }

                        Boolean finLimpiezasAgrupadas = true;
                        foreach (DataGridViewRow row in dgvLimpieza.Rows)
                        {
                            if (row.Cells["conclusion_limpieza"].Style.BackColor == Color.FromArgb(237, 187, 153))
                            {
                                finLimpiezasAgrupadas = false;
                            }
                        }
                        if (finLimpiezasAgrupadas)
                        {
                            if (lblTiempoRestante_limpieza.Text == ":(")
                            {
                                TimeSpan tiempoExtra = tiempoTardadoTotal - tiempoMedioTotalLimpieza;
                                query = "INSERT INTO referencias_fuera_tiempo (idUsuario, fecha, idProducto, referencia, tiempoMedio, tiempoTardado, tiempoExtra, explicacion) VALUES " +
                                    "('" + idUsuario + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', 'Varios', '" + referenciasAgrupadasLimpieza.Substring(0, referenciasAgrupadasLimpieza.Length - 2) + "', " +
                                    "'" + tiempoMedioTotalLimpieza + "', '" + tiempoTardadoTotal + "', '" + tiempoExtra + "', '')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }

                            timerTiempoRestante.Stop();
                            lineasEnCursoLimpieza = 0;
                            referenciasAgrupadasLimpieza = "";
                            tiempoMedioTotalLimpieza = TimeSpan.Zero;
                            lblTiempoRestante_limpieza.Text = "";
                        }
                    }
                    catch (NullReferenceException)
                    {
                        error = 1; goto fin_dgvLimpieza_cellClick;
                    }
                    finally
                    {
                        if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                    }
                }
                else if (e.ColumnIndex == dgvLimpieza.Columns["conclusion_limpieza"].Index)
                {
                    try
                    {
                        if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() == "B")
                        {
                            dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value = "C";
                        }
                        else if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() == "C")
                        {
                            dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value = "CH3";
                        }
                        else if(dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() == "CH3")
                        {
                            dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value = "IST";
                        }
                        else if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() == "IST")
                        {
                            dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value = "AMZN C";
                        }
                        else if (dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value.ToString() == "AMZN C")
                        {
                            dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value = "AMZN CH";
                        }
                        else
                        {
                            dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value = "B";
                        }
                    }
                    catch (NullReferenceException)
                    {
                        dgvLimpieza.Rows[e.RowIndex].Cells["conclusion_limpieza"].Value = "B";
                    }
                }
            }
            catch (ArgumentOutOfRangeException) { }
            
            fin_dgvLimpieza_cellClick:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha introducido ninguna conclusión.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("Ya se ha realizado la limpieza de este aparato.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("No se ha seleccionado ningún pallet destino de tipo B.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 4:
                    MessageBox.Show("No se ha seleccionado ningún pallet destino de tipo C.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 5:
                    MessageBox.Show("El pallet destino seleccionado se encuentra cerrado.\n\nActualiza los desplegables de pallets por favor.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 6:
                    MessageBox.Show("No se ha encontrado el id del cual se quiere realizar la limpieza en ninguna de las tablas. Por favor, contacte con FTP Computers.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 7:
                    MessageBox.Show("Se ha seleccionado una conclusión incompatible, SEB ha especificado que este CMMF no pueda ir a este destino. \n\nPor favor, cambie de destino.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 8:
                    MessageBox.Show("No se ha seleccionado ningún pallet destino de tipo CH.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 9:
                    MessageBox.Show("No se ha seleccionado ningún pallet destino de tipo IST.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 10:
                    MessageBox.Show("No se ha seleccionado ningún pallet destino de tipo Especial.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void dgvLimpieza_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (dgvLimpieza.Rows[e.RowIndex].Cells["id_limpieza"].Style.BackColor != Color.FromArgb(255, 212, 239, 223))
            {
                if (test.pausaTest(dgvLimpieza.Rows[e.RowIndex].Cells["id_limpieza"].Value.ToString(), 0, "", DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss")))
                {
                    foreach (DataGridViewCell cell in dgvLimpieza.Rows[e.RowIndex].Cells)
                    {
                        cell.Style.BackColor = Color.FromArgb(237, 187, 153);
                        cell.Style.SelectionBackColor = Color.FromArgb(235, 152, 78);
                        cell.Style.SelectionForeColor = Color.Black;
                    }
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String referencia = dgvLimpieza.Rows[e.RowIndex].Cells["referencia_limpieza"].Value.ToString();

                TimeSpan tiempoActual = TimeSpan.Zero;

                try
                {
                    if (lblTiempoRestante_limpieza.Text != "" && lblTiempoRestante_limpieza.Text != ":(")
                    {
                        tiempoActual = TimeSpan.Parse(lblTiempoRestante_limpieza.Text);
                    }
                }
                catch (Exception) { }
                
                TimeSpan tiempoMedio = TimeSpan.Zero;

                String query = "SELECT tiempoMedio FROM tiempos_medios_test WHERE '" + referencia + "' LIKE CONCAT(inicioReferencia, '%') AND proceso = 'Limpieza' ORDER BY LENGTH(inicioReferencia) DESC LIMIT 1";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    tiempoMedio = TimeSpan.Parse(mySqlDataReader["tiempoMedio"].ToString());
                }
                mySqlDataReader.Close();

                lblTiempoRestante_limpieza.Text = (tiempoMedio + tiempoActual).ToString();
                lblTiempoRestanteEnUso = lblTiempoRestante_limpieza;
                timerTiempoRestante.Start();

                //Variable para luego sacar la media que ha tardado en hacer varios artículos
                lineasEnCursoLimpieza++;
                tiempoMedioTotalLimpieza += tiempoMedio;
                referenciasAgrupadasLimpieza += referencia + ", ";

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void pnlAdd_test_Click(object sender, EventArgs e)
        {
            int error = 0;
            String query = "";

            DataGridView dgv = dgvTest;
            String terminacion = "test";
            Label lblNumTests = lblNumTests_test;
            ComboBox cmbRMA = cmbRMA_test;
            String rma = cmbRMA.Text;

            if (tab_test.SelectedTab.Text == "Venta Online")
            {
                dgv = dgvAmznMkp_vo;
                terminacion = "vo";
                lblNumTests = lblNumTests_vo;
                cmbRMA = cmbIdentificadorAmznMkp_vo;
                rma = cmbRMA.Text;

                if (dgvTest.RowCount == 1)
                {
                    error = 3; goto fin_insertar;
                }
            }
            else
            {
                if (btnAgrupar_test.Tag.ToString() == "Agrupar")
                {
                    error = 4; goto fin_insertar;
                }

                if (dgvTest.RowCount == 0)
                {
                    error = 3; goto fin_insertar;
                }

                if (cmbRMA.Text.StartsWith("V") || cmbRMA.Text.StartsWith("ND"))
                {
                    DialogResult confirm;

                    if(dgvTest.SelectedRows.Count == 0)
                    {
                        error = 7; goto fin_insertar;
                    }
                    else if(dgvTest.SelectedRows.Count == 1)
                    {
                        if(dgvTest.SelectedRows[0].Cells["cmmf_test"].Style.BackColor == Color.FromArgb(255, 139, 0))
                        {
                            error = 9; goto fin_insertar;
                        }

                        confirm = MessageBox.Show("Para agregar una referencia, trabajando una hoja de ruta, tienes que seleccionar la línea de la tabla, dónde aparece el RMA, sabiendo esto.\n\n ¿Quieres insertar una referencia, en el RMA seleccionado?",
                            "Confirmar", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                        if(confirm == DialogResult.Yes)
                        {
                            rma = dgvTest.SelectedRows[0].Cells["cmmf_test"].Value.ToString();
                        }
                        else
                        {
                            error = -1; goto fin_insertar;
                        }
                    }
                    else
                    {
                        error = 8; goto fin_insertar;
                    }
                }
            }

            if (dgv.Columns["fechaFabricacion_" + terminacion].ReadOnly == true)
            {
                error = 6; goto fin_insertar;
            }

            int contEliminadas = 0;
            foreach (DataGridViewRow row in dgv.SelectedRows)
            {
                if (row.Cells["cmmf_" + terminacion].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                {
                    contEliminadas++;
                }
            }

            if (contEliminadas >= 1)
            {
                if (contEliminadas != dgv.SelectedRows.Count)
                {
                    error = 2; goto fin_insertar;
                }
                else
                {
                    String campoObservaciones = "observaciones_vo";

                    if(dgv.Name == "dgvTest")
                    {
                        campoObservaciones = "observ_test";
                    }

                    foreach (DataGridViewRow row in dgv.SelectedRows)
                    {
                        try
                        {
                            if (row.Cells[campoObservaciones].Value.ToString().Contains("84"))
                            {
                                error = 5; goto fin_insertar;
                            }
                        }
                        catch (NullReferenceException) { }
                    }

                    DialogResult confirmar = MessageBox.Show("Has seleccionado una o más líneas eliminadas. ¿Deseas deshacer la eliminación?",
                    "Confirmar", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                    if (confirmar == DialogResult.Yes)
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        foreach (DataGridViewRow row in dgv.SelectedRows)
                        {
                            query = "UPDATE lineas_rma SET llegada = '' WHERE idLineas_rma = '" + row.Cells["id_" + terminacion].Value.ToString() + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "UPDATE linea_test_productos SET idPallet = '' WHERE idTest_linea = '" + row.Cells["id_" + terminacion].Value.ToString() + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            int desde = 0, hasta = 4;

                            if (dgv.Name == "dgvAmznMkp_vo")
                            {
                                desde = -1;
                                hasta = 1;
                            }

                            //Pintar de color base la linea eliminada.
                            foreach (DataGridViewCell cell in dgv.Rows[row.Index].Cells)
                            {
                                if (cell.ColumnIndex > desde && cell.ColumnIndex < hasta)
                                {
                                    cell.Style.BackColor = Color.FromArgb(224, 224, 224);
                                    cell.Style.SelectionBackColor = SystemColors.Highlight;
                                }
                                else
                                {
                                    cell.Style.BackColor = Color.White;
                                    cell.Style.SelectionBackColor = SystemColors.Highlight;
                                }

                                if (cell == dgv.Rows[row.Index].Cells["test_" + terminacion])
                                {
                                    cell.Style.BackColor = Color.Red;
                                    cell.Style.SelectionBackColor = Color.Salmon;
                                }
                            }

                            String[] testsRealizados = lblNumTests.Text.ToString().Split('/');
                            int testTotales = int.Parse(testsRealizados[1]) + 1;
                            lblNumTests.Text = testsRealizados[0] + "/" + testTotales;

                            String referencia = "";

                            if (dgv.Name == "dgvTest")
                            {
                                referencia = dgv.Rows[row.Index].Cells["refProducto_test"].Value.ToString();
                            }
                            else
                            {
                                referencia = dgv.Rows[row.Index].Cells["referencia_vo"].Value.ToString();
                            }

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                    "('" + idUsuario + "', 'Deshecha la eliminación de la línea con CMMF: " + row.Cells["cmmf_" + terminacion].Value.ToString() + ", Ref: " +
                                    referencia + " y Id: " + row.Cells["id_" + terminacion].Value.ToString() + " en el RMA: " + rma + "', '" + DateTime.Now + "', 'Test')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            row.Cells["palletDestino_" + terminacion].Value = "";
                        }

                        if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                    }
                }
            }
            else
            {
                if(dgv.SelectedRows.Count > 0 && !cmbRMA.Text.StartsWith("V") && !cmbRMA.Text.StartsWith("ND"))
                {
                    error = 1; goto fin_insertar;
                }
                
                InsertLineaTest insertLineaTest = new InsertLineaTest(dgv, lblNumTests, idUsuario, cmbRMA.Text);
                insertLineaTest.Show();
            }

            fin_insertar:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Solo puedes seleccionar líneas eliminadas para deshacer la eliminación.\n\n Ya no se puede remplazar usando esta opción, " +
                        "por lo que no selecciones líneas sin eliminar.\nSolo puedes agregar mercancía sobrante.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("Para deshacer una eliminación todas las líneas seleccionadas tienen que estar eliminadas.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("No se ha seleccionado ningún RMA.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 4:
                    MessageBox.Show("No se puede realizar esta función con las líneas agrupadas.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 5:
                    MessageBox.Show("No se puede deshacer la eliminación de una línea que se ha remplazado, elimina primero la línea remplazada.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 6:
                    MessageBox.Show("No se pueden agregar líneas debido a que el RMA ya ha sido abonado.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 7:
                    MessageBox.Show("Para agregar una referencia, trabajando una hoja de ruta, tienes que seleccionar la línea de la tabla, dónde aparece el RMA.\n\n Por favor, seleccione la línea con el RMA al cual quieres añadirle la referencia.",
                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 8:
                    MessageBox.Show("Para agregar una referencia, trabajando una hoja de ruta, tienes que seleccionar la línea de la tabla, dónde aparece el RMA, y has seleccionado más de una línea.\n\n Por favor, seleccione solo la línea que contiene el RMA al cual quieres añadirle la referencia.",
                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 9:
                    MessageBox.Show("Estás intentado agregar a un RMA vacío una referencia.\nPor favor, como especificado en la propia línea que acabas de seleccionar, trata este RMA en una hoja en blanco fuera de la hoja de ruta.\n\nPara mayor información póngase en contacto con oficina.",
                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void pnlDelete_test_Click(object sender, EventArgs e)
        {
            int error = 0;

            if (dgvTest.Columns["fechaFabricacion_test"].ReadOnly == true)
            {
                error = 3; goto finDeleteTest;
            }

            if(btnAgrupar_test.Tag.ToString() == "Agrupar")
            {
                error = 1; goto finDeleteTest;
            }
            else
            {
                foreach (DataGridViewRow row in dgvTest.SelectedRows)
                {
                    if(row.Cells["cmmf_test"].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                    {
                        error = 2; goto finDeleteTest;
                    }
                }

                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvTest, cmbRMA_test, "", lblNumTests_test, idUsuario, int.Parse(cmbFechaEntrega_test.Text.Split(' ')[2]));
                especificacionFamilia.Show();                
            }  
            
            finDeleteTest:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se puede realizar esta función con las líneas agrupadas.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 2:
                    MessageBox.Show("Has seleccionado una línea eliminada, para deshacer la eliminación usa el botón de añadir verde.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 3:
                    MessageBox.Show("No se pueden eliminar / remplazar líneas debido a que el RMA se encuentra abonado.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void btnConfirmar_testIris_Click(object sender, EventArgs e)
        {
            DataGridView dgv = null;
            String terminacion = "";
            String campoReferencia = "";
            String id = "", idProductoAux = "";
            String query = "";
            int error = 0;
            ComboBox cmbRMA = null;
            ComboBox cmbFechaEntrega = cmbFechaEntrega_test;

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            if(tab_test.SelectedTab.Name == "tbpVentaOnline_test")
            {
                cmbFechaEntrega = cmbFechaEntrada_vo;
            }

            //Cuando se trate de Test normal
            if (tab_test.SelectedTab.Name == "tbpTest_test" && !cmbRMA_test.Text.Contains("HB-"))
            {
                dgv = dgvTest;
                terminacion = "test";
                campoReferencia = "refProducto_test";
                id = dgv.Rows[indexCellTest].Cells["id_" + terminacion].Value.ToString();
                cmbRMA = cmbRMA_test;
            }
            else if (tab_test.SelectedTab.Name == "tbpRoturas_test" || tab_test.SelectedTab.Name == "tbpDtc_test")
            {
                error = -2; goto finConfirmarGeneral;
            }
            else
            {
                //Cuando se trate de una hoja en blanco de test
                if(tab_test.SelectedTab.Name == "tbpTest_test")
                {
                    dgv = dgvTest;
                    terminacion = "test";
                    campoReferencia = "refProducto_test";
                    cmbRMA = cmbRMA_test;

                    query = "SELECT rma FROM cabeceras_rma WHERE rma = '" + cmbRMA_test.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (!mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Close();

                        String today = DateTime.Today.ToString("yyyy-MM-dd");

                        String fechaEntrega = "";

                        if (cmbFechaEntrega_test.Text != "")
                        {
                            fechaEntrega = cmbFechaEntrega_test.Text.Split('/')[2].Substring(0, 4) + "-" + cmbFechaEntrega_test.Text.Split('/')[1] + "-" + cmbFechaEntrega_test.Text.Split('/')[0];
                        }

                        //Antes sacabamos el id del cliente que cogíamos del RMA que se había usado como plantilla, nos comentas que esto no es necesario.
                        //por lo que dejaremos el id del cliente como 0.
                        /*
                        String queryCliente = "'0'";
                        if (tbProveedor_test.Text != "")
                        {
                            queryCliente = "(SELECT idCliente FROM `clientes` WHERE nombre = '" + tbProveedor_test.Text + "' LIMIT 1)";
                        }
                        */

                        query = "INSERT INTO cabeceras_rma (numPedido, rma, nDevolucion, idCliente, estado, estadoBulto, creadoEl, fechaEntrega, " +
                            "udTotalesPedido, udTotalesAnuladas, udTotalesAlbaran, civt, moPed, numAlbaran, observaciones, fechaAbono, fechaTest, numEntradas) " +
                            "VALUES ('" + cmbRMA_test.Text + "', '" + cmbRMA_test.Text + "', '0', '0', 'En almacen', 'Perfecto', '" + today + "', '" + fechaEntrega + "', " +
                            "'0', '0', '0', '', '', '', '', '', '', '1')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                        
                        int proveedor = 1;

                        if (tbNumCamion_test.Text.Contains("Simoes"))
                        {
                            proveedor = 2;
                        }
                        else if (tbNumCamion_test.Text.Contains("Roturas"))
                        {
                            proveedor = 3;
                        }
                        else if(tbNumCamion_test.Text.Contains("Varios"))
                        {
                            proveedor = 4;
                        }

                        String queryIdCamion = "'0'";
                        if(tbNumCamion_test.Text != "")
                        {
                            queryIdCamion = "(SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + tbNumCamion_test.Text.Split('.')[0] + "' " +
                                "AND idTransporte = '" + proveedor + "' AND fechaEntrega LIKE '%" + DateTime.Now.ToString("yyyy") + "%')";
                        }

                        query = "INSERT INTO linea_camion (idCamion, rma, numBultos) VALUES " +
                            "(" + queryIdCamion + ", '" + cmbRMA_test.Text + "', '1') ";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                        
                       query = "INSERT INTO pallet_lote (rma, idPallet, numero_pallet, bultos, Test, agencia) VALUES ('" + cmbRMA_test.Text + "'" +
                            ", '" + idPalletGlobal + "', '-', '-', '0', 'No')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                    mySqlDataReader.Close();
                }
                //Cuando se trate de venta online
                else
                {
                    dgv = dgvAmznMkp_vo;
                    terminacion = "vo";
                    campoReferencia = "referencia_vo";
                    cmbRMA = cmbIdentificadorAmznMkp_vo;

                    if(idProducto == "noTiene")
                    {
                        idProductoAux = idUsuario + "." + indexCellTest;
                    }
                }
                
                query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    String idLineas_rma = mySqlDataReader["idLineas_rma"].ToString();
                    id = utiles.calculaUltimoDigitoCodigo(idLineas_rma);
                }
                mySqlDataReader.Close();
            }

            String tiempoTardadoString = calculaTiempoTardado(dgv);
            tiempoTardadoString.Substring(0, 8);

            String referencia = tbReferencia_TestIris.Text;
            String comienzoReferencia = referencia.Substring(0, 2); 

            int insertCorrecto = 0;
            
            if (cmbPallet_testIris.Text != "")
            {
                query = "SELECT cerrado FROM pallets WHERE nombrePallet = '" + cmbPallet_testIris.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();
                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    if (mySqlDataReader["cerrado"].ToString() == "True")
                    {
                        error = 1; goto finConfirmarTestIris;
                    }
                }
                mySqlDataReader.Close();

                String conclusionFinal = "";
                //Comprobamos que en caso de que se haya seleccionado un pallet especial obligue a poner su conclusión final.
                if (cmbPallet_testIris.Text.Contains("Especial"))
                {
                    if (cmbConclusionFinal_testIris.Text == "")
                    {
                        error = 2; goto finConfirmarTestIris;
                    }
                    else
                    {
                        conclusionFinal = cmbConclusionFinal_testIris.Text;
                    }
                }

                if (tbCodIris_testIris.Text != "")
                {
                if (tbCodIris_testIris.Text.Substring(0, 1) == " ")
                    {
                        tbCodIris_testIris.Text = tbCodIris_testIris.Text.Substring(1, tbCodIris_testIris.Text.Length - 1);
                    }
                }

                int agrupar = 0;
                if (btnAgrupar_test.Tag.ToString() == "Agrupar")
                {
                    agrupar = 1;
                }

                String[] infoPallet = cmbPallet_testIris.Text.Split('-');

                String destinoAnterior = "";
                if (rehacer == 1)
                {
                    destinoAnterior = dgvTest.Rows[ePrincipal.RowIndex].Cells["palletDestino_test"].Value.ToString().Split('-')[0];
                }

                if (infoPallet[0] != "Re" && infoPallet[0] != "CH" && infoPallet[0] != "PBT"
                    && infoPallet[0] != "Especial"  && infoPallet[0] != "C" && infoPallet[0] != "IST")
                {
                    insertCorrecto = test.insertTestIris(idProducto, tbCMMF_testIris, tbFamilia_testIris, cmbPallet_testIris, tbReferencia_TestIris, "", tiempoTardadoString.Substring(0, 8), dgv, ePrincipal, conclusionFinal, agrupar, cmbRMA, int.Parse(cmbFechaEntrega.Text.Split(' ')[2]), idProductoAux);
                }
                else if (infoPallet[0] == "Especial" && conclusionFinal != "Re" && conclusionFinal != "CH" && conclusionFinal != "PBT" && conclusionFinal != "C")
                {
                    insertCorrecto = test.insertTestIris(idProducto, tbCMMF_testIris, tbFamilia_testIris, cmbPallet_testIris, tbReferencia_TestIris, "", tiempoTardadoString.Substring(0, 8), dgv, ePrincipal, conclusionFinal, agrupar, cmbRMA, int.Parse(cmbFechaEntrega.Text.Split(' ')[2]), idProductoAux);
                }
                else if (tbFamilia_testIris.Text == "53")
                {
                    if (tbCodIris_testIris.Text != "")
                    { 
                        insertCorrecto = test.insertTestIris(idProducto, tbCMMF_testIris, tbFamilia_testIris, cmbPallet_testIris, tbReferencia_TestIris, tbCodIris_testIris.Text, tiempoTardadoString.Substring(0, 8), dgv, ePrincipal, conclusionFinal, agrupar, cmbRMA, int.Parse(cmbFechaEntrega.Text.Split(' ')[2]), idProductoAux);
                    }
                    else
                    {
                        insertCorrecto = test.insertTestIris(idProducto, tbCMMF_testIris, tbFamilia_testIris, cmbPallet_testIris, tbReferencia_TestIris, "", tiempoTardadoString.Substring(0, 8), dgv, ePrincipal, conclusionFinal, agrupar, cmbRMA, int.Parse(cmbFechaEntrega.Text.Split(' ')[2]), idProductoAux);
                    }
                }
                else if(tbCodIris_testIris.Text != "")
                {
                    insertCorrecto = test.insertTestIris(idProducto, tbCMMF_testIris, tbFamilia_testIris, cmbPallet_testIris, tbReferencia_TestIris, tbCodIris_testIris.Text, tiempoTardadoString.Substring(0, 8), dgv, ePrincipal, conclusionFinal, agrupar, cmbRMA, int.Parse(cmbFechaEntrega.Text.Split(' ')[2]), idProductoAux); 
                }
                else
                {
                    MessageBox.Show("Es necesario introducir un código iris para terminar el test.",
                                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }

                if (insertCorrecto != 0)
                {
                    timerTiempoRestante.Stop();

                    //Si se ha pasado del tiempo medio guardamos la incidencia
                    if(lblTiempo_medio.Text == ":(")
                    {
                        TimeSpan tiempoMedio = TimeSpan.Zero;

                        query = "SELECT tiempoMedio FROM tiempos_medios_test WHERE '" + tbReferencia_TestIris.Text + "' LIKE CONCAT(inicioReferencia, '%') ORDER BY LENGTH(inicioReferencia) DESC LIMIT 1";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            tiempoMedio = TimeSpan.Parse(mySqlDataReader["tiempoMedio"].ToString());
                        }
                        mySqlDataReader.Close();

                        TimeSpan tiempoExtra = TimeSpan.Parse(tiempoTardadoString.Substring(0, 8)) - tiempoMedio;

                        query = "INSERT INTO referencias_fuera_tiempo (idUsuario, fecha, idProducto, referencia, tiempoMedio, tiempoTardado, tiempoExtra, explicacion) VALUES " +
                            "('" + idUsuario + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '" + idProducto + "', '" + tbReferencia_TestIris.Text + "', " +
                            "'" + tiempoMedio + "', '" + tiempoTardadoString.Substring(0, 8) + "', '" + tiempoExtra + "', '')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }

                    MessageBox.Show("Test concluido con éxito.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    if (insertCorrecto == 2)
                    {
                        MessageBox.Show("Se ha confirmado el último RMA de la hoja de ruta actual.\n\nPor favor, acúerdate de confirmar para dejar cerrada la hoja de ruta.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    }

                    if (dgv.Rows[indexCellTest].Cells["test_" + terminacion].Style.BackColor != Color.FromArgb(255, 40, 180, 99))
                    {
                        String[] tokens = lblNumTests_test.Text.Split('/');
                        int testRealizados = int.Parse(tokens[0]);
                        testRealizados += 1;
                        lblNumTests_test.Text = testRealizados + "/" + tokens[1];
                    }
                    
                    if(destinoAnterior != "")
                    {
                        test.rectificaProduccion(destinoAnterior, dgvTest, idUsuario);
                    }

                    pnlTestIris.Visible = false;
                    tab_test.Visible = true;
                    dgv.Rows[indexCellTest].Cells["test_" + terminacion].Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                    dgv.Rows[indexCellTest].Cells["test_" + terminacion].Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);

                    //Comprueba si el producto hecho es insertado o no para establecer sus colores de fondo y seleccionados.
                    query = "SELECT lineas_rma.llegada " +
                        "FROM lineas_rma " +
                        "WHERE lineas_rma.idLineas_rma = '" + idProducto + "' ";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();
                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        if(mySqlDataReader["llegada"].ToString() == "Insertada")
                        {
                            foreach (DataGridViewCell cell in dgv.Rows[indexCellTest].Cells)
                            {
                                //Pone de fondo morado
                                if (cell != dgv.Rows[indexCellTest].Cells["test_" + terminacion])
                                {
                                    cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                                    cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                                }
                            }
                        }
                        else
                        {
                            foreach (DataGridViewCell cell in dgv.Rows[indexCellTest].Cells)
                            {
                                //Restablece los colores por defecto
                                if (cell != dgv.Rows[indexCellTest].Cells["test_" + terminacion])
                                {
                                    if (cell == dgv.Rows[indexCellTest].Cells["id_" + terminacion] || cell == dgv.Rows[indexCellTest].Cells[campoReferencia] ||
                                    cell == dgv.Rows[indexCellTest].Cells["cmmf_" + terminacion])
                                    {
                                        //cell.Style.BackColor = Color.FromArgb(255, 255, 255, 255);
                                        cell.Style.BackColor = Color.FromArgb(255, 213, 219, 219);
                                    }
                                    else
                                    {
                                        cell.Style.BackColor = Color.White;
                                    }
                                    cell.Style.SelectionBackColor = System.Drawing.SystemColors.Highlight;
                                    cell.Style.SelectionForeColor = Color.White;
                                }
                            }
                        }
                    }
                    else if(idProducto == "noTiene")
                    {
                        foreach (DataGridViewCell cell in dgv.Rows[indexCellTest].Cells)
                        {
                            //Restablece los colores por defecto
                            if (cell != dgv.Rows[indexCellTest].Cells["test_" + terminacion])
                            {
                                if (cell == dgv.Rows[indexCellTest].Cells["id_" + terminacion] || cell == dgv.Rows[indexCellTest].Cells[campoReferencia] ||
                                cell == dgv.Rows[indexCellTest].Cells["cmmf_" + terminacion])
                                {
                                    //cell.Style.BackColor = Color.FromArgb(255, 255, 255, 255);
                                    cell.Style.BackColor = Color.FromArgb(255, 213, 219, 219);
                                }
                                else
                                {
                                    cell.Style.BackColor = Color.White;
                                }
                                cell.Style.SelectionBackColor = System.Drawing.SystemColors.Highlight;
                                cell.Style.SelectionForeColor = Color.White;
                            }
                        }
                    }
                    mySqlDataReader.Close();

                    DateTime ahora = DateTime.Now;

                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                        "VALUES('" + idUsuario + "', 'Test realizado en " + tiempoTardadoString + " del producto con Id: " + id + " en el RMA: " + cmbRMA.Text + " " +
                        "y mandado al pallet: " + cmbPallet_testIris.Text + " con código IRIS: " + tbCodIris_testIris.Text + "', '" + ahora + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }

                finConfirmarTestIris:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("El pallet seleccionado ha sido cerrado recientemente por otra persona, por favor, seleccione otro..",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        test.cargaComboBoxTestIris(cmbPallet_testIris, "", tbCMMF_testIris.Text);
                        break;
                    case 2:
                        MessageBox.Show("Se debe de especificar la conclusión.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            else
            {
                MessageBox.Show("Es necesario especificar el pallet destino.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finConfirmarGeneral:
            if(error == -2)
            {
                Boolean agrupado = false;
                String idRoturas = "";
                int respuesta = 0;

                if (tab_test.SelectedTab.Name == "tbpRoturas_test")
                {
                    if (btnAgrupar_roturas.Tag.ToString() == "Agrupar")
                    {
                        agrupado = true;
                    }

                    idRoturas = dgvRoturas.Rows[ePrincipal.RowIndex].Cells["id_roturas"].Value.ToString();
                    respuesta = test.realizaTestRoturas(idRoturas, dgvRoturas, ePrincipal, cmbPallet_testIris.Text, idUsuario, tbCodIris_testIris.Text, cmbConclusionFinal_testIris.Text, agrupado, cmbIdentificador_roturas.Text, cmbPallet_roturas.Text);
                }
                else
                {
                    if (btnAgrupar_dtc.Tag.ToString() == "Agrupar")
                    {
                        agrupado = true;
                    }

                    idRoturas = dgvDtc.Rows[ePrincipal.RowIndex].Cells["id_dtc"].Value.ToString();
                    respuesta = test.realizaTestRoturas(idRoturas, dgvDtc, ePrincipal, cmbPallet_testIris.Text, idUsuario, tbCodIris_testIris.Text, cmbConclusionFinal_testIris.Text, agrupado, cmbIdentificador_dtc.Text, cmbPallet_dtc.Text);
                }
               
                if(respuesta == 1)
                {
                    pnlTestIris.Visible = false;
                    tab_test.Visible = true;
                }
            }
            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        private String calculaTiempoTardado(DataGridView dgv)
        {
            //Recoge la fecha y hora de cuando termina de hacer el test
            fin = DateTime.Now;

            TimeSpan tiempoTardado;

            String campo = "test_test";

            if(dgv.Name == "dgvAmznMkp_vo")
            {
                campo = "test_vo";
            }

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT tiempoInicio FROM tiempo_test_aux WHERE idArticulo = '" + idProducto + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            DateTime tiempoInicio = DateTime.Now;
            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                tiempoInicio = DateTime.Parse(mySqlDataReader["tiempoInicio"].ToString());

                tiempoTardado = fin - tiempoInicio;
            }
            else
            {
                tiempoTardado = fin - inicio;
            }
            mySqlDataReader.Close();
            
            String tiempoTardadoString = tiempoTardado.ToString();
            tiempoTardadoString = tiempoTardadoString.Substring(0, 8);

            return tiempoTardadoString;
        }

        //Crea el camion a devolver con todos los valores introducidos.
        private void btnConfirmar_CamionDev_Click(object sender, EventArgs e)
        {
            try
            {
                int error = 0, idCamion = 0;
                DateTime ahora = DateTime.Now;

                //Se comprueba que se han rellenado los campos para la cabecera.
                if (cmbTransporte_camionDev.Text == "Empresa transportadora")
                {
                    error = 1; goto fin_insert;
                } 
                else if (dgvCamionDev.RowCount == 0)
                {
                    error = 3; goto fin_insert;
                }

                int nCamion = int.Parse(tbNCamion_camionDev.Text);
                String fecha = dtpFechaEnvia_camionDev.Text;
                String transporte = cmbTransporte_camionDev.Text;

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                int bultosTotales = 0;
                String query = "";

                //Insercion en la cabecera de camion.
                
                query = "INSERT INTO cabecera_camion (nCamion, fechaEntrega, idTransporte, bultosTotales, validado, tipoCamion)" +
                       " VALUES (' " + nCamion + "', '" + fecha + "', " +
                       "(SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + transporte + "'), " + bultosTotales + ", 1, 'Devolucion')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                String idPallet = "";

                query = "SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + nCamion + "' " +
                    "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + transporte + "') " +
                    "AND fechaEntrega = '" + fecha + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                }
                mySqlDataReader.Close();

               

                for (int i = 0; i < dgvCamionDev.RowCount; i++)
                {
                    DataGridViewRow row = dgvCamionDev.Rows[i];

                    //Try catch que captura la excepcion lanzada al comprobar que el checkbox es false
                    try
                    {
                        if (row.Cells["seleccionar_camionDev"].Value.ToString() == "True")
                        {
                            String nombrePallet_camionDev = row.Cells["nombrePallet_camionDev"].Value.ToString();

                            query = "SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePallet_camionDev + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                idPallet = mySqlDataReader["idPallet"].ToString();
                            }
                            mySqlDataReader.Close();

                            bultosTotales++;


                            query = "SELECT idPallet FROM camion_pallet WHERE idPallet = '" + idPallet + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Close();
                                query = "UPDATE camion_pallet SET idCamion = '" + idCamion + "' WHERE idPallet = '" + idPallet + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                            else
                            {
                                mySqlDataReader.Close();
                                query = "INSERT INTO camion_pallet (idCamion, idPallet) VALUES ('" + idCamion + "', '" + idPallet + "')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }

                            query = "UPDATE pallets SET cerrado = 2,  localizacion = 'Fuera de Monal' WHERE idPallet = '" + idPallet + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                            "VALUES('" + idUsuario + "', 'Añadido el pallet " + nombrePallet_camionDev + " al camión de devolución con id: " + idCamion + "', '" + ahora + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                    }
                    catch (NullReferenceException) { }
                }

                MySqlCommand mySqlCommand2 = new MySqlCommand();

                query = "SELECT camion_pallet.idPallet, pallets.nombrePallet FROM camion_pallet INNER JOIN pallets ON pallets.idPallet = camion_pallet.idPallet WHERE idCamion = '0'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        query = "UPDATE camion_pallet SET idCamion = '" + idCamion + "' WHERE idPallet = '" + mySqlDataReader["idPallet"].ToString() + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        query = "UPDATE pallets SET cerrado = 2,  localizacion = 'Fuera de Monal' WHERE idPallet = '" + mySqlDataReader["idPallet"].ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                            "VALUES('" + idUsuario + "', 'Añadido el pallet " + mySqlDataReader["nombrePallet"].ToString() + " al camión de devolución con id: " + idCamion + "', '" + ahora + "')";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();
                    }
                }
                mySqlDataReader.Close();

                if (bultosTotales > 0)
                {
                    query = "UPDATE cabecera_camion SET bultosTotales = '" + bultosTotales + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }

            fin_insert:
                if (error > 0)
                {
                    switch (error)
                    {
                        case 1:
                            MessageBox.Show("Es necesario introducir todos los datos para insertarlos correctamente.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;
                        case 3:
                            MessageBox.Show("No se puede crear un camión vacío.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;
                    }
                }
                else
                {
                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                            "VALUES('" + idUsuario + "', 'Creación del camión de devolución con id: " + idCamion + "', '" + ahora + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    MessageBox.Show("Datos insertados correctamente.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    insert.cargaInfoGeneralCamionDevolver(cmbTransporte_camionDev, tbNCamion_camionDev, cmbTipoPallet_camionDev);
                    insert.rellenarCamionDevolver(dgvCamionDev, "");

                    GeneraPDF generaPDF = new GeneraPDF();
                    generaPDF.generaPDFContenidoCamion(idCamion, idUsuario);
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al insertar los datos. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }

        //Función que se encarga de que al hacer doble click en la celda familias aparezca la ventana emergente con todas las familias

        //Función comentada debido a que no quieren que se pueda cambiar de familia.

        /*private void dgvTest_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            //Comprobamos que no ha seleccionado las columnas de la izquierda fuera del dgv
            if(e.ColumnIndex != -1)
            {
                if (dgvTest.Columns[e.ColumnIndex].Name == "familia_test")
                {
                    utiles.visualizar_familias(dgvTest, e);
                }
            }      
        }*/

        private void btnCancelar_testIris_Click(object sender, EventArgs e)
        {
            pnlTestIris.Visible = false;
            tab_test.Visible = true;

            timerTiempoRestante.Stop();
        }

        //Recoge todos los datos de dgv de test y hacemos el update de las lineas de test.
        private void btnConfirmar_test_Click(object sender, EventArgs e)
        {
            try
            {
                int error = 0;
                String conclusion = "";

                if(btnAgrupar_test.Tag.ToString() == "Agrupar")
                {
                    error = 4; goto finConfirmarTest;
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if (dgvTest.RowCount == 0)
                {
                    error = 3; goto finConfirmarTest;
                }

                if(cmbFechaEntrega_test.Text == "")
                {
                    error = 6; goto finConfirmarTest;
                }

                //Si la columna de fecha fabricacion está puesta en read only significa que el rma ya está abonado, por lo
                //que no dejamos confirmar.
                if (dgvTest.Columns["fechaFabricacion_test"].ReadOnly == true)
                {
                    error = 5; goto finConfirmarTest;
                }

                //De normal el rango será toda el dgv.
                int rangoFor = dgvTest.RowCount;

                //Sin embargo si está haciendo un test en blanco tendrá la opción de escribir líneas habilitado, por lo que siempre habrá una 
                //línea vacía que no hay que contar, así que reduczco el valor en 1.
                if (pnlHojaEnBlanco_test.BackColor == Color.LightCoral)
                {
                    rangoFor--;
                }

                if (cmbRMA_test.Text.StartsWith("V") || cmbRMA_test.Text.StartsWith("ND"))
                {
                    for (int i = 0; i < rangoFor; i++)
                    {
                        DataGridViewRow row = dgvTest.Rows[i];

                        try
                        {
                            if(row.Cells["id_test"].Value.ToString() != "") 
                            {
                                if (row.Cells["fechaCompra_test"].Style.BackColor != Color.FromArgb(255, 245, 183, 177))
                                {
                                    if (row.Cells["conclusion_test"].Value.ToString() != "")
                                    {
                                        String cmmf = row.Cells["cmmf_test"].Value.ToString();
                                        String referencia = row.Cells["refProducto_test"].Value.ToString();

                                        try
                                        {
                                            conclusion = row.Cells["conclusion_test"].Value.ToString();

                                            if (conclusion == "")
                                            {
                                                error = 2; goto finConfirmarTest;
                                            }
                                        }
                                        catch (NullReferenceException)
                                        {
                                            error = 2; goto finConfirmarTest;
                                        }
                                    }
                                }
                            }
                        }
                        catch (NullReferenceException) { }
                    }
                }
                else
                {
                    for (int i = 0; i < rangoFor; i++)
                    {
                        DataGridViewRow row = dgvTest.Rows[i];

                        try
                        {
                            if (row.Cells["fechaCompra_test"].Style.BackColor != Color.FromArgb(255, 245, 183, 177))
                            {
                                if (row.Cells["conclusion_test"].Value.ToString() != "")
                                {
                                    String cmmf = row.Cells["cmmf_test"].Value.ToString();
                                    String referencia = row.Cells["refProducto_test"].Value.ToString();

                                    try
                                    {
                                        conclusion = row.Cells["conclusion_test"].Value.ToString();

                                        if (conclusion == "")
                                        {
                                            error = 2; goto finConfirmarTest;
                                        }
                                    }
                                    catch (NullReferenceException)
                                    {
                                        error = 2; goto finConfirmarTest;
                                    }
                                }
                            }
                        }
                        catch (Exception)
                        {
                            error = 1; goto finConfirmarTest;
                        }
                    }
                }

                if (tbProveedor_test.Text.Contains("ECI"))
                {
                    EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbRMA_test.Text, lblRespuesta_insertarRMAs, tbDescripcion_test.Text, cmbFechaEntrega_test.Text, idUsuario);
                    especificacionFamilia.ShowDialog();

                    if(lblRespuesta_insertarRMAs.Text != "1")
                    {
                        error = -1;  goto finConfirmarTest;
                    }
                }

                int totalLineas = dgvTest.RowCount;

                //Si tiene la opción de hoja en blanco habilitada habrá siempre una fila extra debido a que está la opción de agregar
                //líneas habilitada en el dgv, así que le restaremos uno
                if (pnlHojaEnBlanco_test.BackColor == Color.LightCoral)
                {
                    totalLineas--;
                }

                String observacion = "";
                String fechaFabricacion = "";
                String fechaCompra = "";
                String garantia = "";

                for (int i = 0; i < totalLineas; i++)
                {
                    DataGridViewRow row = dgvTest.Rows[i];
                    conclusion = "";
                    String id = "";

                    try
                    {
                        //En los casos que esté realizando una hoja de ruta, no todas las filas tendrán id, por que algunas están vacías para dejar separación o otras contienen el RMA, 
                        //por lo que al recoger el dato, si salta la excepción significa que no se trata de una fila a modificar.
                        id = row.Cells["id_test"].Value.ToString();

                            //Si el color del fondo es distinto del rojo asignado a cancelación
                        if (row.Cells["fechaCompra_test"].Style.BackColor != Color.FromArgb(255, 245, 183, 177))
                        {
                            fechaCompra = row.Cells["fechaCompra_test"].Value.ToString();
                            conclusion = row.Cells["conclusion_test"].Value.ToString();

                            try
                            {
                                fechaFabricacion = row.Cells["fechaFabricacion_test"].Value.ToString();
                                garantia = row.Cells["garantia_test"].Value.ToString();
                            }
                            catch (NullReferenceException)
                            {
                                fechaFabricacion = "";
                                garantia = "";
                            }
                        }

                        try
                        {
                            observacion = row.Cells["observ_test"].Value.ToString();
                        }
                        catch (Exception)
                        {
                            observacion = "";
                        }

                        String cmmf = "";
                        String referencia = "";

                        try
                        {
                            cmmf = row.Cells["cmmf_test"].Value.ToString();
                            referencia = row.Cells["refProducto_test"].Value.ToString();
                        }
                        catch (NullReferenceException) { }

                        String query = "UPDATE linea_test_productos SET fechaCompra = '" + fechaCompra + "', fechaFabricacion = '" + fechaFabricacion + "', garantia = '" + garantia
                            + "', conclusion = '" + conclusion + "', observaciones = '" + observacion + "' WHERE idTest_linea = '" + id + "'";

                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                    catch (NullReferenceException) { }
                }

            finConfirmarTest:
                    switch(error)
                    {
                    case 0:
                        String rma = cmbRMA_test.Text;
                        String fechaTest = DateTime.Today.ToString("dd/MM/yyyy"), query = "";

                        if (rma.StartsWith("V") || rma.StartsWith("ND")) { }
                        else
                        {
                            if(cmbFechaEntrega_test.SelectedIndex == 0)
                            {
                                query = "UPDATE pallet_lote SET Test = 1 WHERE rma = '" + rma + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                fechaTest = DateTime.Today.ToString("dd/MM/yyyy");
                                query = "UPDATE cabeceras_rma SET fechaTest = '" + fechaTest + "', estado = 'Cerrado' WHERE rma = '" + rma + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                MessageBox.Show("RMA confirmado con éxito.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                    "('" + idUsuario + "', 'Confirmado el RMA: " + rma + "', " +
                                    "'" + DateTime.Now + "', 'Test')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                            else
                            {
                                query = "UPDATE cabeceras_rma SET estado = 'Cerrado' WHERE rma = '" + rma + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "UPDATE entradas SET fechaTest = '" + DateTime.Now.ToString("yyyy-MM-dd") + "' " +
                                    "WHERE rma = '" + rma + "' AND numEntrada = '" + (cmbFechaEntrega_test.SelectedIndex + 1) + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                MessageBox.Show((cmbFechaEntrega_test.SelectedIndex + 1) + "º entrada del RMA confirmada con éxito.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                    "('" + idUsuario + "', 'Confirmada la entrada número " + (cmbFechaEntrega_test.SelectedIndex + 1) + " del RMA: " + rma + "', " +
                                    "'" + DateTime.Now + "', 'Test')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                        }

                        test.cargaComboBoxTest(cmbRMA_test);
                        dgvTest.Rows.Clear();
                        tbProveedor_test.Text = "";
                        cmbFechaEntrega_test.Items.Clear();
                        lblNumTests_test.Text = "0/0";
                        cmbRMA_test.Text = "";
                        tbObservaciones_test.Text = "";
                        tbNumCamion_test.Text = "";
                        tbDescripcion_test.Text = "";
                        tbMoPed_test.Text = "";

                        if (pnlHojaEnBlanco_test.BackColor == Color.LightCoral)
                        {
                            dgvTest.AllowUserToAddRows = false;
                            pnlHojaEnBlanco_test.BackColor = Color.Gainsboro;
                            cmbRMA_test.Enabled = true;
                            btnCargarRMA_test.Enabled = true;
                            btnSearchRMAs_testIris.Enabled = true;
                            tbNDevolucion_test.Enabled = true;
                            btnBuscarNDevolucion_test.Enabled = true;
                            btnAgrupar_test.Enabled = true;
                        }

                        break;

                    case 1:
                        MessageBox.Show("Es necesario introducir todos los campos en todos los registros.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;

                    case 2:
                        MessageBox.Show("Es necesario realizar el test de todos los productos.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;

                    case 3:
                        MessageBox.Show("Debe de seleccionar un RMA.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;

                    case 4:
                        MessageBox.Show("Para confirmar el test es necesario desagrupar las líneas.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        break;

                    case 5:
                        MessageBox.Show("Este RMA ya ha sido abonado, por lo que no se puede volver a confirmar.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 6:
                        MessageBox.Show("Antes de confirmar el RMA, por favor, seleccione la entrada que deseas confirmar.\n\nAsegúrate de seleccionar la entrada correcta.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        break;
                }

            }
            catch (Exception)
            {
                MessageBox.Show("Algo ha ocurrido de forma inesperada, contacte con FTP Computers.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }              
            }
            
        }

        private void btnAccionDerecha_testIris_Click(object sender, EventArgs e)
        {
            int familia = int.Parse(tbFamilia_testIris.Text);
            String textoIris = lblPregunta_testIris.Text;
            int numPregunta = test.recogePreguntaActual(familia, textoIris)+1;
            test.cargaPreguntaTest(lblPregunta_testIris, familia, numPregunta, btnAccionDerecha_testIris, btnAccionIzquierda_testIris, btnFinalizarTest_testIris, idUsuario, cmbRMA_test.Text);
        }

        private void pnlBackArrow_testIris_Click(object sender, EventArgs e)
        {
            int familia = int.Parse(tbFamilia_testIris.Text);
            String textoIris = lblPregunta_testIris.Text;
            int numPregunta = test.recogePreguntaActual(familia, textoIris);

            if(btnFinalizarTest_testIris.Visible == true)
            {              
                if (cmbOpciones_testIris.Visible == false)
                {
                    numPregunta -= 1;
                }

                cmbOpciones_testIris.Visible = false;
                lblPregunta_testIris.Visible = true;
                btnFinalizarTest_testIris.Visible = false;
                btnAccionDerecha_testIris.Visible = true;
                btnAccionIzquierda_testIris.Visible = true;
            }
            else
            {
                numPregunta -= 1;
            }

            test.cargaPreguntaTest(lblPregunta_testIris, familia, numPregunta, btnAccionDerecha_testIris, btnAccionIzquierda_testIris, btnFinalizarTest_testIris, idUsuario, cmbRMA_test.Text);
        }

        private void btnAccionIzquierda_testIris_Click(object sender, EventArgs e)
        {
            DataGridView dgv = null;
            ComboBox cmbRMA = null;

            if (tab_test.SelectedTab.Name == "tbpTest_test")
            {
                dgv = dgvTest;
                cmbRMA = cmbRMA_test;
            }
            else
            {
                dgv = dgvAmznMkp_vo;
                cmbRMA = cmbIdentificadorAmznMkp_vo;
            }

            String tiempoTardadoString = calculaTiempoTardado(dgv);
            tiempoTardadoString = tiempoTardadoString.Substring(0, 8);

            cmbOpciones_testIris.Items.Clear();

            int familia = int.Parse(tbFamilia_testIris.Text);
            String textoIris = lblPregunta_testIris.Text;
            String id = dgvTest.Rows[indexCellTest].Cells["id_test"].Value.ToString();
            int numPregunta = test.recogePreguntaActual(familia, textoIris);
            int testFinalizado = test.compruebaBotonIzquierda(idProducto, familia, numPregunta, cmbOpciones_testIris, lblPregunta_testIris, btnAccionDerecha_testIris, btnAccionIzquierda_testIris, btnFinalizarTest_testIris, tbCMMF_testIris, tbReferencia_TestIris, tbFamilia_testIris, cmbPallet_testIris, tiempoTardadoString, idUsuario, id, dgv, cmbConclusionFinal_testIris, cmbRMA);

            if(testFinalizado == 1)
            {
                pnlTestIris.Visible = false;
                tab_test.Visible = true;
                dgvTest.Rows[indexCellTest].Cells["test_test"].Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                dgvTest.Rows[indexCellTest].Cells["test_test"].Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);

                String[] tokens = lblNumTests_test.Text.Split('/');
                int testRealizados = int.Parse(tokens[0]);
                testRealizados += 1;
                lblNumTests_test.Text = testRealizados + "/" + tokens[1];
            }           
        }

        private void btnFinalizarTest_testIris_Click(object sender, EventArgs e)
        {
            DataGridView dgv = null;
            ComboBox cmbRMA = null;

            if (tab_test.SelectedTab.Name == "tbpTest_test")
            {
                dgv = dgvTest;
                cmbRMA = cmbRMA_test;
            }
            else
            {
                dgv = dgvAmznMkp_vo;
                cmbRMA = cmbIdentificadorAmznMkp_vo;
            }

            String tiempoTardadoString = calculaTiempoTardado(dgv);
            tiempoTardadoString.Substring(0, 8);

            int familia = int.Parse(tbFamilia_testIris.Text);
            String textoIris = "";
            String id = dgvTest.Rows[indexCellTest].Cells["id_test"].Value.ToString();

            if (cmbOpciones_testIris.Visible == true)
            {
                textoIris = cmbOpciones_testIris.Text;
            }
            else
            {
                textoIris = lblPregunta_testIris.Text;
            }
            

            int testFinalizado = test.finalizaTest(idProducto, familia, textoIris, tbCMMF_testIris, tbReferencia_TestIris, tbFamilia_testIris, cmbPallet_testIris, tiempoTardadoString.Substring(0, 8), idUsuario, id, dgv, cmbConclusionFinal_testIris, cmbRMA, int.Parse(cmbFechaEntrega_test.Text.Split(' ')[2]));

            if (testFinalizado == 1)
            {
                pnlTestIris.Visible = false;
                tab_test.Visible = true;
                dgvTest.Rows[indexCellTest].Cells["test_test"].Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                dgvTest.Rows[indexCellTest].Cells["test_test"].Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);

                String[] tokens = lblNumTests_test.Text.Split('/');
                int testRealizados = int.Parse(tokens[0]);
                testRealizados += 1;
                lblNumTests_test.Text = testRealizados + "/" + tokens[1];
            }
        }
        
        public void dgv_validar_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            //Comprueba que ha hecho click en la columna de estado.
            if(e.ColumnIndex != -1)
            {
                if (dgv_validar.Columns[e.ColumnIndex].Name == "validar_estado")
                {
                    //De verde a naranja
                    if (dgv_validar.Rows[e.RowIndex].Cells["validar_estado"].Style.BackColor == Color.FromArgb(255, 200, 230, 201))
                    {
                        dgv_validar.Rows[e.RowIndex].Cells["validar_estado"].Style.BackColor = Color.FromArgb(255, 255, 224, 178);
                        dgv_validar.Rows[e.RowIndex].Cells["validar_estado"].Style.SelectionBackColor = Color.FromArgb(255, 255, 224, 178);
                    }
                    //De naranja a rojo
                    else if (dgv_validar.Rows[e.RowIndex].Cells["validar_estado"].Style.BackColor == Color.FromArgb(255, 255, 224, 178))
                    {
                        dgv_validar.Rows[e.RowIndex].Cells["validar_estado"].Style.BackColor = Color.FromArgb(255, 255, 205, 210);
                        dgv_validar.Rows[e.RowIndex].Cells["validar_estado"].Style.SelectionBackColor = Color.FromArgb(255, 255, 205, 210);
                    }
                    //De rojo a verde
                    else if (dgv_validar.Rows[e.RowIndex].Cells["validar_estado"].Style.BackColor == Color.FromArgb(255, 255, 205, 210))
                    {
                        dgv_validar.Rows[e.RowIndex].Cells["validar_estado"].Style.BackColor = Color.FromArgb(255, 200, 230, 201);
                        dgv_validar.Rows[e.RowIndex].Cells["validar_estado"].Style.SelectionBackColor = Color.FromArgb(255, 200, 230, 201);
                    }
                }
            }               
        }

        private void btnHistorico_consultar_Click(object sender, EventArgs e)
        {
            String whereQuery = "";

            if(cmbUsuarios_historico.Text != "")
            {
                whereQuery += " AND username LIKE '%" + cmbUsuarios_historico.Text + "%'";
            }

            if (cbFecha_historico.Checked == true)
            {
                whereQuery += " AND fecha LIKE '" + dtpFecha_historico.Text + "%'";
            }

            if (cmbId_historico.Text != "")
            {
                whereQuery += " AND idUser = '" + cmbId_historico.Text + "'";
            }

            if (tbMovimiento_historico.Text != "")
            {
                whereQuery += " AND movimiento LIKE '%" + tbMovimiento_historico.Text + "%'";
            }

            consultar.rellenarHistorico(whereQuery, dgvHistorico_consultar, cmbUsuarios_historico, cbFecha_historico, dtpFecha_historico, cmbId_historico);
        }

        private void btnInsertarRMAs_Click(object sender, EventArgs e)
        {
            insert.readExcel(idUsuario, tab_insertar, lblRespuesta_insertarRMAs);
        }  

        private void btnAbrirPallet_test_Click(object sender, EventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(cmbPallet_testIris, cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza, 1, 1, idUsuario, "");
            crearPallet.Show();
        }

        private void btnCerrarPallet_test_Click(object sender, EventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(cmbPallet_testIris, cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza, 0, 1, idUsuario, "");
            crearPallet.Show();
        }

        private void btnAbrirPallet_limpieza_Click(object sender, EventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(cmbPallet_testIris, cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza, 1, 2, idUsuario, "");
            crearPallet.Show();
        }

        private void btnCerrarPallet_limpieza_Click(object sender, EventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(cmbPallet_testIris, cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza, 0, 2, idUsuario, "");
            crearPallet.Show();
        }

        private void pnlViewPDF_testIris_Click(object sender, EventArgs e)
        {

            if(tbFamilia_testIris.Text != "53")
            {
                tbCodIris_testIris.Focus();
                Process process = new Process();
                process.StartInfo.FileName = Directory.GetCurrentDirectory() + "\\documentsTest\\" + tbFamilia_testIris.Text + ".pdf";
                process.Start();
            }
            else
            {
                MessageBox.Show("La familia 53 no tiene código iris.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void btnSearchRMAs_testIris_Click(object sender, EventArgs e)
        {
            Boolean cambiar = test.revisaPosibleConfirmacion(cmbRMA_test, dgvTest);
            buscarEntrada = false;

            if (cambiar)
            {
                utiles.visualizar_SearchRMA(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, cmbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "RMA", lblNDevolucion_test, tbObservacionesOficina_test);
            }

            if (cmbRMA_test.Text.StartsWith("V") || cmbRMA_test.Text.StartsWith("ND"))
            {
                btnAgrupar_test.Tag = "Desagrupar";
            }

            buscarEntrada = true;
        }

        private void btnBuscar_limpieza_Click(object sender, EventArgs e)
        {
            tbPallet_limpieza.Text = "";
            test.cargaDgvLimpieza(dgvLimpieza, tbCodigoBarras_limpieza, tbPallet_limpieza, lblContadorRealizados_limpieza);
        }

        private void btnConfirmar_limpieza_Click(object sender, EventArgs e)
        {
            test.confirmaLimpieza(dgvLimpieza, tbCodigoBarras_limpieza);
        }

        private void btnBuscarPalletTemporal_gestionPN_Click(object sender, EventArgs e)
        {
            test.cargaDgvGestionPN(dgvGestionPN, tbCodigoPalletTemporal_gestionPN, tbCodigoArticulo_gestionPN);
        }

        private void tbCodigoPalletTemporal_gestionPN_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                test.cargaDgvGestionPN(dgvGestionPN, tbCodigoPalletTemporal_gestionPN, tbCodigoArticulo_gestionPN);
            }
        }

        private void btnBuscarArticulo_gestionPN_Click(object sender, EventArgs e)
        {
            test.cargaArticulo_gestionPN(dgvGestionPN, tbCodigoArticulo_gestionPN, tbCodigoPalletFinal_gestionPN);
        }

        private void tbCodigoArticulo_gestionPN_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                test.cargaArticulo_gestionPN(dgvGestionPN, tbCodigoArticulo_gestionPN, tbCodigoPalletFinal_gestionPN);
            }
        }

        private void btnBuscarPalletFinal_gestionPN_Click(object sender, EventArgs e)
        {
            test.insertaPalletDefinitivo(dgvGestionPN, tbCodigoArticulo_gestionPN, tbCodigoPalletFinal_gestionPN, tbCodigoPalletTemporal_gestionPN, idUsuario);
        }

        private void tbCodigoPalletFinal_gestionPN_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                test.insertaPalletDefinitivo(dgvGestionPN, tbCodigoArticulo_gestionPN, tbCodigoPalletFinal_gestionPN, tbCodigoPalletTemporal_gestionPN, idUsuario);
            }
        }

        private void btnAbrirPallet_gestionPN_Click(object sender, EventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(cmbPallet_testIris, cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza, 1, 3, idUsuario, "");
            crearPallet.Show();
        }

        private void btnCerrarPallet_gestionPN_Click(object sender, EventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(cmbPallet_testIris, cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza, 0, 3, idUsuario, "");
            crearPallet.Show();
        }

        private void btnConfirmar_gestionPN_Click(object sender, EventArgs e)
        {
            test.confirmaGestionPN(dgvGestionPN, tbCodigoPalletTemporal_gestionPN);
        }

        private void btnPausar_testIris_Click(object sender, EventArgs e)
        {
            if(dgvTest.Rows[indexCellTest].Cells["test_test"].Style.BackColor != Color.FromArgb(255, 245, 176, 65))
            {
                int idFamilia = int.Parse(tbFamilia_testIris.Text);
                String textoIris = "";
                if (cmbOpciones_testIris.Visible == true)
                {
                    textoIris = cmbOpciones_testIris.Text;
                }
                else
                {
                    textoIris = lblPregunta_testIris.Text;
                }

                if (test.pausaTest(idProducto, idFamilia, textoIris, inicio.ToString()))
                {
                    pnlTestIris.Visible = false;
                    tab_test.Visible = true;
                    dgvTest.Rows[indexCellTest].Cells["test_test"].Style.BackColor = Color.FromArgb(255, 245, 176, 65);
                    dgvTest.Rows[indexCellTest].Cells["test_test"].Style.SelectionBackColor = Color.FromArgb(255, 248, 196, 113);
                }
            }
            else
            {
                pnlTestIris.Visible = false;
                tab_test.Visible = true;
            } 
        }

        private void btnBuscarRMA_insertarCamion_Click(object sender, EventArgs e)
        {
            String whereQuery = "rma LIKE '%" + tbRMA_insertarCamion.Text + "%'";
            insert.filtrarPorRmaCamionLlegada(dgvInsertCamion, whereQuery, pnlAsignaRMA_insertarCamion);
        }

        private void dgv_consultarPallet_CellMouseEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (dgv_consultarPallet.Rows[e.RowIndex].Cells[e.ColumnIndex] == dgv_consultarPallet.Rows[e.RowIndex].Cells["nombre_consultarPallet"])
                {
                    //dgv_consultarPallet[e.ColumnIndex, e.RowIndex].ToolTipText = "Pepe";
                    String nombrePallet = dgv_consultarPallet.Rows[e.RowIndex].Cells["nombre_consultarPallet"].Value.ToString();
                    String[] tipoPallet = nombrePallet.Split(' ');

                    if (tipoPallet[0] == "PN")
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        String query = "SELECT nombrePN FROM tipos_pallet_pn " +
                            "INNER JOIN pallets ON tipos_pallet_pn.tipoPallet = pallets.tipoPallet " +
                            "WHERE pallets.nombrePallet = '" + nombrePallet + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();
                        mySqlDataReader.Read();
                        dgv_consultarPallet[e.ColumnIndex, e.RowIndex].ToolTipText = mySqlDataReader["nombrePN"].ToString();
                        mySqlDataReader.Close();
                    }
                }
            }
            catch (Exception) { }
        }

        private void btnBuscarReferencia_test_Click(object sender, EventArgs e)
        {
            test.buscaReferenciaTest(dgvTest, tbBuscarReferencia_test, lblTestsRefCmmf_test, cmbRMA_test.Text);
        }

        private void btnRevisarCamion_insertarCamion_Click(object sender, EventArgs e)
        {
            insert.cargaCamionAuxiliar(dgvInsertCamion, pnlAsignaRMA_insertarCamion);
        }

        private void btnAbrirPallet_testIris_Click(object sender, EventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(cmbPallet_testIris, cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza, 1, 1, idUsuario, tbCMMF_testIris.Text);
            crearPallet.Show();
        }

        private void btnCerrarPallet_testIris_Click(object sender, EventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(cmbPallet_testIris, cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza, 0, 1, idUsuario, tbCMMF_testIris.Text);
            crearPallet.Show();
        }

        private Boolean blockCmbIndexChanged;

        private void btnSearchRma_consultarTest_Click(object sender, EventArgs e)
        {
            this.Cursor = Cursors.WaitCursor;

            tbNDevolucion_consultarTest.Text = "";
            pnlAgora_consultarTest.BackColor = Color.LightCoral;
            blockCmbIndexChanged = true;
            
            if (btnAgrupar_consultarTest.Tag.ToString() == "Agrupar")
            {
                consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 1, 0);
            }
            else if (btnAgrupar_consultarTest.Tag.ToString() == "Desagrupar")
            {
                consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 0, 0);
            }
            else if (btnAgrupar_consultarTest.Tag.ToString() == "Agora")
            {
                consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 2, 0);
            }

            blockCmbIndexChanged = false;

            this.Cursor = Cursors.Default;
        }

        private void btnValidarLinea_validar_Click(object sender, EventArgs e)
        {
            //validar.validarLinea(dgv_validar, cmbNumCamion_validar, idUsuario);
            validar.validarLineaCamion(dgv_validar, cmbNumCamion_validar, idUsuario);
        }

        private void cmbRMA_test_KeyPress(object sender, KeyPressEventArgs e)
        {
            buscarEntrada = false;

            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                if (cmbRMA_test.Text != "")
                {
                    test.actualizaDatosTest(dgvTest, cmbRMA_test.Text);
                    test.rellenarDataGridViewTest(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, cmbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "", 0, tbObservacionesOficina_test);
                }
                else
                {
                    MessageBox.Show("Es necesario especificar un RMA.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            buscarEntrada = true;
        }

        private void tbBuscarReferencia_test_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                test.buscaReferenciaTest(dgvTest, tbBuscarReferencia_test, lblTestsRefCmmf_test, cmbRMA_test.Text);
            }
        }

        private void btnRegistro_test_Click(object sender, EventArgs e)
        {
            utiles.visualizar_historicoArticulos(idUsuario);
        }

        private void pnlVerPreguntas_Click(object sender, EventArgs e)
        {
            if(pnlPreguntas_test.Visible == true)
            {
                pnlPreguntas_test.Visible = false;
                pnlVerPreguntas_test.BackgroundImage = Image.FromFile(Directory.GetCurrentDirectory() + "\\Resources\\ojoCerrado_guay.png");
            }
            else
            {
                pnlPreguntas_test.Visible = true;
                pnlVerPreguntas_test.BackgroundImage = Image.FromFile(Directory.GetCurrentDirectory() + "\\Resources\\ojoAbierto.png");
            }
            
        }

        private void pnlMandarLineas_test_Click(object sender, EventArgs e)
        {
            int contTestRealizados = 0, error = 0, contDescatalogadas = 0;
            Boolean descatalogadas = false;

            if (cmbRMA_test.Text.StartsWith("V") || cmbRMA_test.Text.StartsWith("ND"))
            {
                String rma = "";
                Boolean rmaEncontrado = false;
                int cont = 1;

                foreach (DataGridViewRow row in dgvTest.SelectedRows)
                {
                    while (!rmaEncontrado)
                    {
                        if(dgvTest.Rows[row.Index - cont].Cells["cmmf_test"].Value.ToString().StartsWith("182"))
                        {
                            if(rma == "")
                            {
                                rma = dgvTest.Rows[row.Index - cont].Cells["cmmf_test"].Value.ToString();
                            }
                            else if(rma != dgvTest.Rows[row.Index - cont].Cells["cmmf_test"].Value.ToString())
                            {

                            }
                        }
                        cont--;
                    }
                }
                error = 3; goto finMandarLineas;
            }

            foreach(DataGridViewRow row in dgvTest.SelectedRows)
            {
                if (row.Cells["test_test"].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                {
                    error = 1; goto finMandarLineas;
                }
                else if(row.Cells["test_test"].Style.BackColor == Color.FromArgb(255, 40, 180, 99))
                {
                    contTestRealizados++;
                }
            }

            foreach (DataGridViewRow row in dgvTest.SelectedRows)
            {
                if (row.Cells["conclusion_test"].Style.BackColor == Color.LightSkyBlue)
                {
                    contDescatalogadas++;
                }
            }

            if(contDescatalogadas > 0)
            {
                if (contDescatalogadas != dgvTest.SelectedRows.Count)
                {
                    error = 4; goto finMandarLineas;
                }
                else
                {
                    descatalogadas = true;
                }
            }

            if (dgvTest.Columns["fechaFabricacion_test"].ReadOnly == true)
            {
                error = 2; goto finMandarLineas;
            }

            if(contTestRealizados > 0)
            {
                if(contTestRealizados > 10)
                {
                    MessageBox.Show("Has seleccionado más de 10 líneas, solo se puede rehacer el test de un máximo de 10 líneas por vez.",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else if(contTestRealizados == dgvTest.SelectedRows.Count)
                {
                    DialogResult confirm = MessageBox.Show("Vas a rehacer el test de " + contTestRealizados + " productos. ¿Estás seguro?",
                                           "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                    if(confirm == DialogResult.Yes)
                    {
                        utiles.visualizar_mandarLineas(dgvTest, cmbRMA_test.Text, idUsuario, DateTime.Today.ToString("yyyy-mm-dd"), lblNumTests_test, 1, descatalogadas);
                    }

                }
                else
                {
                    MessageBox.Show("Has seleccionado líneas con test realizado y líneas sin test realizado.\n\nSelecciona solo líneas de un tipo, para rehacer o hacer el test.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                utiles.visualizar_mandarLineas(dgvTest, cmbRMA_test.Text, idUsuario, DateTime.Today.ToString("yyyy-mm-dd"), lblNumTests_test, 0, descatalogadas);
            }

            finMandarLineas:
            switch(error)
            {
                case 1:
                    MessageBox.Show("Has seleccionado una línea eliminada, no puedes hacer el test de una línea eliminada.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("No puedes realizar el test de las líneas seleccionadas debido a que el RMA se encuentra abonado.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("No puedes usar esta opción trabajando una hoja de ruta.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 4:
                    MessageBox.Show("Entre las líneas seleccionadas hay líneas con referencias descatalogadas, si quieres realizar el test de estas usando esta opción, " +
                        "seleccione solo líneas descatalogadas.\n\nGracias.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void cmbPallet_testIris_DrawItem(object sender, DrawItemEventArgs e)
        {
            ComboBox combo;

            try
            {
                combo = (ComboBox)sender;


                if (e.Index != index)
                {
                    e.DrawBackground();
                }

                Pallet pdt = (Pallet)combo.Items[e.Index];

                Brush brush = new SolidBrush(pdt.ColorPallet);

                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                e.Graphics.DrawString(pdt.NombrePallet, combo.Font, brush, e.Bounds.X, e.Bounds.Y);
            }
            catch (Exception) { }
        }

        private int index;
        private void cmbPallet_testIris_SelectedIndexChanged(object sender, EventArgs e)
        {
            index = cmbPallet_testIris.SelectedIndex;
            btnConfirmar_testIris.Focus();

            if (cmbPallet_testIris.Text.Contains("Especial"))
            {
                cmbConclusionFinal_testIris.Visible = true;
            }
            else
            {
                cmbConclusionFinal_testIris.Visible = false;
            }
        }

        private void btnExportarExcel_consultarTest_Click(object sender, EventArgs e)
        {
            int filas = dgvConsultarTest.RowCount, filasDevueltas = 0, cont = 0;

            while(filas != filasDevueltas && filasDevueltas != -1 && cont < 5)
            {
                String[] arrayRMAs = { cmbRMA_consultarTest.Text };
                String[] arrayRMAs2 = arrayRMAs;
                filas = dgvConsultarTest.RowCount;

                GeneraExcel generaExcel = new GeneraExcel(tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest);
                filasDevueltas = generaExcel.genera_excel(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest,
                cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest,
                dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, arrayRMAs2, 0);

                Thread.Sleep(500);
                cont++;
            }

            if(filasDevueltas == filas)
            {
                Process process = new Process();
                process.StartInfo.FileName = Directory.GetCurrentDirectory() + "\\Resources\\RMAs\\" + cmbRMA_consultarTest.Text + ".pdf";
                process.Start();
            }
            else if(cont == 5)
            {
                MessageBox.Show("Se ha creado el documento pdf con unidades o líneas incorrectas, por favor probad a imprimirlo de nuevo, si el problema " +
                    "persiste reinicia el programa. Si aún así persiste contacte con FTP Computers.",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnBuscarNDevolucion_test_Click(object sender, EventArgs e)
        {
            buscarEntrada = false;

            if (tbNDevolucion_test.Text != "")
            {
                if (lblNDevolucion_test.Text.Contains("Documento"))
                {
                    test.buscaNumDocHojaRutaPortugal(tbNDevolucion_test.Text, dgvTest);
                }
                else
                {
                    test.actualizaDatosTest(dgvTest, cmbRMA_test.Text);
                    test.rellenarDataGridViewTest(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, cmbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, tbNDevolucion_test.Text, 0, tbObservacionesOficina_test);
                }
            }
            else
            {
                MessageBox.Show("Es necesario especificar un número de devolución.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            buscarEntrada = true;
        }

        private void btnBuscarNDevolucion_consultarTest_Click(object sender, EventArgs e)
        {
            cmbRMA_consultarTest.Text = "";
            blockCmbIndexChanged = true;

            if (btnAgrupar_consultarTest.Tag.ToString() == "Agrupar")
            {
                consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 1, 0);
            }
            else if (btnAgrupar_consultarTest.Tag.ToString() == "Desagrupar")
            {
                consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 0, 0);
            }
            else if (btnAgrupar_consultarTest.Tag.ToString() == "Agora")
            {
                consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 2, 0);
            }

            blockCmbIndexChanged = false;
        }

        private void btnAmznMkp_vo_Click(object sender, EventArgs e)
        {
            pnlVentaOnline.Visible = true;
            pnlParcel.Visible = false;

            btnParcel_vo.BackColor = Color.FromArgb(121, 168, 163);
            btnAmznMkp_vo.BackColor = Color.FromArgb(133, 137, 162);

            dgvAmznMkp_vo.Rows[0].Cells["fechaCompra_vo"].Value = "N";

            test.cargaIdentificadorVentaOnline(cmbIdentificadorAmznMkp_vo, "");
            cmbIdentificadorAmznMkp_vo.Text = "";
        }

        private void btnParcel_vo_Click(object sender, EventArgs e)
        {
            pnlVentaOnline.Visible = false;
            pnlParcel.Visible = true;

            btnParcel_vo.BackColor = Color.FromArgb(133, 137, 162);
            btnAmznMkp_vo.BackColor = Color.FromArgb(121, 168, 163);

            test.cargaIdentificadorParcel(cmbIdentificador_parcel);
            cmbIdentificador_parcel.Text = "";
        }

        private void dgvAmznMkp_vo_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            String query = "", idProductoAux = "";
            this.ePrincipal = e;
            int error = 0;
            int rehacer = 0;

            try
            {
                //Recoge la fecha y hora del inicio del test.
                inicio = DateTime.Now;
                btnAccionDerecha_testIris.Visible = true;
                btnAccionIzquierda_testIris.Visible = true;
                btnFinalizarTest_testIris.Visible = false;
                cmbOpciones_testIris.Visible = false;
                lblPregunta_testIris.Visible = true;

                int rows = dgvAmznMkp_vo.RowCount;

                if (e.ColumnIndex == dgvAmznMkp_vo.Columns["test_vo"].Index)
                {
                    //Controlar si ha sido clicada la cabecera.
                    if (e.RowIndex != -1)
                    {

                        if(cmbFechaEntrada_vo.Text == "")
                        {
                            error = 4; goto finClickDgvVentaOnline;
                        }

                        rehacerTest:
                        //distinto color verde y rojo (línea eliminada)
                        if (dgvAmznMkp_vo.Rows[e.RowIndex].Cells["test_vo"].Style.BackColor != Color.FromArgb(255, 40, 180, 99) && dgvAmznMkp_vo.Rows[e.RowIndex].Cells["test_vo"].Style.BackColor != Color.FromArgb(255, 245, 183, 177) ||
                            dgvAmznMkp_vo.Rows[e.RowIndex].Cells["test_vo"].Value.ToString() == "Test" || rehacer == 1)
                        { 
                            if(cmbIdentificadorAmznMkp_vo.Text == "")
                            {
                                error = 3; goto finClickDgvVentaOnline;
                            }

                            indexCellTest = e.RowIndex;

                            tbCodIris_testIris.Text = "";

                            String cmmf = "";
                            String familia = "";
                            String referencia = "";

                            try
                            {
                                cmmf = dgvAmznMkp_vo.Rows[e.RowIndex].Cells["cmmf_vo"].Value.ToString();
                                familia = dgvAmznMkp_vo.Rows[e.RowIndex].Cells["familia_vo"].Value.ToString();
                                referencia = dgvAmznMkp_vo.Rows[e.RowIndex].Cells["referencia_vo"].Value.ToString();
                            }
                            catch (NullReferenceException)
                            {
                                error = 1; goto finClickDgvVentaOnline;   
                            }

                            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                            try
                            {
                                if (dgvAmznMkp_vo.Rows[e.RowIndex].Cells["id_vo"].Value.ToString() != "") 
                                {
                                    idProducto = dgvAmznMkp_vo.Rows[e.RowIndex].Cells["id_vo"].Value.ToString();
                                }
                            }
                            catch (NullReferenceException)
                            {
                                idProducto = "noTiene";
                            }
                            
                            tbCMMF_testIris.Text = cmmf;
                            String[] datosFamilia = familia.Split('.');
                            tbFamilia_testIris.Text = datosFamilia[0];
                            tbReferencia_TestIris.Text = referencia;

                            try
                            {
                                if (dgvAmznMkp_vo.Rows[e.RowIndex].Cells["garantia_vo"].Value.ToString() == "N")
                                {
                                    tbCodIris_testIris.Text = "18X - 6 Y5";
                                }
                            }
                            catch (NullReferenceException) { }


                            query = "SELECT codigoSubFamilia, familiaCorrecta, estadoSAP FROM ref_cmmf_fam WHERE cmmf = '" + cmmf + "' AND referenciaProducto = '" + referencia + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                int familiaCorrecta = int.Parse(mySqlDataReader["familiaCorrecta"].ToString());
                                int codigoSubFamilia = int.Parse(mySqlDataReader["codigoSubFamilia"].ToString());
                                String estadoSAP = mySqlDataReader["estadoSAP"].ToString();

                                mySqlDataReader.Close();

                                if (familiaCorrecta == 0)
                                {
                                    EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(codigoSubFamilia, cmmf, referencia, e, dgvAmznMkp_vo, idProducto, lblPregunta_testIris, btnAccionDerecha_testIris, btnAccionIzquierda_testIris, btnFinalizarTest_testIris, idUsuario, cmbRMA_test, cmbPallet_testIris, lblTiempo_medio, tab_test, pnlTestIris, tbFamilia_testIris);
                                    especificacionFamilia.Show();
                                    datosFamilia[0] = codigoSubFamilia.ToString();
                                }
                                else
                                {
                                    int estadoSAPint = 0;

                                    if (estadoSAP != "")
                                    {
                                        estadoSAPint = 1;

                                        lblEstadoSAP_testIris.Visible = true;
                                        lblEstadoEnunciado_testIris.Visible = true;

                                        lblEstadoSAP_testIris.Text = estadoSAP;
                                    }
                                    else
                                    {
                                        lblEstadoSAP_testIris.Visible = false;
                                        lblEstadoEnunciado_testIris.Visible = false;
                                    }

                                    //Buscamos para saber si ya se ha guardado el tiempo inicial o no del test

                                    idProductoAux = idProducto;

                                    if (idProductoAux == "noTiene")
                                    {
                                        idProductoAux = idUsuario + "." + e.RowIndex;
                                    }
                                    query = "SELECT idArticulo FROM tiempo_test_aux WHERE idArticulo = '" + idProductoAux + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlDataReader = mySqlCommand.ExecuteReader();

                                    if (!mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Close();

                                        query = "INSERT INTO tiempo_test_aux (idArticulo, idFamilia, numPregunta, tiempoInicio) VALUES " +
                                            "('" + idProductoAux + "', '0', '0', '" + DateTime.Now + "')";
                                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                                        mySqlCommand.ExecuteNonQuery();
                                    }
                                    else
                                    {
                                        mySqlDataReader.Close();
                                    }

                                    test.realizarTest(e, int.Parse(datosFamilia[0]), dgvAmznMkp_vo, idProducto, lblPregunta_testIris, btnAccionDerecha_testIris, btnAccionIzquierda_testIris, btnFinalizarTest_testIris, idUsuario, cmbIdentificadorAmznMkp_vo, cmbPallet_testIris, lblTiempo_medio, tab_test, pnlTestIris, tbFamilia_testIris, estadoSAPint, tbCMMF_testIris.Text, timerTiempoRestante);

                                    tbCodIris_testIris.Focus();
                                }
                                pnlPreguntas_test.Visible = false;
                            }

                            tbCodIris_testIris.Focus();
                        
                            pnlPreguntas_test.Visible = false;
                        }
                        else
                        {
                            if (dgvAmznMkp_vo.Rows[e.RowIndex].Cells["test_vo"].Style.BackColor == Color.FromArgb(255, 40, 180, 99))
                            {
                                DialogResult confirmar = MessageBox.Show("Este test ya ha sido realizado anteriormente. ¿Desea rectificar el test?",
                                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                                if (confirmar == DialogResult.Yes)
                                {
                                    rehacer = 1;
                                    goto rehacerTest;
                                }
                            }
                            else
                            {
                                MessageBox.Show("Esta línea ha sido eliminada.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            }
                        }
                    }
                }
                else if(e.ColumnIndex == dgvAmznMkp_vo.Columns["tipoEnvio_vo"].Index && e.RowIndex != -1)
                {
                    String tipoEnvio = "";

                    try
                    {
                        tipoEnvio = dgvAmznMkp_vo.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString();

                        if (tipoEnvio == "")
                        {
                            tipoEnvio = "A";
                        }
                        else if (tipoEnvio == "A")
                        {
                            tipoEnvio = "B";
                        }
                        else if (tipoEnvio == "B")
                        {
                            tipoEnvio = "";
                        }

                        dgvAmznMkp_vo.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = tipoEnvio;
                    }
                    catch (NullReferenceException)
                    {
                        tipoEnvio = "A";
                    }

                    dgvAmznMkp_vo.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = tipoEnvio;
                }

                finClickDgvVentaOnline:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("Es necesario introducir los datos mínimos (CMMF, referencia y familia) si desea realizar el test.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("Es necesario introducir como mínimo el CMMF y la referencia.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 3:
                        MessageBox.Show("Es necesario especificar el identificador de la venta online.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 4:
                        MessageBox.Show("Este RMA tiene más de una fecha de entrega. Es necesario antes de tratar cualquier artículo especificar la entrada, para asignar los artículos a dicha entrada.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (NullReferenceException) { }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void dgvAmznMkp_vo_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex != -1)
            {
                if (dgvAmznMkp_vo.Rows[e.RowIndex].Cells[e.ColumnIndex] == dgvAmznMkp_vo.Rows[e.RowIndex].Cells["fechaFabricacion_vo"])
                {
                    test.calculaGarantia(e, dgvAmznMkp_vo);
                }
                else if (dgvAmznMkp_vo.Rows[e.RowIndex].Cells[e.ColumnIndex] == dgvAmznMkp_vo.Rows[e.RowIndex].Cells["referencia_vo"])
                {
                    try
                    {
                        String cmmf = "";
                        Boolean buscar = false;

                        try
                        {
                            cmmf = dgvAmznMkp_vo.Rows[e.RowIndex].Cells["cmmf_vo"].Value.ToString();

                            if(cmmf == "")
                            {
                                buscar = true;
                            }
                        }
                        catch (NullReferenceException) 
                        {
                            buscar = true;
                        }

                        if (buscar)
                        {
                            String referencia = dgvAmznMkp_vo.Rows[e.RowIndex].Cells["referencia_vo"].Value.ToString();

                            cmmf = test.calculaCMMF(referencia);
                            dgvAmznMkp_vo.Rows[e.RowIndex].Cells["cmmf_vo"].Value = cmmf;

                            String familia = test.calculaFamilia(referencia);
                            dgvAmznMkp_vo.Rows[e.RowIndex].Cells["familia_vo"].Value = familia;
                        }
                    }
                    catch (NullReferenceException) { }
                    
                }
                else if (dgvAmznMkp_vo.Rows[e.RowIndex].Cells[e.ColumnIndex] == dgvAmznMkp_vo.Rows[e.RowIndex].Cells["cmmf_vo"])
                {
                    try
                    {
                        String cmmf = dgvAmznMkp_vo.Rows[e.RowIndex].Cells["cmmf_vo"].Value.ToString();

                        String referencia = test.calculaReferencia(cmmf);
                        dgvAmznMkp_vo.Rows[e.RowIndex].Cells["referencia_vo"].Value = referencia;

                        String familia = test.calculaFamilia(referencia);
                        dgvAmznMkp_vo.Rows[e.RowIndex].Cells["familia_vo"].Value = familia;
                    }
                    catch (NullReferenceException) { }
                }
            }
        }

        private void pnlReimpresion_test_Click(object sender, EventArgs e)
        {
            utiles.reemprimirEtiqueta(dgvTest, idUsuario, cmbRMA_test, "test");
        }

        private void dgvAmznMkp_vo_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            int lastIndex = (dgvAmznMkp_vo.Rows.Count - 1);
            dgvAmznMkp_vo.Rows[lastIndex].Cells["fechaCompra_vo"].Value = "N";
        }

        private void tbRMA_insertarCamion_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                String whereQuery = "rma LIKE '%" + tbRMA_insertarCamion.Text + "%'";
                insert.filtrarPorRmaCamionLlegada(dgvInsertCamion, whereQuery, pnlAsignaRMA_insertarCamion);
            }
        }

        private void tbNDevolucion_insertarCamion_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                String whereQuery = "nDevolucion LIKE '%" + tbNDevolucion_insertarCamion.Text + "%";
                insert.filtrarPorRmaCamionLlegada(dgvInsertCamion, whereQuery, pnlAsignaRMA_insertarCamion);
            }
        }

        private void btnBuscarNDevolucion_insertarCamion_Click(object sender, EventArgs e)
        {
            String whereQuery = "nDevolucion LIKE '%" + tbNDevolucion_insertarCamion.Text + "%";
            insert.filtrarPorRmaCamionLlegada(dgvInsertCamion, whereQuery, pnlAsignaRMA_insertarCamion);
        }

        private void cmbRMA_consultarTest_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                this.Cursor = Cursors.WaitCursor;

                tbNDevolucion_consultarTest.Text = "";
                blockCmbIndexChanged = true;

                if (btnAgrupar_consultarTest.Tag.ToString() == "Agrupar")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 1, 0);
                }
                else if (btnAgrupar_consultarTest.Tag.ToString() == "Desagrupar")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 0, 0);
                }
                else if (btnAgrupar_consultarTest.Tag.ToString() == "Agora")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 2, 0);
                }

                blockCmbIndexChanged = false;

                this.Cursor = Cursors.Default;
            }
        }

        private void tbNDevolucion_consultarTest_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                cmbRMA_consultarTest.Text = "";
                blockCmbIndexChanged = true;
                
                if (btnAgrupar_consultarTest.Text != "Agrupar")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 1, 0);
                }
                else
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 0, 0);
                }

                blockCmbIndexChanged = false;
            }
        }

        private void pnlNoSeb_test_Click(object sender, EventArgs e)
        {
            int error = 0, tipo = 0;
            String rma = cmbRMA_test.Text;

            if (dgvTest.Columns["fechaFabricacion_test"].ReadOnly == true)
            {
                error = 1; goto finNoSeb;
            }

            if (btnAgrupar_test.Tag.ToString() == "Agrupar")
            {
                error = 2; goto finNoSeb;
            }

            if (cmbRMA_test.Text.StartsWith("V") || cmbRMA_test.Text.StartsWith("ND"))
            {
                DialogResult confirm;

                if (dgvTest.SelectedRows.Count == 0)
                {
                    error = 3; goto finNoSeb;
                }
                else if (dgvTest.SelectedRows.Count == 1)
                {
                    try
                    {
                        if (dgvTest.SelectedRows[0].Cells["id_test"].Value.ToString() != "")
                        {
                            Boolean salir = false;
                            int index = dgvTest.SelectedRows[0].Index;
                            do
                            {
                                index--;
                                if (dgvTest.Rows[index].Cells["cmmf_test"].Value.ToString().StartsWith("1826"))
                                {
                                    rma = dgvTest.Rows[index].Cells["cmmf_test"].Value.ToString();
                                    salir = true;
                                }

                            } while (!salir);
                            tipo = 1;
                        }
                    }
                    catch (NullReferenceException)
                    {
                        confirm = MessageBox.Show("Para agregar mercancía no SEB, trabajando una hoja de ruta, tienes que seleccionar la línea de la tabla, " +
                        "dónde aparece el RMA, sabiendo esto.\n\n ¿Quieres añadir mercancía no SEB, en el RMA seleccionado?",
                        "Confirmar", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                        if (confirm == DialogResult.Yes)
                        {
                            rma = dgvTest.SelectedRows[0].Cells["cmmf_test"].Value.ToString();
                        }
                        else
                        {
                            error = -1; goto finNoSeb;
                        }
                        tipo = 2;
                    }
                }
                else
                {
                    error = 4; goto finNoSeb;
                }
            }
            else
            {
                if(dgvTest.SelectedRows.Count > 0)
                {
                    tipo = 1;
                }
                else
                {
                    tipo = 2;
                }
            }

            test.mercanciaNoSeb(dgvTest, rma, idUsuario, tbProveedor_test.Text, tipo);
            

            finNoSeb:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se puede realizar esta función debido a que el RMA ya ha sido abonado.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("No se puede realizar esta función con las líneas agrupadas.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("No se ha seleccionado ninguna línea. Para añadir mercancía no SEB trabajando una hoja de ruta siempre tienes que seleccionar una línea, " +
                        "la del RMA en caso de ser mercancía sobrante o la de la línea a remplazar.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 4:
                    MessageBox.Show("No puedes seleccionar más de una línea.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void btnBuscar_consultarNoSeb_Click(object sender, EventArgs e)
        {
            String whereQuery = "";
            if (tbRma_consultarNoSeb.Text != "")
            {
                whereQuery += " AND rma LIKE '%" + tbRma_consultarNoSeb.Text + "'";
            }

            if (cmbCliente_consultarNoSeb.Text != "")
            {
                whereQuery += " AND cliente LIKE '%" + cmbCliente_consultarNoSeb.Text + "%'";
            }

            if (dtpFechaDesde_consultarNoSeb.Enabled == true)
            {
                whereQuery += " AND (fecha >= '" + dtpFechaDesde_consultarNoSeb.Text + "' AND fecha <= '" + dtpFechaHasta_consultarNoSeb.Text + "')";
            }

            switch (cmbEstado_consultarNoSeb.Text)
            {
                case "Pendiente Oficina":
                    whereQuery += " AND tratado = 'Test'";
                    break;
                case "Pendiente Almacén":
                    whereQuery += " AND tratado = 'Oficina'";
                    break;
                case "Tratado Almacén":
                    whereQuery += " AND tratado = 'Almacen'";
                    break;
            }

            consultar.cargaMercanciaNoSeb(dgvConsultarNoSeb, whereQuery);
        }

        private void btnConfirmar_vo_Click(object sender, EventArgs e)
        {
            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbIdentificadorAmznMkp_vo.Text, lblRespuesta_insertarRMAs, tbDescripcion_vo.Text, cmbFechaEntrada_vo.Text, idUsuario);

            try
            {
                especificacionFamilia.ShowDialog();
            }
            catch (Exception) { }
            
            if (lblRespuesta_insertarRMAs.Text == "1")
            {
                test.confirmaVentaOnline(dgvAmznMkp_vo, cmbIdentificadorAmznMkp_vo, tbObservaciones_vo, idUsuario, cmbFechaEntrada_vo);
            }
        }

        private void dgvParcel_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if(e.RowIndex >= 0)
            {
                if (e.ColumnIndex == dgvParcel.Columns["cajaOriginal_parcel"].Index)
                {
                    try
                    {
                        if (dgvParcel.Rows[e.RowIndex].Cells["cajaOriginal_parcel"].Value.ToString() == "Si")
                        {
                            dgvParcel.Rows[e.RowIndex].Cells["cajaOriginal_parcel"].Value = "No";
                        }
                        else if (dgvParcel.Rows[e.RowIndex].Cells["cajaOriginal_parcel"].Value.ToString() == "No")
                        {
                            dgvParcel.Rows[e.RowIndex].Cells["cajaOriginal_parcel"].Value = "Caja blanca M";
                        }
                        else if (dgvParcel.Rows[e.RowIndex].Cells["cajaOriginal_parcel"].Value.ToString() == "Caja blanca M")
                        {
                            dgvParcel.Rows[e.RowIndex].Cells["cajaOriginal_parcel"].Value = "Caja blanca C";
                        }
                        else if (dgvParcel.Rows[e.RowIndex].Cells["cajaOriginal_parcel"].Value.ToString() == "Caja blanca C")
                        {
                            dgvParcel.Rows[e.RowIndex].Cells["cajaOriginal_parcel"].Value = "";
                        }
                        else
                        {
                            dgvParcel.Rows[e.RowIndex].Cells["cajaOriginal_parcel"].Value = "Si";
                        }
                    }
                    catch (NullReferenceException)
                    {
                        dgvParcel.Rows[e.RowIndex].Cells["cajaOriginal_parcel"].Value = "Si";
                    }
                }
                else if (e.ColumnIndex == dgvParcel.Columns["accesorio_parcel"].Index)
                {
                    try
                    {
                        if (dgvParcel.Rows[e.RowIndex].Cells["accesorio_parcel"].Value.ToString() == "Si")
                        {
                            dgvParcel.Rows[e.RowIndex].Cells["accesorio_parcel"].Value = "No";
                        }
                        else if (dgvParcel.Rows[e.RowIndex].Cells["accesorio_parcel"].Value.ToString() == "No")
                        {
                            dgvParcel.Rows[e.RowIndex].Cells["accesorio_parcel"].Value = "";
                        }
                        else
                        {
                            dgvParcel.Rows[e.RowIndex].Cells["accesorio_parcel"].Value = "Si";
                        }
                    }
                    catch (NullReferenceException)
                    {
                        dgvParcel.Rows[e.RowIndex].Cells["accesorio_parcel"].Value = "Si";
                    }
                }
                else if (e.ColumnIndex == dgvParcel.Columns["sinUsar_parcel"].Index)
                {
                    dgvParcel.Rows[e.RowIndex].Cells["sinUsar_parcel"].Value = true;
                    dgvParcel.Rows[e.RowIndex].Cells["usadoSin_parcel"].Value = false;
                    dgvParcel.Rows[e.RowIndex].Cells["usadoCon_parcel"].Value = false;
                    dgvParcel.Rows[e.RowIndex].Cells["noProducto_parcel"].Value = false;
                }
                else if (e.ColumnIndex == dgvParcel.Columns["usadoSin_parcel"].Index)
                {
                    dgvParcel.Rows[e.RowIndex].Cells["sinUsar_parcel"].Value = false;
                    dgvParcel.Rows[e.RowIndex].Cells["usadoSin_parcel"].Value = true;
                    dgvParcel.Rows[e.RowIndex].Cells["usadoCon_parcel"].Value = false;
                    dgvParcel.Rows[e.RowIndex].Cells["noProducto_parcel"].Value = false;
                }
                else if (e.ColumnIndex == dgvParcel.Columns["usadoCon_parcel"].Index)
                {
                    dgvParcel.Rows[e.RowIndex].Cells["sinUsar_parcel"].Value = false;
                    dgvParcel.Rows[e.RowIndex].Cells["usadoSin_parcel"].Value = false;
                    dgvParcel.Rows[e.RowIndex].Cells["usadoCon_parcel"].Value = true;
                    dgvParcel.Rows[e.RowIndex].Cells["noProducto_parcel"].Value = false;
                }
                else if (e.ColumnIndex == dgvParcel.Columns["noProducto_parcel"].Index)
                {
                    dgvParcel.Rows[e.RowIndex].Cells["sinUsar_parcel"].Value = false;
                    dgvParcel.Rows[e.RowIndex].Cells["usadoSin_parcel"].Value = false;
                    dgvParcel.Rows[e.RowIndex].Cells["usadoCon_parcel"].Value = false;
                    dgvParcel.Rows[e.RowIndex].Cells["noProducto_parcel"].Value = true;
                }
                else if (e.ColumnIndex == dgvParcel.Columns["destino_parcel"].Index)
                {
                    try
                    {
                        if (dgvParcel.Rows[e.RowIndex].Cells["cmmf_parcel"].Value.ToString() != "")
                        {
                            SearchRMA searchRMA = new SearchRMA(dgvParcel, cmbIdentificador_parcel, e, idUsuario, dgvParcel.Rows[e.RowIndex].Cells["cmmf_parcel"].Value.ToString());
                            searchRMA.ShowDialog();
                        }
                        else
                        {
                            MessageBox.Show("Antes de realizar el test es necesario especificar una referencia y un cmmf.",
                                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                    catch (NullReferenceException)
                    {
                        MessageBox.Show("Antes de realizar el test es necesario especificar una referencia y un cmmf.",
                                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private void dgvParcel_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex != -1)
            {
                if (dgvParcel.Rows[e.RowIndex].Cells[e.ColumnIndex] == dgvParcel.Rows[e.RowIndex].Cells["referencia_parcel"])
                {
                    String cmmf = test.calculaCMMF(dgvParcel.Rows[e.RowIndex].Cells["referencia_parcel"].Value.ToString());
                    dgvParcel.Rows[e.RowIndex].Cells["cmmf_parcel"].Value = cmmf;
                    dgvParcel.Rows[e.RowIndex].Cells["unidades_parcel"].Value = 1;
                }
                else if (dgvParcel.Rows[e.RowIndex].Cells[e.ColumnIndex] == dgvParcel.Rows[e.RowIndex].Cells["cmmf_parcel"])
                {
                    String referencia = test.calculaReferencia(dgvParcel.Rows[e.RowIndex].Cells["cmmf_parcel"].Value.ToString());
                    dgvParcel.Rows[e.RowIndex].Cells["referencia_parcel"].Value = referencia;
                    dgvParcel.Rows[e.RowIndex].Cells["unidades_parcel"].Value = 1;
                }
            }
        }

        private void btnConfirmar_parcel_Click(object sender, EventArgs e)
        {
            test.confirmaParcel(dgvParcel, cmbIdentificador_parcel, idUsuario);
        }

        private void btnBuscar_parcel_Click(object sender, EventArgs e)
        {
            test.cargaParcel(dgvParcel, cmbIdentificador_parcel, tbFechaEntrada_parcel, tbCliente_parcel, tbAlbaran_parcel, tbReferencia_parcel, cbAutorizado_parcel);
        }

        private void btnBuscar_apartado_Click(object sender, EventArgs e)
        {
            test.cargaDgvApartado(dgvApartado, cmbPallet_apartado, tbArticulo_apartado);
        }

        private void dgvApartado_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (dgvApartado.Columns[e.ColumnIndex] == dgvApartado.Columns["destino_apartado"] && e.RowIndex != -1)
                {
                    SearchRMA searchRMA = new SearchRMA(dgvApartado, cmbPallet_apartado, e, idUsuario, dgvApartado.Rows[e.RowIndex].Cells["cmmf_apartado"].Value.ToString());
                    searchRMA.Show();
                }
            }
            catch (ArgumentOutOfRangeException) { }
        }

        private void btnParcel_insertarCamion_Click(object sender, EventArgs e)
        {
            SearchRMA searchRMA = new SearchRMA(idUsuario);
            searchRMA.Show();
        }

        private void btnParcel_validar_Click(object sender, EventArgs e)
        {
            AgregarIncidencia_validar agregarIncidencia_validar = new AgregarIncidencia_validar(dgv_validar, lblRespuesta_insertarRMAs, idUsuario);
            agregarIncidencia_validar.Show();
        }

        private void btnBuscarCMMF_test_Click(object sender, EventArgs e)
        {
            test.buscaCMMFTest(dgvTest, tbBuscarCMMF_test, lblTestsRefCmmf_test, cmbRMA_test.Text);
        }

        private void btnBuscarRMA_validar_Click(object sender, EventArgs e)
        {
            validar.buscaRMA(dgv_validar, tbBuscarRMA_validar, "validar_rma");
        }

        private void btnBuscarNumDevolucion_validar_Click(object sender, EventArgs e)
        {
            validar.buscaRMA(dgv_validar, tbBuscarNumDevolucion_validar, "validar_numPedido");
        }

        private void btnBuscarAmznMkp_vo_Click(object sender, EventArgs e)
        {
            test.cargaVentaOnline(dgvAmznMkp_vo, cmbIdentificadorAmznMkp_vo, tbDescripcion_vo, cmbFechaEntrada_vo, tbObservacionesOficina_vo);
        }

        private void cmb_transporte_SelectedIndexChanged(object sender, EventArgs e)
        {
            insert.cargaNumCamion(tbNCamion, cmb_transporte, tbEspecificaciones_insertarCamion);
        }

        private void pnlDelete_vo_Click(object sender, EventArgs e)
        {

            int error = 0;

            foreach (DataGridViewRow row in dgvAmznMkp_vo.SelectedRows)
            {
                if (row.Cells["cmmf_vo"].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                {
                    error = 1; goto finDeleteTest;
                }
            }

            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvAmznMkp_vo, cmbIdentificadorAmznMkp_vo, "", lblNumTests_vo, idUsuario, int.Parse(cmbFechaEntrada_vo.Text.Split(' ')[2]));
            especificacionFamilia.Show();

        finDeleteTest:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Has seleccionado una línea eliminada, para deshacer la eliminación usa el botón de añadir verde.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void pnlNoSeb_vo_Click(object sender, EventArgs e)
        {
            int tipo = 0;

            if (dgvAmznMkp_vo.SelectedRows.Count > 0)
            {
                tipo = 1;
            }
            else
            {
                tipo = 2;
            }

            test.mercanciaNoSeb(dgvAmznMkp_vo, cmbIdentificadorAmznMkp_vo.Text, idUsuario, "AMAZON", tipo);
        }

        private void pnlReimpresion_vo_Click(object sender, EventArgs e)
        {
            utiles.reemprimirEtiqueta(dgvAmznMkp_vo, idUsuario, cmbIdentificadorAmznMkp_vo, "vo");
        }

        private void pnlReimpresion_parcel_Click(object sender, EventArgs e)
        {
            utiles.reemprimirEtiqueta(dgvParcel, idUsuario, cmbIdentificador_parcel, "parcel");
        }

        private void btnAgrupar_consultarTest_Click(object sender, EventArgs e)
        {
            blockCmbIndexChanged = true;

            if (btnAgrupar_consultarTest.Tag.ToString() == "Agrupar")
            {
                btnAgrupar_consultarTest.Tag = "Desagrupar";
                btnAgrupar_consultarTest.BackgroundImage = Image.FromFile(Directory.GetCurrentDirectory() + "\\Resources\\imgs\\desagrupar.png");

                consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 0, 0);
            }
            else
            {
                btnAgrupar_consultarTest.Tag = "Agrupar";
                btnAgrupar_consultarTest.BackgroundImage = Image.FromFile(Directory.GetCurrentDirectory() + "\\Resources\\imgs\\agrupar.png");

                consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 1, 0);
            }

            blockCmbIndexChanged = false;
        }

        private void pnlMandarLineas_vo_Click(object sender, EventArgs e)
        {
            int contTestRealizados = 0, error = 0, contDescatalogadas = 0;
            Boolean descatalogadas = false;

            foreach (DataGridViewRow row in dgvAmznMkp_vo.SelectedRows)
            {
                if (row.Cells["test_vo"].Style.BackColor == Color.FromArgb(255, 40, 180, 99))
                {
                    contTestRealizados++;
                }
            }

            foreach (DataGridViewRow row in dgvAmznMkp_vo.SelectedRows)
            {
                if (row.Cells["conclusion_vo"].Style.BackColor == Color.LightSkyBlue)
                {
                    contDescatalogadas++;
                }
            }

            if (contDescatalogadas > 0)
            {
                if (contDescatalogadas != dgvAmznMkp_vo.SelectedRows.Count)
                {
                    error = 1; goto finMandarLineas;
                }
                else
                {
                    descatalogadas = true;
                }
            }

            if (contTestRealizados > 0)
            {
                if (contTestRealizados > 10)
                {
                    MessageBox.Show("Has seleccionado más de 10 líneas, solo se puede rehacer el test de un máximo de 10 líneas por vez.",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else if (contTestRealizados == dgvAmznMkp_vo.SelectedRows.Count)
                {
                    DialogResult confirm = MessageBox.Show("Vas a rehacer el test de " + contTestRealizados + " productos. ¿Estás seguro?",
                                           "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                    if (confirm == DialogResult.Yes)
                    {
                        utiles.visualizar_mandarLineas(dgvAmznMkp_vo, cmbIdentificadorAmznMkp_vo.Text, idUsuario, DateTime.Today.ToString("yyyy-mm-dd"), lblNumTests_vo, 1, descatalogadas);
                    }

                }
                else
                {
                    MessageBox.Show("Has seleccionado líneas con test realizado y líneas sin test realizado.\n\nSelecciona solo líneas de un tipo, para rehacer o hacer el test.",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                utiles.visualizar_mandarLineas(dgvAmznMkp_vo, cmbIdentificadorAmznMkp_vo.Text, idUsuario, DateTime.Today.ToString("yyyy-mm-dd"), lblNumTests_vo, 0, descatalogadas);
            }

            finMandarLineas:
            if(error == 1)
            {
                MessageBox.Show("Entre las líneas seleccionadas hay líneas con referencias descatalogadas, si quieres realizar el test de estas usando esta opción, " +
                    "seleccione solo líneas descatalogadas.\n\nGracias.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnAbonar_consultarTest_Click(object sender, EventArgs e)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT privileges FROM usuarios WHERE idUser = '" + idUsuario + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                if(mySqlDataReader["privileges"].ToString() != "1" && mySqlDataReader["privileges"].ToString() != "3")
                {
                    mySqlDataReader.Close();
                    MessageBox.Show("No tienes permisos para realizar esta acción.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    mySqlDataReader.Close();

                    if(cmbFechaEntrada_consultarTest.Text == "Todos")
                    {
                        MessageBox.Show("No se ha especificado ninguna entrada a la cual especificar el número de abono. Por favor, seleccione una.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    else
                    {
                        consultar.abonaConsultarTest(tbObservaciones_consultarTest, cmbNumAlbaran_consultarTest, cmbRMA_consultarTest, dtpFechaAbono_consultarTest, cmbFechaEntrada_consultarTest.Text, idUsuario);
                    }
                }
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }   
        }

        private void btnAgrupar_test_Click(object sender, EventArgs e)
        {
            int error = 0;
            buscarEntrada = false;

            if (cmbRMA_test.Text != "")
            {
                if (cmbRMA_test.Text.StartsWith("V") || cmbRMA_test.Text.StartsWith("ND"))
                {
                    error = 1; goto finOpcionAgrupar;
                }

                if (btnAgrupar_test.Tag.ToString() == "Desagrupar")
                {
                    btnAgrupar_test.Tag = "Agrupar";
                    btnAgrupar_test.BackgroundImage = Image.FromFile(Directory.GetCurrentDirectory() + "\\Resources\\imgs\\agrupar.png");

                    test.actualizaDatosTest(dgvTest, cmbRMA_test.Text);
                    test.rellenarDataGridViewTest(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, cmbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "", 1, tbObservacionesOficina_test);
                }
                else
                {
                    btnAgrupar_test.Tag = "Desagrupar";
                    btnAgrupar_test.BackgroundImage = Image.FromFile(Directory.GetCurrentDirectory() + "\\Resources\\imgs\\desagrupar.png");

                    test.rellenarDataGridViewTest(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, cmbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "", 0, tbObservacionesOficina_test);
                }
            }
            else
            {
                MessageBox.Show("Es necesario especificar un RMA.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            finOpcionAgrupar:
            if(error == 1)
            {
                MessageBox.Show("No puedes usar esta opción trabajando una hoja de ruta.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            buscarEntrada = true;
        }

        private void pnlMaestro_Click(object sender, EventArgs e)
        {
            Mostrar_Familias mostrar_Familias = new Mostrar_Familias();
            mostrar_Familias.Show();
        }

        private void pnlTotalDestinos_consultarTest_Click(object sender, EventArgs e)
        {
            InsertLineaTest insertLineaTest = new InsertLineaTest(dgvConsultarTest);
            insertLineaTest.Show();
        }

        private void pnlHojaEnBlanco_test_Click(object sender, EventArgs e)
        {
            int error = 0;
            buscarEntrada = false;

            if (cmbRMA_test.Text.StartsWith("V") || cmbRMA_test.Text.StartsWith("ND"))
            {
                error = 1; goto finHojaEnBlanco;
            }

            //Cuándo seleccione un test en blanco ya creado
            if (cmbRMA_test.Text.Contains("HB-") && pnlHojaEnBlanco_test.BackColor == Color.Gainsboro)
            {
                test.actualizaDatosTest(dgvTest, cmbRMA_test.Text);
                dgvTest.Rows.Clear();
                test.rellenarDataGridViewTest(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, cmbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "", 0, tbObservacionesOficina_test);

                cmbRMA_test.Enabled = false;
                btnCargarRMA_test.Enabled = false;
                btnSearchRMAs_testIris.Enabled = false;
                btnBuscarNDevolucion_test.Enabled = false;
                btnAgrupar_test.Enabled = false;
                pnlHojaEnBlanco_test.BackColor = Color.LightCoral;

                dgvTest.AllowUserToAddRows = true;
                dgvTest.Columns["cmmf_test"].ReadOnly = false;
                dgvTest.Columns["refProducto_test"].ReadOnly = false;
            }
            else if(pnlHojaEnBlanco_test.BackColor == Color.Gainsboro)
            {
                if(tbNumCamion_test.Text == "" || cmbFechaEntrega_test.Text == "")
                {
                    MessageBox.Show("Para abrir un test en blanco es necesario que se haya seleccionado un RMA antes, el cuál se usará de plantilla.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    String query = "SELECT idPallet FROM pallet_lote WHERE rma = '" + cmbRMA_test.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        idPalletGlobal = mySqlDataReader["idPallet"].ToString();

                    }
                    mySqlDataReader.Close();

                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                    EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbRMA_test, dgvTest, btnCargarRMA_test, btnSearchRMAs_testIris, btnBuscarNDevolucion_test, btnAgrupar_test, pnlHojaEnBlanco_test, tbDescripcion_test, tbProveedor_test);
                    especificacionFamilia.Show();
                } 
            }
            else
            {
                DialogResult confirmacion = MessageBox.Show("¿Estás segura que quieres cancelar la creación del test en blanco?.",
                                "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if(confirmacion == DialogResult.Yes)
                {
                    pnlHojaEnBlanco_test.BackColor = Color.Gainsboro;
                    cmbRMA_test.Text = "";
                    btnCargarRMA_test.Enabled = true;
                    btnSearchRMAs_testIris.Enabled = true;
                    btnBuscarNDevolucion_test.Enabled = true;
                    btnAgrupar_test.Enabled = true;
                    dgvTest.AllowUserToAddRows = false;
                    dgvTest.Columns["cmmf_test"].ReadOnly = true;
                    dgvTest.Columns["refProducto_test"].ReadOnly = true;
                    test.actualizaDatosTest(dgvTest, cmbRMA_test.Text);
                    dgvTest.Rows.Clear();
                }
            }

            finHojaEnBlanco:
            if(error == 1)
            {
                MessageBox.Show("No puedes usar esta opción trabajando una hoja de ruta.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            buscarEntrada = true;
        }

        private void dgvTest_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            //Solo queremos utilizar está función cuando se trate de hoja en blanco
            if (cmbRMA_test.Text.Contains("HB-"))
            {
                dgvTest.Rows[e.RowIndex].Cells["contador_test"].Value = dgvTest.RowCount;
                dgvTest.Rows[e.RowIndex].Cells["fechaCompra_test"].Value = "N";
                dgvTest.Rows[e.RowIndex].Cells["unidades_test"].Value = "1";
                dgvTest.Rows[e.RowIndex].Cells["unidadesTotales_test"].Value = "1";
            }
        }

        //_________________________________________________FUNCIONES MOUSE HOVER____________________________________________________________________________
        private void pnlAdd_test_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Agregar nuevas líneas al test en curso (Mercancía sobrante)\n\nTeniendo líneas seleccionadas eliminadas se deshará la eliminación.", pnlAdd_test);
        }

        private void pnlDelete_test_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Eliminar líneas seleccionadas o remplazar líneas seleccionadas,\nSegún lo que se especifique.", pnlDelete_test);
        }

        private void pnlNoSeb_test_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Gestionar mercancía NO SEB.\n\n-Teniendo una línea eliminada seleccionada se marcará como remplazada, si no, como sobrante", pnlNoSeb_test);
        }

        private void pnlHojaEnBlanco_test_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Test en blanco", pnlHojaEnBlanco_test);
        }

        private void pnlMaestro_test_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Consultar artículos por descripción.\nIntroduciendo un fragmento de descripción mostrará sus datos", pnlMaestro_test);
        }

        private void pnlReimpresion_test_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Reimprimir etiquetas de las líneas seleccionadas.\nHabiendo un máximo de 10 por vez.", pnlReimpresion_test);
        }

        private void pnlMandarLineas_test_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Mandar todas las líneas seleccionadas a un pallet especificado, concluyendo a si su test.\n\n" +
                "-Si se elige un pallet de chatarra al que mandar las líneas solo dejará un máximo de 10 líneas por vez", pnlMandarLineas_test);
        }

        private void btnAgrupar_test_MouseHover(object sender, EventArgs e)
        {
            if (btnAgrupar_test.Tag.ToString() == "Agrupar")
            {
                toolTipGenerico.Show("Desagrupar el contenido de la tabla", btnAgrupar_test);
            }
            else
            {
                toolTipGenerico.Show("Agrupar el contenido de la tabla por CMMF, referencia y conclusión", btnAgrupar_test);
            }
        }

        private void btnRegistro_test_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Consultar histórico de artículos realizados el día de hoy", btnRegistro_test);
        }

        private void pnlTotalDestinos_consultarTest_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Consultar totales de artículos por destino del RMA activo.\n" +
                "Pudiendo especificar CMMF o referencia y cargando los totales por destino de ese arículo\n" +
                "presente en el RMA.", pnlTotalDestinos_consultarTest);
        }

        private void pnlAnularRMA_consultar_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Eliminar la entrada seleccionada del RMA permanentemente", pnlAnularRMA_consultar);
        }

        private void pnlAsignarRMA_consultarTest_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Asignar RMA final a un identificador temporal asignado a una hoja en blanco.", pnlAsignarRMA_consultarTest);
        }

        private void btnGuardarObservaciones_test_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Guardar la observación escrita para el RMA seleccionado", btnGuardarObservaciones_test);
        }

        private void pnlAsignaRMA_insertarCamion_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Asigna los RMA's seleccionados a un número de camión específico", pnlAsignaRMA_insertarCamion);
        }

        private void pnlModificarFechaEntrega_consultar_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Modificar la fecha de entrega del camión seleccionado", pnlModificarFechaEntrega_consultar);
        }

        private void pnlImprimirRMAs_consultar_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Imprimir todos los RMA's seleccionados en formato de test.\n\nIMPORTANTE: Solo se podrán seleccionar " +
                "RMA's con estado cerrado", pnlImprimirRMAs_consultar);
        }

        private void pnlGestionesAdicionales_test_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Añadir gestiones adicionales al RMA\nPegatinas, despaletizar, etc...", pnlGestionesAdicionales_test);
        }

        private void pnlImportarHojaRutaMM_insertarCamion_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Asignar al camión una hoja de ruta.\n\nActualmente solo con Media Markt y Portugal, " +
                "teniendo que llamarse de la siguiente forma:\n\n--Media Markt: Hoja de ruta V_______.(xlsx o xls)\n" +
                "--Portugal: SEB_Logistica ___________________ (lo que sea)\nIMPORTANTE, el excel tiene que tener la extensión " +
                ".xlsx, Portugal os pasa el excel en formato .xlsb, es necesario entrar y guardar como .xlsx o .xls", pnlImportarHojaRutaMM_insertarCamion);
        }

        private void pnlAgora_consultarTest_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Marcar el RMA como tratado por Ágora.\n\n(Si sale en verde es que ya está tratado.)", pnlAgora_consultarTest);
        }

        private void pnlExportarInfoPallet_consultarPallet_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Exportar la información del contenido del pallet seleccionado a formato Excel.\n\nIMPORTANTE: Solo puede seleccionarse uno.", pnlExportarInfoPallet_consultarPallet);
        }

        private void pnlHojaRuta_validar_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Selecciona un identificador de hoja de ruta.\nA todos los RMA's que pertenecen a dicha hoja de ruta se les asignará la información introducida.", pnlHojaRuta_validar);
        }

        private void tbNumCamion_test_MouseHover(object sender, EventArgs e)
        {
            if(tbNumCamion_test.BackColor == Color.FromArgb(249, 231, 159))
            {
                toolTipGenerico.Show("Haz doble click para ver la información de todas las entradas", tbNumCamion_test);
            }
            else
            {
                toolTipGenerico.Show("", tbNumCamion_test);
            }
        }

        private void tbDescripcion_test_MouseHover(object sender, EventArgs e)
        {
            if (tbDescripcion_test.BackColor == Color.FromArgb(249, 231, 159))
            {
                toolTipGenerico.Show("Haz doble click para ver la información de todas las entradas", tbDescripcion_test);
            }
            else
            {
                toolTipGenerico.Show("", tbDescripcion_test);
            }
        }

        private void tbDescripcion_vo_MouseHover(object sender, EventArgs e)
        {
            if (tbDescripcion_vo.BackColor == Color.FromArgb(249, 231, 159))
            {
                toolTipGenerico.Show("Haz doble click para ver la información de todas las entradas", tbDescripcion_vo);
            }
            else
            {
                toolTipGenerico.Show("", tbDescripcion_vo);
            }
        }

        private void tbCamion_consultarTest_MouseHover(object sender, EventArgs e)
        {
            if (tbCamion_consultarTest.BackColor == Color.FromArgb(249, 231, 159))
            {
                toolTipGenerico.Show("Haz doble click para ver la información de todas las entradas", tbCamion_consultarTest);
            }
            else
            {
                toolTipGenerico.Show("", tbCamion_consultarTest);
            }
        }

        private void pnlGuardarObservacionesLineas_acer_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Guarda todas las observaciones actuales.", pnlGuardarObservacionesLineas_acer);
        }

        private void pnlTraspasarRMAs_validar_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Transfiere todos los RMA's restantes del camión cargado a un camión a especificar.", pnlTraspasarRMAs_validar);
        }

        private void pnlHojaRuta_consultarRMA_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Muestra la relación de los RMA's cargados en la tabla actualmente con su hoja de ruta.", pnlHojaRuta_consultarRMA);
        }

        private void pnlGuardarDatos_consultar_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Guarda los campos número de albarán, fecha de abono, observaciones y moPed (Siempre y cuándo estén rellenos) de las líneas seleccionadas.", pnlGuardarDatos_consultar);
        }

        private void pnlReabrirPallet_consultarPallet_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Reabre el pallet seleccionado en la tabla.", pnlReabrirPallet_consultarPallet);
        }

        private void pnlMarcarNoAbonar_consultarTest_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Marca la línea seleccionada como NO ABONAR,\ntras especificar un motivo (Z5, Z7...)", pnlMarcarNoAbonar_consultarTest);
        }

        private void pnlGenerarExcel_parcel_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Generar documento excel con la información\nde Parcel, especificando filtros.", pnlGenerarExcel_parcel);
        }

        private void pnlGenerarExcelMKP_consultarVentaOnlineGeneral_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Generar documento excel con la información\ndel Market Place seleccionado en la tabla, especificando filtros.", pnlGenerarExcelMKP_consultarVentaOnlineGeneral);
        }

        private void pnlSalidaPallet_consultarPallet_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Marcar un pallet como que ha salido del almacén y establecer su fecha de salida (Especiales Asociación).", pnlSalidaPallet_consultarPallet);
        }

        private void pnlMarcarNoAbonado_consultarTest_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Marcar el RMA como \"No abonado\" para que test pueda volver a tratarlo.", pnlMarcarNoAbonado_consultarTest);
        }

        private void pnlExcelCamion_consultarPallet_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Generar Excel con los packing list de un camión.", pnlExcelCamion_consultarPallet);
        }

        private void pnlCambiarEntrada_consultarTest_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Cambiar la entrada de un artículo a una entrada distinta.", pnlCambiarEntrada_consultarTest);
        }

        private void pnlEliminarRMA_consultarRMA_MouseHover(object sender, EventArgs e)
        {
            toolTipGenerico.Show("Eliminar completamente un RMA permanentemente.", pnlEliminarRMA_consultarRMA);
        }

        //_____________________________________________________________________________________________________________________________

        private void pnlAnularRMA_consultar_Click(object sender, EventArgs e)
        {
            consultar.anularRMA(dgvConsultarLote, idUsuario);
        }

        private void btnGuardarObservaciones_test_Click(object sender, EventArgs e)
        {
            test.guardaObservaciones(tbObservaciones_test, cmbRMA_test, idUsuario);
        }

        private void pnlAsignarRMA_consultarTest_Click(object sender, EventArgs e)
        {
            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbRMA_consultarTest, int.Parse(cmbFechaEntrada_consultarTest.Text.Split('-')[1].Replace(" ", "")), "");
            especificacionFamilia.Show();
        }

        private void pnlAsignaRMA_insertarCamion_Click(object sender, EventArgs e)
        {
            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvInsertCamion);
            especificacionFamilia.Show();
        }

        private void btnGuardarObservaciones_vo_Click(object sender, EventArgs e)
        {
            test.guardaObservaciones(tbObservaciones_vo, cmbIdentificadorAmznMkp_vo, idUsuario);
        }

        private void btnGuardarObservaciones_parcel_Click(object sender, EventArgs e)
        {
            test.guardaObservaciones(tbObservaciones_parcel, cmbIdentificador_parcel, idUsuario);
        }

        private void pnlModificarFechaEntrega_consultar_Click(object sender, EventArgs e)
        {
            if (dgvConsultarCamion.SelectedRows.Count == 0)
            {
                MessageBox.Show("Es necesario seleccionar un camión.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if (dgvConsultarCamion.SelectedRows.Count > 1)
            {
                MessageBox.Show("Solo se puede seleccionar un camión, no se puede modificar más de uno a la vez.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvConsultarCamion);
                especificacionFamilia.Show();
            }
        }

        private void pnlImprimirRMAs_consultar_Click(object sender, EventArgs e)
        {
            /*
            MessageBox.Show("Hemos deshabilitado el botón temporalmente para no causaros más problemas, tras ir asegurándonos que imprimiendo " +
                "de la otra forma sale todo correctamente trabajaremos a fondo en esta opción.\n\nDisculpad las molestias :(",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            */
            
            int error = 0;

            
            String[] arrayRMAs = new String[1];

            if (dgvConsultarLote.SelectedRows.Count == 0)
            {
                error = 2; goto finCreaPDF;
            }

            foreach (DataGridViewRow row in dgvConsultarLote.SelectedRows)
            {
                if (row.Cells["consultar_estado"].Value.ToString() != "Cerrado" && row.Cells["consultar_estado"].Value.ToString() != "Abonado")
                {
                    error = 1; goto finCreaPDF;
                }
            }

            /*
            for (int i = 0; i < dgvConsultarLote.SelectedRows.Count; i++)
            {
                arrayRMAs[i] = dgvConsultarLote.SelectedRows[i].Cells["consultar_rma"].Value.ToString();
            }

            DialogResult confirm = DialogResult.Yes;

            if (arrayRMAs.Length > 1)
            {
                confirm = MessageBox.Show("Si has seleccionado un RMA que ocupe más de dos páginas su impresión, es muy probable que los RMA's salgan descolocados.\n¿Desea continuar igualmente?.",
                               "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            }
            */

            tab_consultar.Cursor = Cursors.WaitCursor;

            DirectoryInfo directoryInfo = new DirectoryInfo(Directory.GetCurrentDirectory() + "\\Resources\\RMAs\\RMAs_agrupados");
            FileInfo[] files = directoryInfo.GetFiles();
            foreach (FileInfo file in files)
            {
                file.Delete();
            }

            foreach (DataGridViewRow row in dgvConsultarLote.SelectedRows)
            {
                cmbRMA_consultarTest.Text = row.Cells["consultar_rma"].Value.ToString();
                tbNDevolucion_consultarTest.Text = "";

                blockCmbIndexChanged = true;
                consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 2, 0);

                arrayRMAs[0] = cmbRMA_consultarTest.Text;

                GeneraExcel generaExcel = new GeneraExcel(tbObservaciones_consultarTest, tbObservacionesTest_consultarTest,
                cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest);
                generaExcel.genera_excel(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest,
                    cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest,
                    dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, arrayRMAs, 1);
                blockCmbIndexChanged = false;
            }

            tab_consultar.Cursor = Cursors.Default;

            MessageBox.Show("PDF's generados correctamente.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            Process process = new Process();
            process.StartInfo.FileName = Directory.GetCurrentDirectory() + "\\Resources\\RMAs\\RMAs_agrupados";
            process.Start();

        finCreaPDF:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Solo puedes seleccionar para imprimir RMA's cerrados.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 2:
                    MessageBox.Show("No has seleccionado ninguna línea.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }
        
        private void pnlGestionesAdicionales_test_Click(object sender, EventArgs e)
        {
            if (cmbRMA_test.Text != "")
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbRMA_test, idUsuario);
                especificacionFamilia.Show();
            }
            else
            {
                MessageBox.Show("No has seleccionado ningún RMA.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        
        private void pnlGestionesAdicionales_ventaOnline_Click(object sender, EventArgs e)
        {
            if (cmbIdentificadorAmznMkp_vo.Text != "")
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbIdentificadorAmznMkp_vo, idUsuario);
                especificacionFamilia.Show();
            }
            else
            {
                MessageBox.Show("No has seleccionado ningún RMA.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void pnlGestionesAdicionales_limpieza_Click(object sender, EventArgs e)
        {
            if (tbCodigoBarras_limpieza.Text != "")
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(tbCodigoBarras_limpieza, idUsuario);
                especificacionFamilia.Show();
            }
            else
            {
                MessageBox.Show("No se está realizando la limpieza de ningún pallet actualmente. Por favor, cargue un pallet.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void pnlGestionesAdicionales_acer_Click(object sender, EventArgs e)
        {
            if (cmbIdentificador_acer.Text != "")
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbIdentificador_acer, idUsuario);
                especificacionFamilia.Show();
            }
            else
            {
                MessageBox.Show("No has seleccionado ningún RMA.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void pnlGestionesAdicionales_roturas_Click(object sender, EventArgs e)
        {
            Panel pnl = (Panel)sender;
           
            if(pnl.Name == "pnlGestionesAdicionales_roturas")
            {
                if (cmbIdentificador_roturas.Text != "")
                {
                    EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbIdentificador_roturas, idUsuario);
                    especificacionFamilia.Show();
                }
                else
                {
                    MessageBox.Show("No has seleccionado ningún RMA.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                if (cmbIdentificador_dtc.Text != "")
                {
                    EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbIdentificador_dtc, idUsuario);
                    especificacionFamilia.Show();
                }
                else
                {
                    MessageBox.Show("No has seleccionado ningún RMA.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void btnBuscar_consultarGestionAdicional_Click(object sender, EventArgs e)
        {
            String whereQuery = "";

            if(tbRMA_consultarGestionAdicional.Text != "")
            {
                whereQuery += " AND rma = '" + tbRMA_consultarGestionAdicional.Text + "'";
            }

            if (cmbGestion_consultarGestionAdicional.Text != "")
            {
                whereQuery += " AND gestion = '" + cmbGestion_consultarGestionAdicional.Text + "'";
            }

            if (tbUsuario_consultarGestionAdicional.Text != "")
            {
                whereQuery += " AND idUsuario = '" + tbUsuario_consultarGestionAdicional.Text + "'";
            }

            if(cbCampana_consultarGestionAdicional.Checked == true)
            {
                whereQuery += " AND campana = '" + cmbCampana_consultarGestionAdicional.Text + "'";
            }

            if(cbFecha_consultarGestionAdicional.Checked == true)
            {
                whereQuery += " AND fechaRegistro >= '" + dtpFechaDesde_consultarGestionAdicional.Text + "' AND fechaRegistro <= '" + dtpFechaHasta_consultarGestionAdicional.Text + "'";
            }

            consultar.cargaGestionAdicional(dgvGestionAdicional, whereQuery);
        }

        private void pnlControlGestion_consultarGestionAdicional_Click(object sender, EventArgs e)
        {
            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbGestion_consultarGestionAdicional, idUsuario);
            especificacionFamilia.Show();
        }

        private void pnlImportarHojaRutaMM_insertarCamion_Click(object sender, EventArgs e)
        {
            AbrirArchivo abrirArchivo = new AbrirArchivo(idUsuario, 1, tbNCamion, dtpFechaPedido, cmb_transporte);
            abrirArchivo.Show();
        }

        private void pnlHojaRuta_validar_Click(object sender, EventArgs e)
        {
            if(cmbNumCamion_validar.Text == "" && dgv_validar.RowCount == 0)
            {
                MessageBox.Show("Es necesario tener cargar la información de un camión para asignar una hoja de ruta.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbNumCamion_validar, dgv_validar, 1);
                especificacionFamilia.Show();
            }
        }

        private void btnPreguntasTest_Click(object sender, EventArgs e)
        {
            HistoricoArticulos historicoArticulos = new HistoricoArticulos(idUsuario, 1);
            historicoArticulos.Show();
        }

        private void cbFechaTest_consultar_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaTest_consultar.Checked == true)
            {
                dtpFechaTest_consultar.Enabled = true;
            }
            else
            {
                dtpFechaTest_consultar.Enabled = false;
            }
        }

        private void btnAgora_consultarTest_Click(object sender, EventArgs e)
        {
            btnAgora_consultarTest.Tag = "agora";
            btnAgrupar_consultarTest.Tag = "Agora";
            blockCmbIndexChanged = true;

            consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 2, 0);

            blockCmbIndexChanged = false;
        }

        private void cbFechaAbono_consultar_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaAbono_consultar.Checked == true)
            {
                dtpFechaAbono_consultar.Enabled = true;
            }
            else
            {
                dtpFechaAbono_consultar.Enabled = false;
            }
        }

        private void cmbPallet_apartado_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                test.cargaDgvApartado(dgvApartado, cmbPallet_apartado, tbArticulo_apartado);
            }
        }

        private void tbArticulo_apartado_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                test.cargaArticuloApartado(dgvApartado, tbArticulo_apartado, tbPalletFinal_apartado);
            }
        }

        private void btnBuscarArticulo_apartado_Click(object sender, EventArgs e)
        {
            test.cargaArticuloApartado(dgvApartado, tbArticulo_apartado, tbPalletFinal_apartado);
        }

        private void btnPalletFinal_apartado_Click(object sender, EventArgs e)
        {
            test.reintegraApartadoAutomatico(dgvApartado, cmbPallet_apartado, tbArticulo_apartado, tbPalletFinal_apartado, idUsuario);
        }

        private void tbPalletFinal_apartado_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                test.reintegraApartadoAutomatico(dgvApartado, cmbPallet_apartado, tbArticulo_apartado, tbPalletFinal_apartado, idUsuario);
            }
        }

        private void pnlAgora_consultarTest_Click(object sender, EventArgs e)
        {
            consultar.introduceAgora(cmbRMA_consultarTest, pnlAgora_consultarTest);
        }

        private void cbAgora_consultar_CheckedChanged(object sender, EventArgs e)
        {
            if(cbAgora_consultar.Checked == true)
            {
                pnlAgora_consultar.Enabled = true;

                if(pnlAgora_consultar.Tag.ToString() == "desactivado")
                {
                    pnlAgora_consultar.BackColor = Color.LightCoral;
                }
                else
                {
                    pnlAgora_consultar.BackColor = Color.LightGreen;
                }
            }
            else
            {
                pnlAgora_consultar.Enabled = false;
                pnlAgora_consultar.BackColor = Color.LightGray;
            }
        }

        private void pnlAgora_consultar_Click(object sender, EventArgs e)
        {
            if(pnlAgora_consultar.BackColor == Color.LightGreen)
            {
                pnlAgora_consultar.BackColor = Color.LightCoral;
                pnlAgora_consultar.Tag = "desactivado";
            }
            else
            {
                pnlAgora_consultar.BackColor = Color.LightGreen;
                pnlAgora_consultar.Tag = "activado";
            }
        }

        private void pnlActualizarMaestro_config_Click(object sender, EventArgs e)
        {
            DialogResult confirmar = MessageBox.Show("IMPORTANTE: Para importar el fichero maestro tiene que existir un Excel en la siguiente ruta:\n" + Directory.GetCurrentDirectory() +
                "\\excel\\ que se llame maestro.xlsx.\n\nEste proceso puede tardar varios minutos, ¿Deseas continuar?",
                                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if (confirmar == DialogResult.Yes)
            {
                this.Cursor = Cursors.WaitCursor;

                ReadExcel readExcel = new ReadExcel(idUsuario);
                //readExcel.actualizaStatusEntreDosTablas();
                readExcel.actualizaMaestro();
                //readExcel.actualizaFamilias();

                this.Cursor = Cursors.Default;
            }
        }

        private void btnCerrarCamion_validar_Click(object sender, EventArgs e)
        {
            DialogResult confirmar = MessageBox.Show("¿Estás seguro de que quieres cerrar el camión?\n\nMarcando toda la mercancía restante como que no ha llegado.",
                                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if (confirmar == DialogResult.Yes)
            {
                validar.cerrarCamionDefinitivamente(dgv_validar, idUsuario, cmbNumCamion_validar, lbl_empresa_transporte, lbl_fecha_llegada);
            }
        }

        private void pnlExportarInfoPallet_consultarPallet_Click(object sender, EventArgs e)
        {
            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgv_consultarPallet, "");
            especificacionFamilia.Show();
        }

        private void btnCambiarRMA_consultarTest_Click(object sender, EventArgs e)
        {
            int error = 0;

            if (btnAgrupar_consultarTest.Tag.ToString() != "Desagrupar")
            {
                error = 2; goto finCambiarRMA;
            }

            if (dgvConsultarTest.SelectedRows.Count == 0)
            {
                error = 1; goto finCambiarRMA;
            }

            int numEntrada = 0;

            if (dgvConsultarTest.Columns["numEntrada_consultarTest"].Visible == true)
            {
                foreach (DataGridViewRow row in dgvConsultarTest.SelectedRows)
                {
                    if (numEntrada == 0)
                    {
                        numEntrada = int.Parse(row.Cells["numEntrada_consultarTest"].Value.ToString());
                    }

                    if(numEntrada != int.Parse(row.Cells["numEntrada_consultarTest"].Value.ToString()))
                    {
                        error = 3; goto finCambiarRMA;
                    }
                }
            }
            else
            {
                numEntrada = 1;
            }

            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvConsultarTest, cmbRMA_consultarTest, idUsuario, numEntrada);
            especificacionFamilia.Show();

        finCambiarRMA:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha seleccionado ninguna línea.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 2:
                    MessageBox.Show("Solo se puede usar esta función con la vista agrupada o la vista de Ágora.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("Se han seleccionado líneas que contienen distintos números de entrada. Por favor, seleccione solo líneas pertenecientes a una misma entrada.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }

            
        }

        private void btnBuscarArticulo_limpieza_Click(object sender, EventArgs e)
        {
            test.cargaArticuloLimpieza(dgvLimpieza, tbArticulo_limpieza);
        }

        private void pnlValidarVarios_validar_Click(object sender, EventArgs e)
        {
            if (dgv_validar.SelectedRows.Count == 0)
            {
                MessageBox.Show("Es necesario tener mínimo una línea seleccionada para usar esta opción.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbNumCamion_validar, dgv_validar, 2);
                especificacionFamilia.Show();
            }
        }

        private void pnlCambiarPallet_consultarTest_Click(object sender, EventArgs e)
        {
            if (dgvConsultarTest.SelectedRows.Count == 0)
            {
                MessageBox.Show("Es necesario seleccionar un artículo el cual cambiar de pallet.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if (btnAgrupar_consultarTest.Tag.ToString() != "Desagrupar")
            {
                MessageBox.Show("Esta opción solo se puede usar teniendo el RMA desagrupado.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvConsultarTest, 1);
                especificacionFamilia.Show();
            }
        }

        private void pnlMandarLineas_apartado_Click(object sender, EventArgs e)
        {
            int error = 0;
            String query = "", conclusionFinal = ""; ;

            if (dgvApartado.SelectedRows.Count == 0)
            {
                error = 1; goto finMandarLineas;
            }
            else if (dgvApartado.SelectedRows.Count > 10)
            {
                error = 2; goto finMandarLineas;
            }

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            foreach (DataGridViewRow row in dgvApartado.SelectedRows)
            {
                query = "SELECT conclusionFinal FROM linea_test_productos " +
                    "WHERE idTest_linea = '" + row.Cells["id_apartado"].Value.ToString() + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    if (conclusionFinal == "")
                    {
                        conclusionFinal = mySqlDataReader["conclusionFinal"].ToString();
                    }

                    if (conclusionFinal != mySqlDataReader["conclusionFinal"].ToString())
                    {
                        mySqlDataReader.Close();
                        error = 3; goto finMandarLineas;
                    }
                }
                mySqlDataReader.Close();
            }

            CrearPallet crearPallet = new CrearPallet(dgvApartado, conclusionFinal, cmbPallet_apartado, idUsuario);
            crearPallet.Show();

            finMandarLineas:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha seleccionado ninguna línea.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 2:
                    MessageBox.Show("Se han seleccionado más de 10 líneas, solo puedes realizar esta operación con un máximo de 10 líneas.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 3:
                    MessageBox.Show("Todos los artículos seleccionados tienen que tener la misma conclusion final, para mandar todos al mismo tipo de pallet.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void btnBuscar_produccion_Click(object sender, EventArgs e)
        {
            tbObservaciones_produccion.Text = "";

            consultar.cargaProduccion(dgvProduccion, cmbUsuario_produccion, dtpFecha_produccion.Text, tbTotalCh_produccion,
                        tbTotalC_produccion, tbTotalPnt_produccion, tbTotalPbt_produccion, tbTotalPb_produccion, tbTotalPa_produccion, tbTotalPpa_produccion,
                        tbTotalSt_produccion, tbTotalIst_produccion, tbTotal_produccion, tbObservaciones_produccion);
        }

        private void tbNumCamion_test_DoubleClick(object sender, EventArgs e)
        {
            if (tbNumCamion_test.BackColor == Color.FromArgb(249, 231, 159))
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbRMA_test.Text);
                especificacionFamilia.Show();
            }
        }

        private void tbDescripcion_test_DoubleClick(object sender, EventArgs e)
        {
            if (tbDescripcion_test.BackColor == Color.FromArgb(249, 231, 159))
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbRMA_test.Text);
                especificacionFamilia.Show();
            }
        }

        private void cbFecha_consultarNoSeb_CheckedChanged(object sender, EventArgs e)
        {
            if(dtpFechaDesde_consultarNoSeb.Enabled == true)
            {
                dtpFechaDesde_consultarNoSeb.Enabled = false;
                dtpFechaHasta_consultarNoSeb.Enabled = false;
            }
            else
            {
                dtpFechaDesde_consultarNoSeb.Enabled = true;
                dtpFechaHasta_consultarNoSeb.Enabled = true;
            }
        }

        private void pnlEditar_consultarNoSeb_Click(object sender, EventArgs e)
        {
            DialogResult confirm = MessageBox.Show("¿Estás segura de que quieres modificar la mercancía no Seb seleccionada?",
                        "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if(confirm == DialogResult.Yes)
            {
                consultar.editarNoSeb(dgvConsultarNoSeb);
            }
        }

        private void tbDescripcion_vo_DoubleClick(object sender, EventArgs e)
        {
            if (tbDescripcion_vo.BackColor == Color.FromArgb(249, 231, 159))
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbIdentificadorAmznMkp_vo.Text);
                especificacionFamilia.Show();
            }
        }

        private void tbCamion_consultarTest_DoubleClick(object sender, EventArgs e)
        {
            if (tbCamion_consultarTest.BackColor == Color.FromArgb(249, 231, 159))
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbRMA_consultarTest.Text);
                especificacionFamilia.Show();
            }
        }

        private void btnBuscarCabeceras_consultarParcel_Click(object sender, EventArgs e)
        {
            String whereQuery = "";

            if(tbNumSitelicon_consultarParcel.Text != "")
            {
                whereQuery += " AND numSitelicon LIKE '%" + tbNumSitelicon_consultarParcel.Text + "%'";
            }

            if(tbCliente_consultarParcel.Text != "")
            { 
                whereQuery += " AND nombreCliente LIKE '%" + tbCliente_consultarParcel.Text + "%'";
            }

            if (cmbEstado_consultarParcel.Text != "")
            {
                switch (cmbEstado_consultarParcel.Text)
                {
                    case "Pendiente":
                        whereQuery += " AND (llegada = 'No' AND cerrado = 'No')";
                        break;
                    case "Cerrado":
                        whereQuery += " AND (llegada = 'Si' AND cerrado = 'Si' AND abonado = 'No')";
                        break;
                    case "En almacen":
                        whereQuery += " AND  (llegada = 'Si' AND cerrado = 'No')";
                        break;
                    case "Abonado":
                        whereQuery += " AND  (abonado = 'Si')";
                        break;
                }
            }

            if(cbFechaEntrada_consultarParcel.Checked == true)
            {
                whereQuery += " AND fechaEntrada >= '" + dtpFechaDesde_consultarParcel.Text + "' AND fechaEntrada <= '" + dtpFechaHasta_consultarParcel.Text + "'";
            }
            else if (cbFechaAbono_consultarParcel.Checked == true)
            {
                whereQuery += " AND fechaAbono >= '" + dtpFechaDesde_consultarParcel.Text + "' AND fechaAbono <= '" + dtpFechaHasta_consultarParcel.Text + "'";
            }

            if (cbAutorizadoSi_consultarParcel.Checked == true && cbAutorizadoNo_consultarParcel.Checked == false)
            {
                whereQuery += " AND autorizado = 'S'";
            }
            else if(cbAutorizadoSi_consultarParcel.Checked == false && cbAutorizadoNo_consultarParcel.Checked == true)
            {
                whereQuery += " AND autorizado = 'N'";
            }

            consultar.cargaCabecerasParcel(dgvConsultarCabecerasParcel, whereQuery);
        }

        private void cbFechaEntrada_consultarParcel_CheckedChanged(object sender, EventArgs e)
        {
            if(cbFechaEntrada_consultarParcel.Checked == true)
            {
                cbFechaAbono_consultarParcel.Checked = false;
                dtpFechaDesde_consultarParcel.Enabled = true;
                dtpFechaHasta_consultarParcel.Enabled = true;
            }
            else
            {
                dtpFechaDesde_consultarParcel.Enabled = false;
                dtpFechaHasta_consultarParcel.Enabled = false;
            }
        }

        private void cbFechaAbono_consultarParcel_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaAbono_consultarParcel.Checked == true)
            {
                cbFechaEntrada_consultarParcel.Checked = false;
                dtpFechaDesde_consultarParcel.Enabled = true;
                dtpFechaHasta_consultarParcel.Enabled = true;
            }
            else
            {
                dtpFechaDesde_consultarParcel.Enabled = false;
                dtpFechaHasta_consultarParcel.Enabled = false;
            }
        }

        private void dgvConsultarCabecerasParcel_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            consultar.cargaParcel(dgvConsultarParcel, tbObservaciones_consultarParcel, tbFechaEntrada_consultarParcel, dgvConsultarCabecerasParcel.Rows[e.RowIndex].Cells["numSitelicon_consultarParcel"].Value.ToString(), tbManipulador_consultarParcel);

            tbNumSitelicon_consultarLineasParcel.Text = dgvConsultarCabecerasParcel.Rows[e.RowIndex].Cells["numSitelicon_consultarParcel"].Value.ToString();
            pnlDetalles_consultarParcel.Visible = true;
            pnlParcel_consultarParcel.Visible = false;
        }

        private void btnAtras_consultarParcel_Click(object sender, EventArgs e)
        {
            pnlDetalles_consultarParcel.Visible = false;
            pnlParcel_consultarParcel.Visible = true;
        }

        private void cmbIdentificador_acer_SelectedIndexChanged(object sender, EventArgs e)
        {
            test.cargaPalletsIdentificadorAcer(cmbIdentificador_acer.Text, lblPallet_acer, cmbPallet_acer, btnBuscar_acer, tbObservaciones_acer, lblProcedencia_acer);
        }

        private String palletAcerAux = "";

        private void btnBuscar_acer_Click(object sender, EventArgs e)
        {
            if(dgvAcer.RowCount != 0)
            {
                test.guardaObservacionesAcer(dgvAcer, cmbIdentificador_acer.Text, palletAcerAux);
            }

            test.cargaDgvAcer(cmbIdentificador_acer.Text, cmbPallet_acer.Text, dgvAcer, lblNumPunteadas_acer);
            palletAcerAux = cmbPallet_acer.Text;
        }

        private void dgvAcer_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            test.realizaAcer(dgvAcer, e, cmbIdentificador_acer.Text, cmbPallet_acer.Text, cmbPalletDestino_acer.Text, pnlDespuntear_acer, idUsuario);
        }

        private void pnlDespuntear_acer_Click(object sender, EventArgs e)
        {
            System.Drawing.Color color;
            if (pnlDespuntear_acer.BackColor == Color.LightCoral)
            {
                color = Color.LightCoral;
                pnlDespuntear_acer.BackColor = Color.LightGray;
            }
            else
            {
                color = Color.White;
                pnlDespuntear_acer.BackColor = Color.LightCoral;                
            }

            foreach (DataGridViewColumn column in dgvAcer.Columns)
            {
                column.DefaultCellStyle.BackColor = color;
            }
        }

        private void btnGuardarObservaciones_acer_Click(object sender, EventArgs e)
        {
            test.guardaObservacionesAcer(cmbIdentificador_acer.Text, tbObservaciones_acer.Text);
        }

        private void dgvCabeceras_consultarAcer_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            pnlLineasAcer_consultarAcer.Visible = true;
            pnlCabecerasAcer_consultarAcer.Visible = false;
            String rma = dgvCabeceras_consultarAcer.Rows[e.RowIndex].Cells["rma_consultarAcer"].Value.ToString();

            if(dgvCabeceras_consultarAcer.Rows[e.RowIndex].Cells["fechaAbono_consultarAcer"].Value.ToString() != "")
            {
                btnAbonar_consultarAcer.Visible = false;
            }
            else
            {
                btnAbonar_consultarAcer.Visible = true;
            }

            consultar.cargarLineasConsultarAcer(rma, dgvLineas_consultarAcer, tbRMALineas_consultarAcer, cmbPalletLineas_consultarAcer, lblTipo_consultarAcer);
        }

        private void btnAtras_consultarAcer_Click(object sender, EventArgs e)
        {
            pnlCabecerasAcer_consultarAcer.Visible = true;
            pnlLineasAcer_consultarAcer.Visible = false;
        }

        private void cbFechaEntrada_consultarAcer_CheckedChanged(object sender, EventArgs e)
        {
            if(cbFechaEntrada_consultarAcer.Checked == true)
            {
                cbFechaAbono_consultarAcer.Checked = false;
                dtpFechaEntrada_consultarAcer.Enabled = true;
                dtpFechaHasta_consultarAcer.Enabled = true;
            }
            else
            {
                dtpFechaEntrada_consultarAcer.Enabled = false;
                dtpFechaHasta_consultarAcer.Enabled = false;
            }
        }

        private void cbFechaAbono_consultarAcer_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaAbono_consultarAcer.Checked == true)
            {
                cbFechaEntrada_consultarAcer.Checked = false;
                dtpFechaEntrada_consultarAcer.Enabled = true;
                dtpFechaHasta_consultarAcer.Enabled = true;
            }
            else
            {
                dtpFechaEntrada_consultarAcer.Enabled = false;
                dtpFechaHasta_consultarAcer.Enabled = false;
            }
        }

        private void btnBuscar_consultarAcer_Click(object sender, EventArgs e)
        {
            String whereQuery = "";

            if(tbRMA_consultarAcer.Text != "")
            {
                whereQuery += " AND rma LIKE '%" + tbRMA_consultarAcer.Text + "%'";
            }

            if(cmbEstado_consultarAcer.Text != "")
            {
                int estado = 0;
                if(cmbEstado_consultarAcer.Text == "Cerrado")
                {
                    estado = 1;
                }

                whereQuery += " AND test = '" + estado + "'";
            }

            if(cbFechaEntrada_consultarAcer.Checked == true)
            {
                whereQuery += " AND (fechaEntrega >= '" + dtpFechaEntrada_consultarAcer.Text + "' AND fechaEntrega <= '" + dtpFechaHasta_consultarAcer.Text + "')";
            }
            else if (cbFechaAbono_consultarAcer.Checked == true)
            {
                whereQuery += " AND (fechaAbono >= '" + dtpFechaEntrada_consultarAcer.Text + "' AND fechaAbono <= '" + dtpFechaHasta_consultarAcer.Text + "')";
            }

            consultar.cargaCabecerasAcer(dgvCabeceras_consultarAcer, whereQuery);
        }

        private void btnBuscarLineas_consultarAcer_Click(object sender, EventArgs e)
        {
            dgvLineas_consultarAcer.Rows.Clear();
            String whereQuery = "";

            if(cmbPalletLineas_consultarAcer.Text != "")
            {
                whereQuery = " AND lineas_acer.pallet = '" + cmbPalletLineas_consultarAcer.Text + "'";
            }

            consultar.buscarLineasConsultarAcer(tbRMALineas_consultarAcer.Text, dgvLineas_consultarAcer, whereQuery);
        }

        private void cmbPalletDestinoB_limpieza_DrawItem(object sender, DrawItemEventArgs e)
        {
            funcionDrawItemCompartida(sender, e);
        }

        private void cmbPalletDestinoB_limpieza_SelectedIndexChanged(object sender, EventArgs e)
        {
            index = cmbPalletDestinoB_limpieza.SelectedIndex;
            dgvLimpieza.Focus();
        }

        private void cmbPalletDestinoRe_limpieza_DrawItem(object sender, DrawItemEventArgs e)
        {
            funcionDrawItemCompartida(sender, e);
        }

        private void cmbPalletDestinoRe_limpieza_SelectedIndexChanged(object sender, EventArgs e)
        {
            index = cmbPalletDestinoRe_limpieza.SelectedIndex;
            dgvLimpieza.Focus();
        }

        private void cmbPalletDestino_acer_DrawItem(object sender, DrawItemEventArgs e)
        {
            funcionDrawItemCompartida(sender, e);
        }

        private void cmbPalletDestino_acer_SelectedIndexChanged(object sender, EventArgs e)
        {
            index = cmbPalletDestino_acer.SelectedIndex;
            dgvAcer.Focus();
        }

        private void funcionDrawItemCompartida(object sender, DrawItemEventArgs e)
        {
            ComboBox combo;

            try
            {
                combo = (ComboBox)sender;


                if (e.Index != index)
                {
                    e.DrawBackground();
                }

                Pallet pdt = (Pallet)combo.Items[e.Index];

                Brush brush = new SolidBrush(pdt.ColorPallet);

                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                e.Graphics.DrawString(pdt.NombrePallet, combo.Font, brush, e.Bounds.X, e.Bounds.Y);
            }
            catch (Exception) { }
        }

        private void btnRegistro_limpieza_Click(object sender, EventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(idUsuario);
            crearPallet.Show();
        }

        private void pnlGuardarObservacionesLineas_acer_Click(object sender, EventArgs e)
        {
            if (cmbIdentificador_acer.Text == "")
            {
                MessageBox.Show("No se ha seleccionado ningún RMA/identificador en el desplegable.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if (cmbPallet_acer.Text == "")
            {
                MessageBox.Show("No se ha especificado ningún pallet asociado al RMA seleccionado.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if(dgvAcer.RowCount == 0)
            {
                MessageBox.Show("No se ha cargado el contenido del pallet.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                test.guardaObservacionesAcer(dgvAcer, cmbIdentificador_acer.Text, cmbPallet_acer.Text);
                MessageBox.Show("Observaciones actualizadas correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void pnlTraspasarRMAs_validar_Click(object sender, EventArgs e)
        {
            if(cmbNumCamion_validar.Text == "")
            {
                MessageBox.Show("No se ha seleccionado ningún camión en el desplegable.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if(dgv_validar.RowCount == 0)
            {
                MessageBox.Show("No se ha cargado ninguna línea, recuerda que solo se traspasaran los RMA's que aparecen cargados en la tabla.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(cmbNumCamion_validar, dgv_validar, idUsuario, "");
                especificacionFamilia.Show();
            }
        }

        private void btnBuscar_consultarLimpieza_Click(object sender, EventArgs e)
        {
            consultar.revisaFiltrosConsultarLimpieza(dgvConsultarLimpieza, tbIdArticulo_consultarLimpieza, tbRMA_consultarLimpieza,
            cmbConclusion_consultarLimpieza, cmbUsuario_consultarLimpieza, tbNombrePallet_consultarLimpieza, dtpFechaDesde_consultarLimpieza, dtpFechaHasta_consultarLimpieza);
        }

        private void cbFecha_consultarLimpieza_CheckedChanged(object sender, EventArgs e)
        {
            if(dtpFechaDesde_consultarLimpieza.Enabled == true)
            {
                dtpFechaDesde_consultarLimpieza.Enabled = false;
                dtpFechaHasta_consultarLimpieza.Enabled = false;
            }
            else
            {
                dtpFechaDesde_consultarLimpieza.Enabled = true;
                dtpFechaHasta_consultarLimpieza.Enabled = true;
            }
        }

        private void dgvTest_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                String familia = dgvTest.Rows[e.RowIndex].Cells["familia_test"].Value.ToString();
                String[] familiaSplit = familia.Split('.');
                int idFamilia = int.Parse(familiaSplit[0]);

                String idProducto = dgvTest.Rows[e.RowIndex].Cells["id_test"].Value.ToString();

                //Si está tratando un RMA de Worten Portugal mostraemos los WO sin asignar
                if (e.ColumnIndex == dgvTest.Columns["woPortugal_test"].Index)
                {
                    SearchRMA searchRMA = new SearchRMA(idUsuario, dgvTest, cmbRMA_test.Text, e);
                    searchRMA.ShowDialog();
                }
                //Comprobamos que la línea doble clicada no tenga el test realizado ni esté eliminada.
                else if (dgvTest.Rows[e.RowIndex].Cells["test_test"].Style.BackColor != Color.FromArgb(255, 40, 180, 99))
                {
                    if (dgvTest.Rows[e.RowIndex].Cells["conclusion_test"].Style.BackColor != Color.FromArgb(255, 245, 183, 177))
                    {
                        if (test.pausaTest(idProducto, idFamilia, "", inicio.ToString()))
                        {
                            foreach (DataGridViewCell cell in dgvTest.Rows[e.RowIndex].Cells)
                            {
                                if (dgvTest.Rows[e.RowIndex].Cells["test_test"] != cell)
                                {
                                    cell.Style.BackColor = Color.FromArgb(237, 187, 153);
                                    cell.Style.SelectionBackColor = Color.FromArgb(235, 152, 78);
                                    cell.Style.SelectionForeColor = Color.Black;
                                }
                            }
                        }

                        /* Antes solo  poníamos en pausa si estaba desagrupado, ahora no, ahora con guardar el tiempo que tarda para uno nos vale para saber el total
                         * 
                         * 
                        //Si el test está agrupado no pondremos en pausa, solo pintaremos la fila de naranja, debido a que algunas usan la opción para marcar por dónde van
                        if (btnAgrupar_test.Tag.ToString() == "Agrupar")
                        {
                            foreach (DataGridViewCell cell in dgvTest.Rows[e.RowIndex].Cells)
                            {
                                if (dgvTest.Rows[e.RowIndex].Cells["test_test"] != cell)
                                {
                                    cell.Style.BackColor = Color.FromArgb(237, 187, 153);
                                    cell.Style.SelectionBackColor = Color.FromArgb(235, 152, 78);
                                    cell.Style.SelectionForeColor = Color.Black;
                                }
                            }
                        }
                        else
                        {
                            if (test.pausaTest(idProducto, idFamilia, "", inicio.ToString()))
                        {
                            foreach (DataGridViewCell cell in dgvTest.Rows[e.RowIndex].Cells)
                            {
                                if (dgvTest.Rows[e.RowIndex].Cells["test_test"] != cell)
                                {
                                    cell.Style.BackColor = Color.FromArgb(237, 187, 153);
                                    cell.Style.SelectionBackColor = Color.FromArgb(235, 152, 78);
                                    cell.Style.SelectionForeColor = Color.Black;
                                }
                            }
                        }
                        }
                        */
                    }
                    else
                    {
                        MessageBox.Show("No se puede poner en pausa debido a que esta línea ha sido eliminada.",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                else
                {
                    MessageBox.Show("No se puede poner en pausa debido a que tiene el test realizado.",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (NullReferenceException) { }
            catch (ArgumentOutOfRangeException) { }
        }

        private void dgvAmznMkp_vo_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            int idFamilia = 0, error = 0;
            String idProducto = "";

            try
            {
                try
                {
                    if (dgvAmznMkp_vo.Rows[e.RowIndex].Cells["cmmf_vo"].Value.ToString() == "" || dgvAmznMkp_vo.Rows[e.RowIndex].Cells["referencia_vo"].Value.ToString() == "")
                    {
                        error = 1; goto finPausa;
                    }

                    String familia = dgvAmznMkp_vo.Rows[e.RowIndex].Cells["familia_vo"].Value.ToString();
                    String[] familiaSplit = familia.Split('.');
                    idFamilia = int.Parse(familiaSplit[0]);
                }
                catch (NullReferenceException)
                {
                    error = 1; goto finPausa;
                }
                catch (FormatException) { }

                //En venta online muchas veces añaden la mercancía sobre la marcha, debido a que la mayoría de las veces es mercancía no documentada, que hasta
                //que no la abren no saben que viene. Por lo que si no tiene id asociado crearemos un id temporal juntando el id de usuario haciendo el test junto con el número de la fila.
                try
                {
                    idProducto = dgvAmznMkp_vo.Rows[e.RowIndex].Cells["id_vo"].Value.ToString();
                }
                catch (NullReferenceException)
                {
                    idProducto = idUsuario + "." + e.RowIndex;
                }
                
                //Comprobamos que la línea doble clicada no tenga el test realizado ni esté eliminada.
                if (dgvAmznMkp_vo.Rows[e.RowIndex].Cells["test_vo"].Style.BackColor != Color.FromArgb(255, 40, 180, 99))
                {
                    if (dgvAmznMkp_vo.Rows[e.RowIndex].Cells["conclusion_vo"].Style.BackColor != Color.FromArgb(255, 245, 183, 177))
                    {
                        if (test.pausaTest(idProducto, 0, "", inicio.ToString()))
                        {
                            foreach (DataGridViewCell cell in dgvAmznMkp_vo.Rows[e.RowIndex].Cells)
                            {
                                if (dgvAmznMkp_vo.Rows[e.RowIndex].Cells["test_vo"] != cell)
                                {
                                    cell.Style.BackColor = Color.FromArgb(237, 187, 153);
                                    cell.Style.SelectionBackColor = Color.FromArgb(235, 152, 78);
                                    cell.Style.SelectionForeColor = Color.Black;
                                }
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("No se puede poner en pausa debido a que esta línea ha sido eliminada.",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                else
                {
                    MessageBox.Show("No se puede poner en pausa debido a que tiene el test realizado.",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (NullReferenceException) { }
            catch (ArgumentOutOfRangeException) { }

            finPausa:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Es necesario introducir mínimo el CMMF y la referencia.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void dgvRoturas_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                inicio = DateTime.Now;

                String idProducto = dgvRoturas.Rows[e.RowIndex].Cells["id_roturas"].Value.ToString();
                
                //Comprobamos que la línea doble clicada no tenga el test realizado ni esté eliminada.
                if (dgvRoturas.Rows[e.RowIndex].Cells["test_roturas"].Style.BackColor != Color.FromArgb(255, 40, 180, 99))
                {
                    if (dgvRoturas.Rows[e.RowIndex].Cells["conclusion_roturas"].Style.BackColor != Color.FromArgb(255, 245, 183, 177))
                    {
                        if (test.pausaTest(idProducto, 0, "", inicio.ToString()))
                        {
                            foreach (DataGridViewCell cell in dgvRoturas.Rows[e.RowIndex].Cells)
                            {
                                if (dgvRoturas.Rows[e.RowIndex].Cells["test_roturas"] != cell)
                                {
                                    cell.Style.BackColor = Color.FromArgb(237, 187, 153);
                                    cell.Style.SelectionBackColor = Color.FromArgb(235, 152, 78);
                                    cell.Style.SelectionForeColor = Color.Black;
                                }
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("No se puede poner en pausa debido a que esta línea ha sido eliminada.",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                else
                {
                    MessageBox.Show("No se puede poner en pausa debido a que tiene el test realizado.",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (NullReferenceException) { }
            catch (ArgumentOutOfRangeException) { }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            String query = "SELECT rma FROM hoja_ruta_especiales WHERE identificador = 'V11063966'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    query = "DELETE FROM linea_camion WHERE rma = '" + mySqlDataReader["rma"].ToString() + "' AND idCamion = 186";
                    mySqlCommand = new MySqlCommand(query, mySqlConection2);
                    mySqlCommand.ExecuteNonQuery();
                }
            }
            mySqlDataReader.Close();

            query = "SELECT rma FROM hoja_ruta_especiales WHERE identificador = 'V11063945'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    query = "DELETE FROM linea_camion WHERE rma = '" + mySqlDataReader["rma"].ToString() + "' AND idCamion = 186";
                    mySqlCommand = new MySqlCommand(query, mySqlConection2);
                    mySqlCommand.ExecuteNonQuery();
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
        }

        private void cbFechaEntrada_consultarTest_CheckedChanged(object sender, EventArgs e)
        {
            if(dtpFechaEntradaDesde_consultarTest.Enabled == true)
            {
                dtpFechaEntradaDesde_consultarTest.Enabled = false;
                dtpFechaEntradaHasta_consultarTest.Enabled = false;
            }
            else
            {
                dtpFechaEntradaDesde_consultarTest.Enabled = true;
                dtpFechaEntradaHasta_consultarTest.Enabled = true;
            }
        }

        private void pnlHojaRuta_consultarRMA_Click(object sender, EventArgs e)
        {
            Mostrar_Lineas mostrar_Lineas = new Mostrar_Lineas(dgvConsultarLote);
            mostrar_Lineas.Show();
        }

        private void dgvInformes_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            int idInforme = int.Parse(dgvInformes.Rows[e.RowIndex].Cells["id_informes"].Value.ToString());

            switch (idInforme)
            {
                case 1:
                case 2:
                case 4:
                case 5:
                case 6:
                case 7:
                case 8:
                case 9:
                    AgregarIncidencia_validar filtrosSEB = new AgregarIncidencia_validar(idInforme);
                    filtrosSEB.Show();
                    break;
                case 3:
                    EspecificacionFamilia especificacion = new EspecificacionFamilia(idInforme);
                    especificacion.Show();
                    break;
                case 10:
                case 12:

                    EspecificacionFamilia especificacionFamiliaInventario = new EspecificacionFamilia(lblFechas_consultarInformes);
                    especificacionFamiliaInventario.ShowDialog();

                    if(lblFechas_consultarInformes.Text != "label171")
                    {
                        this.Cursor = Cursors.WaitCursor;
                        utiles.generaDatosInventario(idInforme, lblFechas_consultarInformes.Text);
                        this.Cursor = Cursors.Default;

                        GeneraExcel generaExcel = new GeneraExcel();
                        generaExcel.generaInventario(lblFechas_consultarInformes.Text);
                    }

                    /*
                    DialogResult confirm = MessageBox.Show("Se va a sacar el inventario de Monal a fecha día de hoy (" + DateTime.Now.ToString("dd/MM/yyyy") + ")\n\n¿Quieres continuar?",
                        "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                    
                    if (confirm == DialogResult.Yes)
                    {
                        this.Cursor = Cursors.WaitCursor;
                        utiles.generaDatosInventario(idInforme);
                        this.Cursor = Cursors.Default;

                        GeneraExcel generaExcel = new GeneraExcel();
                        generaExcel.generaInventario();
                    }
                    */

                    break;
                case 11:
                    GeneraExcel generaExcelStatus = new GeneraExcel();
                    generaExcelStatus.generaExcelStatusSAP();
                    break;
                case 13:
                    EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(idInforme, idUsuario, nombreUser);
                    especificacionFamilia.Show();
                    break;
            }
        }

        private void btnBuscar_camionDev_Click(object sender, EventArgs e)
        {
            insert.agregaPalletsCarritoCamionDev(dgvCamionDev);

            String whereQuery = "";

            if(tbIdPallet_camionDev.Text != "")
            {
                whereQuery += " AND idPallet = '" + tbIdPallet_camionDev.Text + "'";
            } 

            if(tbNombrePallet_camionDev.Text != "")
            {
                whereQuery += " AND nombrePallet = '%" + tbNombrePallet_camionDev.Text + "%'";
            }

            if(cmbTipoPallet_camionDev.Text != "Tipo pallet" && cmbTipoPallet_camionDev.Text != "")
            {
                whereQuery += " AND tipoPallet LIKE '" + cmbTipoPallet_camionDev.Text + "'";
            }

            insert.rellenarCamionDevolver(dgvCamionDev, whereQuery);
        }

        private void btnCargarCarrito_camionDev_Click(object sender, EventArgs e)
        {
            insert.agregaPalletsCarritoCamionDev(dgvCamionDev);
            insert.cargaCarrito(dgvCamionDev);
        }

        private void pnlGuardarDatos_consultar_Click(object sender, EventArgs e)
        {
            consultar.actualizaDatosRMAs(dgvConsultarLote);
        }

        private void cmbIdentificador_roturas_SelectedIndexChanged(object sender, EventArgs e)
        {
            ComboBox cmb = (ComboBox)sender;
            if (cmb.Name == "cmbIdentificador_roturas")
            {
                test.cargaPalletsRoturas(cmbIdentificador_roturas.Text, cmbPallet_roturas, btnBuscar_roturas);
            }
            else
            {
                test.cargaPalletsRoturas(cmbIdentificador_dtc.Text, cmbPallet_dtc, btnBuscar_dtc);
            }
        }

        private void btnBuscar_roturas_Click(object sender, EventArgs e)
        {
            Button btn = (Button)sender;
            Boolean agrupado = false;

            if (btn.Name == "btnBuscar_roturas")
            {
                if (btnAgrupar_roturas.Tag.ToString() == "Agrupar")
                {
                    agrupado = true;
                }

                test.cargaDgvRoturas(cmbIdentificador_roturas.Text, cmbPallet_roturas.Text, dgvRoturas, agrupado, lblNumTests_roturas);
            }
            else
            {
                if (btnAgrupar_dtc.Tag.ToString() == "Agrupar")
                {
                    agrupado = true;
                }

                test.cargaDgvRoturas(cmbIdentificador_dtc.Text, cmbPallet_dtc.Text, dgvDtc, agrupado, lblNumTests_dtc);
            }
        }

        private void btnAgrupar_roturas_Click(object sender, EventArgs e)
        {
            Boolean agrupado = false;

            Button btn = (Button)sender;
            
            if (btn.Tag.ToString() == "Desagrupar")
            {
                btn.Tag = "Agrupar";
                btn.BackgroundImage = Image.FromFile(Directory.GetCurrentDirectory() + "\\Resources\\imgs\\agrupar.png");
                agrupado = true;
            }
            else
            {
                btn.BackgroundImage = Image.FromFile(Directory.GetCurrentDirectory() + "\\Resources\\imgs\\desagrupar.png");
                btn.Tag = "Desagrupar";
                agrupado = false;
            }

            if(btn.Name == "btnAgrupar_roturas")
            {
                test.cargaDgvRoturas(cmbIdentificador_roturas.Text, cmbPallet_roturas.Text, dgvRoturas, agrupado, lblNumTests_roturas);
            }
            else
            {
                test.cargaDgvRoturas(cmbIdentificador_dtc.Text, cmbPallet_dtc.Text, dgvDtc, agrupado, lblNumTests_dtc);
            }
        }

        private void dgvRoturas_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            DataGridView dgv = (DataGridView)sender;

            String sufijo = "roturas";

            if (dgv.Name == "dgvDtc")
            {
                sufijo = "dtc";
            }

            try
            {
                if (dgv.Columns[e.ColumnIndex].Index == dgv.Columns["test_" + sufijo].Index)
                {
                    int error = 0;

                    if(dgv.Rows[e.RowIndex].Cells["cmmf_" + sufijo].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                    {
                        error = 2; goto finRoturasCellClick;
                    }

                    try
                    {
                        if (int.Parse(dgv.Rows[e.RowIndex].Cells["unidades_" + sufijo].Value.ToString()) >
                        int.Parse(dgv.Rows[e.RowIndex].Cells["unidadesTotales_" + sufijo].Value.ToString()))
                        {
                            error = 1; goto finRoturasCellClick;
                        }
                    }
                    catch (NullReferenceException) { }

                    String familia = "";

                    tbCodIris_testIris.Text = "";
                    tab_test.Visible = false;
                    pnlTestIris.Visible = true;

                    tbCMMF_testIris.Text = dgv.Rows[e.RowIndex].Cells["cmmf_" + sufijo].Value.ToString();
                    tbReferencia_TestIris.Text = dgv.Rows[e.RowIndex].Cells["referencia_" + sufijo].Value.ToString();
                    familia = test.calculaFamilia(tbReferencia_TestIris.Text);
                    tbFamilia_testIris.Text = familia.Split('.')[0];
                    ePrincipal = e;

                    test.cargaComboBoxTestIris(cmbPallet_testIris, "", tbCMMF_testIris.Text);

                finRoturasCellClick:
                    switch (error)
                    {
                        case 1:
                            MessageBox.Show("Se han especificado más unidades de las totales para realizar el test.\n\n" +
                                "Recuerde que como máximo puede seleccionar el total de unidades. Si quiere añadir más unidades usa la opción de agregar líneas.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;
                        case 2:
                            MessageBox.Show("No se puede realizar el test de un artículo eliminado.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;
                    }
                }
            }
            catch (ArgumentOutOfRangeException) { }
        }

        private void dgvConsultarLote_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (Form.ModifierKeys == Keys.Alt)
            {
                try
                {
                    this.Cursor = Cursors.WaitCursor;

                    cmbRMA_consultarTest.Text = dgvConsultarLote.Rows[e.RowIndex].Cells["consultar_rma"].Value.ToString();
                    tbNDevolucion_consultarTest.Text = "";
                    pnlAgora_consultarTest.BackColor = Color.LightCoral;
                    blockCmbIndexChanged = true;

                    if (btnAgrupar_consultarTest.Tag.ToString() == "Agrupar")
                    {
                        consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 1, 0);
                    }
                    else if (btnAgrupar_consultarTest.Tag.ToString() == "Desagrupar")
                    {
                        consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 0, 0);
                    }
                    else if (btnAgrupar_consultarTest.Tag.ToString() == "Agora")
                    {
                        consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 2, 0);
                    }

                    this.Cursor = Cursors.Default;

                    blockCmbIndexChanged = false;

                    tab_consultar.SelectedTab = tab_consultar.TabPages["tbp_consultar_test"];
                }
                catch (Exception) { }
            }
        }

        private void pnlAdd_roturas_Click(object sender, EventArgs e)
        {
            Boolean agrupado = false;

            Panel pnl = (Panel)sender;

            if(pnl.Name == "pnlAdd_roturas")
            {
                if (btnAgrupar_roturas.Tag.ToString() == "Agrupar")
                {
                    agrupado = true;
                }

                InsertLineaTest insertLineaTest = new InsertLineaTest(dgvRoturas, lblNumTests_roturas, idUsuario, cmbIdentificador_roturas.Text, cmbPallet_roturas.Text, agrupado);
                insertLineaTest.Show();
            }
            else
            {
                if (btnAgrupar_roturas.Tag.ToString() == "Agrupar")
                {
                    agrupado = true;
                }

                InsertLineaTest insertLineaTest = new InsertLineaTest(dgvDtc, lblNumTests_dtc, idUsuario, cmbIdentificador_dtc.Text, cmbPallet_dtc.Text, agrupado);
                insertLineaTest.Show();
            }   
        }

        private void pnlMandarLineas_roturas_Click(object sender, EventArgs e)
        {
            int contTestRealizados = 0, error = 0, contDescatalogadas = 0;
            Boolean descatalogadas = false;

            if (btnAgrupar_roturas.Tag.ToString() == "Agrupar")
            {
                error = 3; goto finMandarLineas;
            }

            foreach (DataGridViewRow row in dgvRoturas.SelectedRows)
            {
                if (row.Cells["test_roturas"].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                {
                    error = 1; goto finMandarLineas;
                }
                else if (row.Cells["test_roturas"].Style.BackColor == Color.FromArgb(255, 40, 180, 99))
                {
                    contTestRealizados++;
                }
            }

            foreach (DataGridViewRow row in dgvRoturas.SelectedRows)
            {
                if (row.Cells["conclusion_roturas"].Style.BackColor == Color.LightSkyBlue)
                {
                    contDescatalogadas++;
                }
            }

            if (contDescatalogadas > 0)
            {
                if (contDescatalogadas != dgvRoturas.SelectedRows.Count)
                {
                    error = 4; goto finMandarLineas;
                }
                else
                {
                    descatalogadas = true;
                }
            }

            if (contTestRealizados > 0)
            {
                if (contTestRealizados > 10)
                {
                    MessageBox.Show("Has seleccionado más de 10 líneas, solo se puede rehacer el test de un máximo de 10 líneas por vez.",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else if (contTestRealizados == dgvRoturas.SelectedRows.Count)
                {
                    DialogResult confirm = MessageBox.Show("Vas a rehacer el test de " + contTestRealizados + " productos. ¿Estás seguro?",
                                           "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                    if (confirm == DialogResult.Yes)
                    {
                        utiles.visualizar_mandarLineas(dgvRoturas, cmbIdentificador_roturas.Text, idUsuario, DateTime.Today.ToString("yyyy-mm-dd"), lblNumTests_test, 1, descatalogadas);
                    }

                }
                else
                {
                    MessageBox.Show("Has seleccionado líneas con test realizado y líneas sin test realizado.\n\nSelecciona solo líneas de un tipo, para rehacer o hacer el test.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                utiles.visualizar_mandarLineas(dgvTest, cmbRMA_test.Text, idUsuario, DateTime.Today.ToString("yyyy-mm-dd"), lblNumTests_test, 0, descatalogadas);
            }

        finMandarLineas:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Has seleccionado una línea eliminada, no puedes hacer el test de una línea eliminada.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("No puedes usar esta opción estando la hoja de roturas agrupada.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 4:
                    MessageBox.Show("Entre las líneas seleccionadas hay líneas con referencias descatalogadas, si quieres realizar el test de estas usando esta opción, " +
                        "seleccione solo líneas descatalogadas.\n\nGracias.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void pnlEliminar_roturas_Click(object sender, EventArgs e)
        {
            Panel pnl = (Panel)sender;

            if(pnl.Name == "pnlEliminar_roturas")
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvRoturas, cmbIdentificador_roturas, cmbPallet_roturas.Text, lblNumTests_roturas, idUsuario, 1);
                especificacionFamilia.Show();
            }
            else
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvDtc, cmbIdentificador_dtc, cmbPallet_dtc.Text, lblNumTests_dtc, idUsuario, 1);
                especificacionFamilia.Show();
            }
        }

        private void pnlGenerarPackingList_consultarPallet_Click(object sender, EventArgs e)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                int error = 0;

                if (dgv_consultarPallet.SelectedRows.Count == 0)
                {
                    error = 1; goto finGenerarPackingList;
                }

                if (dgv_consultarPallet.SelectedRows.Count > 1)
                {
                    error = 2; goto finGenerarPackingList;
                }

                GeneraPDF generaPDF = new GeneraPDF();
                generaPDF.generaPDF(dgv_consultarPallet.SelectedRows[0].Cells["nombre_consultarPallet"].Value.ToString(), idUsuario, true);

            finGenerarPackingList:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("No has seleccionado ningún pallet del cual generar el packing list.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("Solo puedes seleccionar un pallet a la vez para generar el packing list.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al generar el packing list del pallet seleccionado.\n\nError: " + ex.Message,
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void tbBuscarCMMF_test_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                test.buscaCMMFTest(dgvTest, tbBuscarCMMF_test, lblTestsRefCmmf_test, cmbRMA_test.Text);
            }
        }

        private void pnlReabrirPallet_consultarPallet_Click(object sender, EventArgs e)
        {
            consultar.reabrirPallet(dgv_consultarPallet, idUsuario);
        }

        private void dgv_validar_SelectionChanged(object sender, EventArgs e)
        {
            lblLineasSeleccionadas_validar.Text = dgv_validar.SelectedRows.Count.ToString();
        }

        private void dgvConsultarTest_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if(e.ColumnIndex == -1 && btnAgrupar_consultarTest.Tag.ToString() == "Agora")
            {
                consultar.confirmaLineaAgora(dgvConsultarTest, e, cmbRMA_consultarTest.Text, pnlAgora_consultarTest);
            }
        }

        private void tbcAlmacen_SelectedIndexChanged(object sender, EventArgs e)
        {
            if(tbcAlmacen.SelectedTab.Text == "Validar")
            {
                validar.cargaComboBoxValidar(cmbNumCamion_validar);
            }
            else if(tbcAlmacen.SelectedTab.Text == "Gestión No Seb")
            {
                consultar.cargaMercanciaNoSeb(dgvNoSebAlmacen, " AND resolucion != '' AND conclusionFinal = ''");
            }
            else if(tbcAlmacen.SelectedTab.Text == "Camiones de salida")
            {
                validar.cargaCamionesSalidaEnFormacion(dgvCamionesSalidaAlmacen);
            }
        }

        private void dgvNoSebAlmacen_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(idUsuario, dgvNoSebAlmacen, e);
            crearPallet.Show();
        }

        private void dgvConsultarNoSeb_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if(e.ColumnIndex < 6)
            {
                int idMercancia = int.Parse(dgvConsultarNoSeb.Rows[e.RowIndex].Cells["id_consultarNoSeb"].Value.ToString());
                CrearPallet crearPallet = new CrearPallet(idMercancia, "");
                crearPallet.Show();
            }
        }

        private void cbCampana_consultarGestionAdicional_CheckedChanged(object sender, EventArgs e)
        {
            if(cbCampana_consultarGestionAdicional.Checked == true)
            {
                cmbCampana_consultarGestionAdicional.Visible = true;
            }
            else
            {
                cmbCampana_consultarGestionAdicional.Visible = false;
            }
        }

        private void btnBuscar_consultarRoturas_Click(object sender, EventArgs e)
        {
            String whereQuery = "";

            if(cmbPallet_consultarRoturas.Text != "")
            {
                whereQuery += " AND lineas_roturas.nombrePallet = '" + cmbPallet_consultarRoturas.Text + "'";
            }

            consultar.cargaInformacionRoturas(dgvConsultarRoturas, tbRMA_consultarLineasRoturas.Text, whereQuery, tbObservacionesTest_consultarRoturas, tbObservaciones_consultarRoturas, tbDiaTest_consultarRoturas, dtpFechaAbono_consultarRoturas);
        }

        private void cmbPallet_consultarRoturas_MouseEnter(object sender, EventArgs e)
        {
            lblAyudaPallet_consultarRoturas.Visible = true;
        }

        private void cmbPallet_consultarRoturas_MouseLeave(object sender, EventArgs e)
        {
            lblAyudaPallet_consultarRoturas.Visible = false;
        }

        private void btnAbonar_consultarRoturas_Click(object sender, EventArgs e)
        {
            consultar.abonarConsultarRoturas(tbRMA_consultarLineasRoturas.Text, dtpFechaAbono_consultarRoturas.Text);
            consultar.cargaCabecerasRoturas(dgvConsultarCabeceraRoturas, "");
        }

        private void btnTerminarAlbaran_roturas_Click(object sender, EventArgs e)
        {
            Button btn = (Button)sender;

            if(btn.Name == "btnTerminarAlbaran_roturas")
            {
                test.marcarCerradoAlbaranRoturas(cmbIdentificador_roturas.Text);
            }
            else
            {
                test.marcarCerradoAlbaranRoturas(cmbIdentificador_dtc.Text);
            }
        }

        private void btnGuardarObservacionesGenerales_roturas_Click(object sender, EventArgs e)
        {
            Button btn = (Button)sender;

            if(btn.Name == "btnGuardarObservacionesGenerales_roturas")
            {
                test.guardarObservacionGeneralRoturas(cmbIdentificador_roturas.Text, tbObservacionGeneral_roturas.Text);
            }
            else
            {
                test.guardarObservacionGeneralRoturas(cmbIdentificador_dtc.Text, tbObservacionGeneral_dtc.Text);
            }
        }

        private void btnGuardarObservacionesOficina_consultarRoturas_Click(object sender, EventArgs e)
        {
            consultar.guardaObservacionesOficinaRoturas(tbRMA_consultarLineasRoturas.Text, tbObservaciones_consultarRoturas.Text);
            consultar.cargaCabecerasRoturas(dgvConsultarCabeceraRoturas, "");
        }

        private void reseteaVentaOnline()
        {
            tbRMA_consultarVentaOnline.Text = "";
            tbFechaEntrada_consultarVentaOnline.Text = "";
            tbAgencia_consultarVentaOnline.Text = "";
            tbObservaciones_consultarVentaOnline.Text = "";
            tbObservacionesOficina_consultarVentaOnline.Text = "";
            tbDiaTest_consultarVentaOnline.Text = "";
            tbManipulador_consultarVentaOnline.Text = "";

            dgvConsultarVentaOnline.Rows.Clear();
        }

        private void btnAbonar__consultarVentaOnline_Click(object sender, EventArgs e)
        {
            consultar.abonarVentaOnline(tbRMA_consultarVentaOnline.Text, idUsuario);
        }

        private void btnGuardarObservaciones_consultarVentaOnline_Click(object sender, EventArgs e)
        {
            String rma = tbRMA_consultarVentaOnline.Text;
            consultar.guardaObservacionVentaOnline(rma, tbObservacionesOficina_consultarVentaOnline.Text);
        }

        private void tbcVentaOnline_consultar_SelectedIndexChanged(object sender, EventArgs e)
        {
            if(tbcVentaOnline_consultar.SelectedTab.Text == "Parcel")
            {
                pnlParcel_consultarParcel.Visible = true;
                pnlDetalles_consultarParcel.Visible = false;
            }
        }

        private void tbBuscarReferencia_test_TextChanged(object sender, EventArgs e)
        {
            if (tbBuscarReferencia_test.Text != "" && tbBuscarReferencia_test.Text.Length > 12)
            {
                test.buscaReferenciaTest(dgvTest, tbBuscarReferencia_test, lblTestsRefCmmf_test, cmbRMA_test.Text);
            }
        }

        private void tbBuscarCMMF_test_TextChanged(object sender, EventArgs e)
        {
            if (tbBuscarCMMF_test.Text != "" && tbBuscarReferencia_test.Text.Length > 12)
            {
                test.buscaCMMFTest(dgvTest, tbBuscarCMMF_test, lblTestsRefCmmf_test, cmbRMA_test.Text);
            }
        }

        private void pnlMarcarNoAbonar_consultarTest_Click(object sender, EventArgs e)
        {
            int error = 0;
            String idProducto = "";

            if (dgvConsultarTest.SelectedRows.Count == 0)
            {
                error = 1; goto finMarcarNoAbonar;
            }
            else if(dgvConsultarTest.SelectedRows.Count > 1)
            {
                error = 2; goto finMarcarNoAbonar;
            }

            idProducto = dgvConsultarTest.SelectedRows[0].Cells["id_consultarTest"].Value.ToString();

            if (dgvConsultarTest.SelectedRows[0].Cells["cmmf_consultarTest"].Style.BackColor == Color.Violet)
            {
                error = 3; goto finMarcarNoAbonar;
            }

            

            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvConsultarTest, idProducto , idUsuario);
            especificacionFamilia.Show();

            finMarcarNoAbonar:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha seleccionado ninguna línea para especificar que no se abona.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("Solo se puede seleccionar una línea para especificar que no se abona.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    DialogResult confirm = MessageBox.Show("La mercancía seleccionada ya se encuentra marcada como no abonar, deseas deshacer esto?\n\n(Marcar como abonar de nuevo)",
                                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                    if(confirm == DialogResult.Yes)
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        String query = "UPDATE lineas_rma SET noAbono = '' WHERE idLineas_rma = '" + idProducto + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUsuario + "', 'Marcada la mercancía con id: " + idProducto + " como abonar de nuevo.', " +
                            "'" + DateTime.Now + "', 'Oficina')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        dgvConsultarTest.SelectedRows[0].Cells["cmmf_consultarTest"].Style.BackColor = dgvConsultarTest.SelectedRows[0].Cells["fechaFabrik_consultarTest"].Style.BackColor;
                        dgvConsultarTest.SelectedRows[0].Cells["cmmf_consultarTest"].Style.SelectionBackColor = dgvConsultarTest.SelectedRows[0].Cells["fechaFabrik_consultarTest"].Style.SelectionBackColor;

                        MessageBox.Show("Mercancía marcada como ABONAR de nuevo correctamente",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                    }
                    break;
            }
            
        }

        private void dgvConsultarTest_CellMouseEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                DataGridViewCell cell = dgvConsultarTest.Rows[e.RowIndex].Cells[e.ColumnIndex];

                if (e.ColumnIndex != dgvConsultarTest.Columns["familia_consultarTest"].Index && e.ColumnIndex != dgvConsultarTest.Columns["testIris_consultarTest"].Index &&
                    e.ColumnIndex != dgvConsultarTest.Columns["palletDestino_consultarTest"].Index && e.ColumnIndex != dgvConsultarTest.Columns["observaciones_consultarTest"].Index)
                {
                    //Color rojo de las líneas eliminadas
                    if (cell.Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                    {
                        try
                        {
                            if (dgvConsultarTest.Rows[e.RowIndex].Cells["observaciones_consultarTest"].Value.ToString() ==
                            dgvConsultarTest.Rows[(e.RowIndex + 1)].Cells["cmmf_consultarTest"].Value.ToString())
                            {
                                cell.ToolTipText = "Línea remplazada por la inferior";
                            }
                            else
                            {
                                cell.ToolTipText = "Línea eliminada";
                            }
                        }
                        catch (Exception) { }
                    }
                    //Color malva líneas nuevas
                    else if (cell.Style.BackColor == Color.FromArgb(255, 210, 180, 222))
                    {
                        if (dgvConsultarTest.Rows[(e.RowIndex - 1)].Cells["observaciones_consultarTest"].Value.ToString() ==
                            dgvConsultarTest.Rows[e.RowIndex].Cells["cmmf_consultarTest"].Value.ToString())
                        {
                            cell.ToolTipText = "Línea añadida por la remplazada superior";
                        }
                        else
                        {
                            cell.ToolTipText = "Línea añadida sobrante";
                        }
                    }
                    //Color violeta líneas marcadas como no abonadas
                    else if (cell.Style.BackColor == Color.Violet)
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        String query = "SELECT noAbono FROM lineas_rma WHERE idLineas_rma = '" + dgvConsultarTest.Rows[e.RowIndex].Cells["id_consultarTest"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            cell.ToolTipText = "Esta línea ha sido marcada como no abonar, con motivo: " + mySqlDataReader["noAbono"].ToString();
                        }
                        mySqlDataReader.Close();

                        if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                    }
                    //Color azul líneas con cmmf descatalogado
                    else if (cell.Style.BackColor == Color.LightSkyBlue)
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        String query = "SELECT estadoSAP FROM ref_cmmf_fam WHERE cmmf = '" + dgvConsultarTest.Rows[e.RowIndex].Cells["cmmf_consultarTest"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            cell.ToolTipText = "Línea con CMMF descatalogado, con estado SAP: " + mySqlDataReader["estadoSAP"].ToString();
                        }
                        mySqlDataReader.Close();

                        if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                    }
                }
            }
            catch (ArgumentOutOfRangeException) { }
        }

        private void pnlGeneraExcel_consultarAcer_Click(object sender, EventArgs e)
        {
            GeneraExcel generaExcel = new GeneraExcel();

            generaExcel.generaExcelAcer(dgvLineas_consultarAcer, tbRMALineas_consultarAcer.Text);
        }

        private void pnlGenerarExcel_parcel_Click(object sender, EventArgs e)
        {
            AgregarIncidencia_validar agregarIncidencia_Validar = new AgregarIncidencia_validar();
            agregarIncidencia_Validar.Show();
        }

        private void btnAbonar_consultarParcel_Click(object sender, EventArgs e)
        {
            consultar.abonarMercanciaParcel(tbNumSitelicon_consultarLineasParcel.Text, idUsuario);
        }

        //Botón para hacer procsos de prueba
        private void button1_Click_1(object sender, EventArgs e)
        {
            this.Cursor = Cursors.WaitCursor;

            MySqlCommand mySqlCommand2;
            MySqlDataReader mySqlDataReader2;

            String numAbono = "", observaciones = "";
            DateTime fechaAbono = DateTime.Now;

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            String query = "SELECT rma FROM hoja_ruta_especiales WHERE fecha = '20/06/2023'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    query = "SELECT numAbono, fechaAbono, observacionesAbono FROM entradas WHERE rma = '" + mySqlDataReader["rma"].ToString() + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        mySqlDataReader2.Read();

                        numAbono = mySqlDataReader2["numAbono"].ToString();
                        observaciones = mySqlDataReader2["observacionesAbono"].ToString();

                        try
                        {
                            fechaAbono = DateTime.Parse(mySqlDataReader2["fechaAbono"].ToString());
                        }
                        catch (Exception) { }
                        
                        mySqlDataReader2.Close();

                        if (numAbono != "")
                        {
                            query = "UPDATE cabeceras_rma SET numAlbaran = '" + numAbono + "', observaciones = '" + observaciones + "', " +
                                "fechaAbono = '" + fechaAbono.ToString("yyyy-MM-dd") + "' WHERE rma = '" + mySqlDataReader["rma"].ToString() + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();
                        }
                    }
                    else
                    {
                        mySqlDataReader2.Close();
                    }
                }
            }
            mySqlDataReader.Close();

            this.Cursor = Cursors.Default;
        }

        private void btnBuscarHojaRuta_test_Click(object sender, EventArgs e)
        {
            Boolean cambiar = test.revisaPosibleConfirmacion(cmbRMA_test, dgvTest);
            buscarEntrada = false;

            if (cambiar)
            {
                utiles.visualizar_SearchRMA(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, cmbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "hojaRuta", lblNDevolucion_test, tbObservacionesOficina_test);
            }

            if (cmbRMA_test.Text.StartsWith("V") || cmbRMA_test.Text.StartsWith("ND"))
            {
                btnAgrupar_test.Tag = "Desagrupar";
            }

            buscarEntrada = true;
        }

        private void pnlErrorTest_limpieza_Click(object sender, EventArgs e)
        {
            test.marcarErrorTest(dgvLimpieza, idUsuario);
        }

        private void pnlErroresTest_gestionPN_Click(object sender, EventArgs e)
        {
            test.marcarErrorTest(dgvGestionPN, idUsuario);
        }

        private void cbFechaApertura_consultarPallet_CheckedChanged(object sender, EventArgs e)
        {
            if(cbFechaApertura_consultarPallet.Checked == true)
            {
                cbFechaCierre_consultarPallet.Checked = false;

                dtpFechaDesde_consultarPallet.Enabled = true;
                dtpFechaHasta_consultarPallet.Enabled = true;
            }
            else if(cbFechaCierre_consultarPallet.Checked == false)
            {
                dtpFechaDesde_consultarPallet.Enabled = false;
                dtpFechaHasta_consultarPallet.Enabled = false;
            }
        }

        private void cbFechaCierre_consultarPallet_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaCierre_consultarPallet.Checked == true)
            {
                cbFechaApertura_consultarPallet.Checked = false;

                dtpFechaDesde_consultarPallet.Enabled = true;
                dtpFechaHasta_consultarPallet.Enabled = true;
            }
            else if (cbFechaApertura_consultarPallet.Checked == false)
            {
                dtpFechaDesde_consultarPallet.Enabled = false;
                dtpFechaHasta_consultarPallet.Enabled = false;
            }
        }

        private void btnMarcarEntrada_ajustes_Click(object sender, EventArgs e)
        {
            if(btnControlEntradas_ajustes.Text == "Marcar entrada")
            {
                utiles.marcarEntrada(idUsuario, "Entrada", btnControlEntradas_ajustes);
            }
            else if (btnControlEntradas_ajustes.Text == "Marcar otra entrada")
            {
                utiles.marcarEntrada(idUsuario, "Entrada", btnControlEntradas_ajustes);
            }
            else
            {
                utiles.marcarEntrada(idUsuario, "Salida", btnControlEntradas_ajustes);
            }
        }

        private void btnBuscar_consultarVentaOnlineGeneral_Click(object sender, EventArgs e)
        {
            String whereQuery = "";
            String whereQueryEntradas = "";
            String innerQuery = "";
            String respuesta = "";
            int consulta = 1;
            lblRMAsCerrados_consultar.Visible = false;
            lblContadorRMAsCerrados_consultar.Visible = false;

            if (cmbAgencia_consultarVentaOnlineGeneral.Text != "")
            {
                whereQuery += " AND agencia = '" + cmbAgencia_consultarVentaOnlineGeneral.Text + "'";
                whereQueryEntradas += " AND agencia = '" + cmbAgencia_consultarVentaOnlineGeneral.Text + "'";
            }
            else
            {
                whereQuery += " AND (agencia = 'Amazon' || agencia = 'Market Place' || agencia = 'PC Componentes')";
                whereQueryEntradas += " AND (agencia = 'Amazon' || agencia = 'Market Place' || agencia = 'PC Componentes')";
            }

            if (cmbEstado_consultarVentaOnlineGeneral.Text != "Estado" && cmbEstado_consultarVentaOnlineGeneral.Text != "")
            {
                whereQuery += " AND estado LIKE '" + cmbEstado_consultarVentaOnlineGeneral.Text + "'";
                whereQueryEntradas += " AND estado LIKE '" + cmbEstado_consultarVentaOnlineGeneral.Text + "'";
            }

            if (tbRMA_consultarVentaOnlineGeneral.Text != "")
            {
                whereQuery += " AND cabeceras_rma.rma LIKE '%" + tbRMA_consultarVentaOnlineGeneral.Text + "%'";
                whereQueryEntradas += " AND entradas.rma LIKE '%" + tbRMA_consultarVentaOnlineGeneral.Text + "%'";
            }

            if (dtpFechaEntradaDesde_consultarVentaOnlineGeneral.Enabled == true)
            {
                whereQuery += " AND (fechaEntrega >= '" + dtpFechaEntradaDesde_consultarVentaOnlineGeneral.Text + "' AND fechaEntrega <= '" + dtpFechaEntradaHasta_consultarVentaOnlineGeneral.Text + "')";
                whereQueryEntradas += " AND (entradas.fecha >= '" + dtpFechaEntradaDesde_consultarVentaOnlineGeneral.Text + "' AND entradas.fecha <= '" + dtpFechaEntradaHasta_consultarVentaOnlineGeneral.Text + "')";
            }

            if (tbObservaciones_consultarVentaOnlineGeneral.Text != "")
            {
                whereQuery += " AND cabeceras_rma.observaciones LIKE '%" + tbObservaciones_consultarVentaOnlineGeneral.Text + "%'";
                whereQueryEntradas += " AND entradas.observacionesAbono LIKE '%" + tbObservaciones_consultarVentaOnlineGeneral.Text + "%'";
            }

            if (dtpFechaTest_consultarVentaOnlineGeneral.Enabled == true)
            {
                whereQuery += " AND cabeceras_rma.fechaTest = '" + dtpFechaTest_consultarVentaOnlineGeneral.Text + "'";
                whereQueryEntradas += " AND entradas.fechaTest = '" + dtpFechaTest_consultarVentaOnlineGeneral.Text + "'";
            }

            if (dtpFechaAbono_consultarVentaOnlineGeneral.Enabled == true)
            {
                String fechaAbono = dtpFechaAbono_consultarVentaOnlineGeneral.Text.Split('/')[2] + "-" + dtpFechaAbono_consultarVentaOnlineGeneral.Text.Split('/')[1] + "-" + dtpFechaAbono_consultarVentaOnlineGeneral.Text.Split('/')[0];
                whereQuery += " AND cabeceras_rma.fechaAbono = '" + fechaAbono + "'";
                whereQueryEntradas += " AND entradas.fechaAbono = '" + fechaAbono + "'";
            }

            if (tbNCamion_consultarVentaOnlineGeneral.Text != "")
            {

                consulta = consultar.caluclaIdCamion(int.Parse(tbNCamion_consultarVentaOnlineGeneral.Text), dgvConsultarVentaOnlineGeneral, whereQuery, whereQueryEntradas);

                if (consulta == 1)
                {
                    innerQuery = "INNER JOIN linea_camion on cabeceras_rma.rma = linea_camion.rma";
                    whereQuery += " AND linea_camion.idCamion = (SELECT idCamion FROM cabecera_camion WHERE cabecera_camion.NCamion = '" + tbNCamion_consultarVentaOnlineGeneral.Text + "')";
                    whereQueryEntradas += " AND entradas.numCamion LIKE '" + tbNCamion_consultar.Text + ". %'";
                }
                else if (consulta == 2)
                {
                    innerQuery = "INNER JOIN linea_camion on cabeceras_rma.rma = linea_camion.rma";
                    whereQuery += " AND linea_camion.idCamion = (SELECT idCamion FROM cabecera_camion WHERE cabecera_camion.NCamion = '" + tbNCamion_consultarVentaOnlineGeneral.Text + "' " +
                        "AND fechaEntrega LIKE '%" + DateTime.Today.ToString("yyyy") + "%')";

                    if (whereQueryEntradas.Contains("entradas.fecha"))
                    {
                        whereQueryEntradas += " AND entradas.numCamion LIKE '" + tbNCamion_consultar.Text + ". %'";
                    }
                    else
                    {
                        whereQueryEntradas += " AND entradas.numCamion LIKE '" + tbNCamion_consultar.Text + ". %' AND entradas.fecha LIKE '%" + DateTime.Today.ToString("yyyy") + "%'";
                    }
                }

                lblContadorRMAsCerrados_consultarVentaOnline.Visible = true;
                lblRMAsCerrados_consultarVentaOnline.Visible = true;
            }

            if (consulta != 0)
            {
                respuesta = consultar.cargaLotes(whereQuery, whereQueryEntradas, innerQuery, dgvConsultarVentaOnlineGeneral);
            }

            if (tbNCamion_consultar.Text != "")
            {
                lblContadorRMAsCerrados_consultarVentaOnline.Text = respuesta;
            }
        }

        private void cbFechaAbono_consultarVentaOnlineGeneral_CheckedChanged(object sender, EventArgs e)
        {
            if(cbFechaAbono_consultarVentaOnlineGeneral.Checked == true)
            {
                dtpFechaAbono_consultarVentaOnlineGeneral.Enabled = true;
            }
            else
            {
                dtpFechaAbono_consultarVentaOnlineGeneral.Enabled = false;
            }
        }

        private void cbFechaEntrada_consultarVentaOnlineGeneral_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaEntrada_consultarVentaOnlineGeneral.Checked == true)
            {
                dtpFechaEntradaDesde_consultarVentaOnlineGeneral.Enabled = true;
                dtpFechaEntradaHasta_consultarVentaOnlineGeneral.Enabled = true;
            }
            else
            {
                dtpFechaEntradaDesde_consultarVentaOnlineGeneral.Enabled = false;
                dtpFechaEntradaHasta_consultarVentaOnlineGeneral.Enabled = false;
            }
        }

        private void cbFechaTest_consultarVentaOnlineGeneral_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaTest_consultarVentaOnlineGeneral.Checked == true)
            {
                dtpFechaTest_consultarVentaOnlineGeneral.Enabled = true;
            }
            else
            {
                dtpFechaTest_consultarVentaOnlineGeneral.Enabled = false;
            }
        }

        private void dgvConsultarVentaOnlineGeneral_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if(Form.ModifierKeys == Keys.Alt)
            {
                String rma = dgvConsultarVentaOnlineGeneral.Rows[e.RowIndex].Cells["rma_consultarVentaOnlineGeneral"].Value.ToString();
                consultar.cargaDgvConsultarVentaOnline(dgvConsultarVentaOnline, rma, tbFechaEntrada_consultarVentaOnline, tbAgencia_consultarVentaOnline, tbObservaciones_consultarVentaOnline, tbObservacionesOficina_consultarVentaOnline, tbDiaTest_consultarVentaOnline, tbManipulador_consultarVentaOnline);
                tbRMA_consultarVentaOnline.Text = rma;

                pnlGeneral_consultarVentaOnline.Visible = false;
                pnlEspecifico_consultarVentaOnline.Visible = true;
            }
        }

        private void btnAtras_consultarVentaOnline_Click(object sender, EventArgs e)
        {
            pnlGeneral_consultarVentaOnline.Visible = true;
            pnlEspecifico_consultarVentaOnline.Visible = false;
        }

        private void btnAgrupar_consultarAmazon_Click(object sender, EventArgs e)
        {

        }

        private void pnlGuardarDatos_consultarVentaOnlineGeneral_Click(object sender, EventArgs e)
        {
            consultar.actualizaDatosRMAs(dgvConsultarVentaOnlineGeneral);
        }

        private void pnlInsertLinea_acer_Click(object sender, EventArgs e)
        {
            if (cmbIdentificador_acer.Text == "")
            {
                MessageBox.Show("Es necesario seleccionar un identificador de Acer.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if (cmbPallet_acer.Text == "")
            {
                MessageBox.Show("Es necesario seleccionar un pallet dentro del identificador de Acer.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                InsertLineaTest insertLineaTest = new InsertLineaTest(dgvAcer, lblNumPunteadas_acer, idUsuario, cmbIdentificador_acer.Text + "¿" + cmbPallet_acer.Text);
                insertLineaTest.ShowDialog();
            }
        }

        private void pnlGestionPortugal_consultarRMA_Click(object sender, EventArgs e)
        {
            consultar.gestionPortugal(dgvConsultarLote);
        }

        private void dgvCamionesSalidaAlmacen_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            Mostrar_Lineas_Pallet mostrar_Lineas_Pallet = new Mostrar_Lineas_Pallet(int.Parse(dgvCamionesSalidaAlmacen.Rows[e.RowIndex].Cells["idCamion_camionSalida"].Value.ToString()), idUsuario, dgvCamionesSalidaAlmacen, dgvCamionesSalidaAlmacen.Rows[e.RowIndex]);
            mostrar_Lineas_Pallet.Show();
        }

        private void cbFechaEntrega_consultarCamion_CheckedChanged(object sender, EventArgs e)
        {
            if(cbFechaEntrega_consultarCamion.Checked == true)
            {
                dtpFechaDesde_consultarCamion.Enabled = true;
                dtpFechaHasta_consultarCamion.Enabled = true;
            }
            else
            {
                dtpFechaDesde_consultarCamion.Enabled = false;
                dtpFechaHasta_consultarCamion.Enabled = false;
            }
        }

        private void cmbDiaTest_consultarTest_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (!blockCmbIndexChanged)
            {
                int busquedaConFiltros = 1;

                if(cmbDiaTest_consultarTest.Text == "Todos")
                {
                    busquedaConFiltros = 0;
                    blockCmbIndexChanged = true;
                }

                this.Cursor = Cursors.WaitCursor;

                if (btnAgrupar_consultarTest.Tag.ToString() == "Agrupar")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 1, busquedaConFiltros);
                }
                else if (btnAgrupar_consultarTest.Tag.ToString() == "Desagrupar")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 0, busquedaConFiltros);
                }
                else if (btnAgrupar_consultarTest.Tag.ToString() == "Agora")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 2, busquedaConFiltros);
                }

                this.Cursor = Cursors.Default;

                blockCmbIndexChanged = false;
            }
        }

        private void cmbManipulador_consultarTest_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (!blockCmbIndexChanged)
            {
                int busquedaConFiltros = 1;

                if (cmbManipulador_consultarTest.Text == "Todos")
                {
                    busquedaConFiltros = 0;
                    blockCmbIndexChanged = true;
                }

                this.Cursor = Cursors.WaitCursor;

                if (btnAgrupar_consultarTest.Tag.ToString() == "Agrupar")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 1, busquedaConFiltros);
                }
                else if (btnAgrupar_consultarTest.Tag.ToString() == "Desagrupar")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 0, busquedaConFiltros);
                }
                else if (btnAgrupar_consultarTest.Tag.ToString() == "Agora")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 2, busquedaConFiltros);
                }

                this.Cursor = Cursors.Default;

                blockCmbIndexChanged = false;
            }
        }

        private void btnCerrarRMA_acer_Click(object sender, EventArgs e)
        {
            DialogResult confirm = MessageBox.Show("Este proceso cerrará el RMA y no se podrá modificar más, dejará de salir como opción en el desplegable.\n\n¿Estás realmente seguro de que deseas hacer esto?",
                                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if(confirm == DialogResult.Yes)
            {
                test.cierraAcer(cmbIdentificador_acer, cmbPallet_acer, dgvAcer, lblProcedencia_acer, tbObservaciones_acer, btnBuscar_acer, lblPallet_acer, lblNumPunteadas_acer);
            }
        }

        private void pnlGenerarExcelMKP_consultarVentaOnlineGeneral_Click(object sender, EventArgs e)
        {
            if(dgvConsultarVentaOnlineGeneral.SelectedRows.Count != 1)
            {
                MessageBox.Show("Es necesario seleccionar un RMA de Market Place para generar su informe.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if (!dgvConsultarVentaOnlineGeneral.SelectedRows[0].Cells["rma_consultarVentaOnlineGeneral"].Value.ToString().StartsWith("MKPAM"))
            {
                MessageBox.Show("El RMA seleccionado no se trata de un RMA de Market Place.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                AgregarIncidencia_validar filtrosSEB = new AgregarIncidencia_validar(9);
                filtrosSEB.Show();
            }
        }

        public Boolean buscarEntrada;

        private void cmbFechaEntrega_test_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (buscarEntrada)
            {
                test.buscaInformacionEntrada(cmbFechaEntrega_test.Text, cmbRMA_test.Text, tbNumCamion_test, tbDescripcion_test, tbObservacionesOficina_test);
            }
        }

        private void cmbFechaEntrada_consultarTest_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (!blockCmbIndexChanged)
            {
                int busquedaConFiltros = 1;

                if (cmbFechaEntrada_consultarTest.Text == "Todos")
                {
                    busquedaConFiltros = 0;
                    blockCmbIndexChanged = true;
                }

                this.Cursor = Cursors.WaitCursor;

                if (btnAgrupar_consultarTest.Tag.ToString() == "Agrupar")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 1, busquedaConFiltros);
                }
                else if (btnAgrupar_consultarTest.Tag.ToString() == "Desagrupar")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 0, busquedaConFiltros);
                }
                else if (btnAgrupar_consultarTest.Tag.ToString() == "Agora")
                {
                    consultar.cargarInfo_consultarTest(cmbRMA_consultarTest, tbCamion_consultarTest, tbNombre_consultarTest, cmbDiaTest_consultarTest, cmbManipulador_consultarTest, tbMoPed_consultarTest, dgvConsultarTest, tbNDevolucion_consultarTest, cmbFechaEntrada_consultarTest, tbObservaciones_consultarTest, tbObservacionesTest_consultarTest, cmbNumAlbaran_consultarTest, dtpFechaAbono_consultarTest, pnlAgora_consultarTest, 2, busquedaConFiltros);
                }

                try
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    String query = "";

                    if (int.Parse(cmbFechaEntrada_consultarTest.Text.Split(' ')[2]) == 1)
                    {
                        query = "SELECT numAlbaran, fechaAbono, observaciones FROM cabeceras_rma WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                    }
                    else
                    {
                        query = "SELECT numAbono AS numAlbaran, fechaAbono, observacionesAbono AS observaciones FROM entradas " +
                            "WHERE rma = '" + cmbRMA_consultarTest.Text + "' AND numEntrada = '" + int.Parse(cmbFechaEntrada_consultarTest.Text.Split(' ')[2]) + "'";
                    }

                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        cmbNumAlbaran_consultarTest.Text = mySqlDataReader["numAlbaran"].ToString();

                        try
                        {
                            dtpFechaAbono_consultarTest.Text = mySqlDataReader["fechaAbono"].ToString().Substring(0, 10);
                        }
                        catch (Exception) { }

                        tbObservaciones_consultarTest.Text = mySqlDataReader["observaciones"].ToString();
                    }
                    mySqlDataReader.Close();

                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                }
                catch (Exception) { }

                this.Cursor = Cursors.Default;

                blockCmbIndexChanged = false;
            }
        }

        private void cmbNumAlbaran_consultarTest_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (!blockCmbIndexChanged)
            {
                this.Cursor = Cursors.WaitCursor;

                consultar.cargaDatosAbono(cmbNumAlbaran_consultarTest.Text, tbObservaciones_consultarTest, dtpFechaAbono_consultarTest);

                this.Cursor = Cursors.Default;

                blockCmbIndexChanged = false;
            }
        }

        private void btnBuscar_noSebAlmacen_Click(object sender, EventArgs e)
        {
            validar.buscaRMANoSEb(dgvNoSebAlmacen, tbRMA_noSebAlmacen.Text);
        }

        private void pnlGeneraExcel_consultarRoturas_Click(object sender, EventArgs e)
        {
            if(dgvConsultarRoturas.RowCount == 0)
            {
                MessageBox.Show("No se ha cargado la información de ningún albarán de roturas.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                this.Cursor = Cursors.WaitCursor;

                
                String albaran = tbRMA_consultarLineasRoturas.Text;

                GeneraExcel generaExcel = new GeneraExcel();
                generaExcel.generaExcelRouturas(albaran, dgvConsultarRoturas);

                this.Cursor = Cursors.Default;
            }
        }

        private void btnControlAseo_ajustes_Click(object sender, EventArgs e)
        {
            if(pnlIconoAseo_ajustes.BackColor == Color.PaleGreen)
            {
                utiles.marcarEntradaAseo(idUsuario, "Entrada", pnlIconoAseo_ajustes, btnControlAseo_ajustes);
            }
            else
            {
                utiles.marcarEntradaAseo(idUsuario, "Salida", pnlIconoAseo_ajustes, btnControlAseo_ajustes);
            }
        }

        private void btnActualizarDestinosCMMF_config_Click(object sender, EventArgs e)
        {
            AbrirArchivo abrirArchivo = new AbrirArchivo(idUsuario, 2, null, null, null);
            abrirArchivo.Show();
        }

        private void cmbPalletDestinoCH_limpieza_DrawItem(object sender, DrawItemEventArgs e)
        {
            funcionDrawItemCompartida(sender, e);
        }

        private void cmbPalletDestinoCH_limpieza_SelectedIndexChanged(object sender, EventArgs e)
        {
            index = cmbPalletDestinoCH_limpieza.SelectedIndex;
            dgvLimpieza.Focus();
        }

        private void cmbFechaEntrada_vo_SelectedIndexChanged(object sender, EventArgs e)
        {
            test.cargaDatosEntradaVentaOnline(cmbIdentificadorAmznMkp_vo.Text, cmbFechaEntrada_vo.Text, tbDescripcion_vo, tbObservacionesOficina_vo);
        }

        private void pnlUnificarCamiones_camionesSalida_Click(object sender, EventArgs e)
        {
            validar.unificarCamionesSalida(dgvCamionesSalidaAlmacen, idUsuario);
        }

        private void btnAddReferencia_ajustes_Click(object sender, EventArgs e)
        {
            InsertLineaTest insertLineaTest = new InsertLineaTest(idUsuario, 1);
            insertLineaTest.ShowDialog();
        }

        private void cbFecha_consultarGestionAdicional_CheckedChanged(object sender, EventArgs e)
        {
            if(cbFecha_consultarGestionAdicional.Checked == true)
            {
                dtpFechaDesde_consultarGestionAdicional.Enabled = true;
                dtpFechaHasta_consultarGestionAdicional.Enabled = true;
            }
            else
            {
                dtpFechaDesde_consultarGestionAdicional.Enabled = false;
                dtpFechaHasta_consultarGestionAdicional.Enabled = false;
            }
        }

        private void btnAbonar_consultarAcer_Click(object sender, EventArgs e)
        {
            consultar.abonarAcer(tbRMALineas_consultarAcer.Text, idUsuario, btnAbonar_consultarAcer);
        }

        private void pnlAddCamion_consultarAcer_Click(object sender, EventArgs e)
        {
            if(dgvCabeceras_consultarAcer.SelectedRows.Count == 0)
            {
                MessageBox.Show("No se ha seleccionado ninguna línea a la cuál especificar camión.\n\n Por favor, seleccione una línea.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if (dgvCabeceras_consultarAcer.SelectedRows.Count > 1)
            {
                MessageBox.Show("Se ha seleccionado más de una línea.\n\n Por favor, seleccione solo una línea.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvCabeceras_consultarAcer, idUsuario, "Acer/Attento/Worten");
                especificacionFamilia.ShowDialog();
            }
        }

        private void btnBuscar_consultarCabeceraRoturas_Click(object sender, EventArgs e)
        {
            String whereQuery = "";

            if(tbRMA_consultarCabeceraRoturas.Text != "")
            {
                whereQuery += " AND rma LIKE '%" + tbRMA_consultarCabeceraRoturas.Text + "%'";
            }

            if(cbFechaEntrada_consultarCabeceraRoturas.Checked == true)
            {
                whereQuery += " AND (fechaEntrada >= '" + dtpFechaDesde_consultarCabeceraRoturas.Text + "' AND fechaEntrada <= '" + dtpFechaHasta_consultarCabeceraRoturas.Text + "') ";
            }
            else if(cbFechaAbono_consultarCabeceraRoturas.Checked == true)
            {
                whereQuery += " AND (fechaAbono >= '" + dtpFechaDesde_consultarCabeceraRoturas.Text + "' AND fechaAbono <= '" + dtpFechaHasta_consultarCabeceraRoturas.Text + "') ";
            }

            if (cbRoturas_consultarRoturas.Checked && !cbDtc_consultarRoturas.Checked)
            {
                whereQuery += " AND dtc = 'No'";
            }
            else if (!cbRoturas_consultarRoturas.Checked && cbDtc_consultarRoturas.Checked)
            {
                whereQuery += " AND dtc = 'Si'";
            }

            consultar.cargaCabecerasRoturas(dgvConsultarCabeceraRoturas, whereQuery);
        }

        private void pnlAddCamion_consultarCabeceraRoturas_Click(object sender, EventArgs e)
        {
            if (dgvConsultarCabeceraRoturas.SelectedRows.Count == 0)
            {
                MessageBox.Show("No se ha seleccionado ninguna línea a la cuál especificar camión.\n\n Por favor, seleccione una línea.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if (dgvConsultarCabeceraRoturas.SelectedRows.Count > 1)
            {
                MessageBox.Show("Se ha seleccionado más de una línea.\n\n Por favor, seleccione solo una línea.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvConsultarCabeceraRoturas, idUsuario, "Roturas");
                especificacionFamilia.ShowDialog();
            }
        }

        private void cbFechaEntrada_consultarCabeceraRoturas_CheckedChanged(object sender, EventArgs e)
        {
            if(cbFechaEntrada_consultarCabeceraRoturas.Checked == true)
            {
                cbFechaAbono_consultarCabeceraRoturas.Checked = false;
                dtpFechaDesde_consultarCabeceraRoturas.Enabled = true;
                dtpFechaHasta_consultarCabeceraRoturas.Enabled = true;
            }
            else
            {
                dtpFechaDesde_consultarCabeceraRoturas.Enabled = false;
                dtpFechaHasta_consultarCabeceraRoturas.Enabled = false;
            }
        }

        private void cbFechaAbono_consultarCabeceraRoturas_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaAbono_consultarCabeceraRoturas.Checked == true)
            {
                cbFechaEntrada_consultarCabeceraRoturas.Checked = false;
                dtpFechaDesde_consultarCabeceraRoturas.Enabled = true;
                dtpFechaHasta_consultarCabeceraRoturas.Enabled = true;
            }
            else
            {
                dtpFechaDesde_consultarCabeceraRoturas.Enabled = false;
                dtpFechaHasta_consultarCabeceraRoturas.Enabled = false;
            }
        }

        private void dgvConsultarCabeceraRoturas_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            tbRMA_consultarLineasRoturas.Text = dgvConsultarCabeceraRoturas.Rows[e.RowIndex].Cells["rma_cabecerasRoturas"].Value.ToString();
            consultar.cargaPalletsConsultarRoturas(tbRMA_consultarLineasRoturas.Text, cmbPallet_consultarRoturas);
            consultar.cargaInformacionRoturas(dgvConsultarRoturas, tbRMA_consultarLineasRoturas.Text, "", 
                tbObservacionesTest_consultarRoturas, tbObservaciones_consultarRoturas, tbDiaTest_consultarRoturas, dtpFechaAbono_consultarRoturas);

            pnlConsultarLineasRoturas.Visible = true;
            pnlConsultarCabecerasRoturas.Visible = false;
        }

        private void btnAtras_consultarLineasRoturas_Click(object sender, EventArgs e)
        {
            pnlConsultarLineasRoturas.Visible = false;
            pnlConsultarCabecerasRoturas.Visible = true;
        }

        private void pnlSalidaPallet_consultarPallet_Click(object sender, EventArgs e)
        {
            int error = 0;

            if(dgv_consultarPallet.SelectedRows.Count == 0)
            {
                error = 1;  goto finMarcarSalidaPallet;
            }
            else if(dgv_consultarPallet.SelectedRows.Count > 1)
            {
                error = 2; goto finMarcarSalidaPallet;
            }

            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgv_consultarPallet.SelectedRows[0].Cells["id_consultarPallet"].Value.ToString(), 
                dgv_consultarPallet.SelectedRows[0].Cells["nombre_consultarPallet"].Value.ToString(), idUsuario);
            especificacionFamilia.ShowDialog();

            finMarcarSalidaPallet:
            switch (error)
            {
                case 1:
                     MessageBox.Show("No se ha seleccionado ninguna línea a la cuál especificar fecha de salida del almacén.\n\n Por favor, seleccione una línea.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("Se han seleccionado más de una línea.Esta gestión solo se puede hacer de uno en uno.\n\nPor favor, seleccione solo una línea.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void pnlMarcarNoAbonado_consultarTest_Click(object sender, EventArgs e)
        {
            consultar.quitarEstadoAbonadoTest(cmbRMA_consultarTest.Text, idUsuario);
        }

        private void btnCambiarFamilia_ajustes_Click(object sender, EventArgs e)
        {
            InsertLineaTest insertLineaTest = new InsertLineaTest(idUsuario, 2);
            insertLineaTest.ShowDialog();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            //utiles.eliminarRegistrosAntiguos();
            utiles.mandarMailProduccion();
        }

        private DataGridViewCellEventArgs eAux = null;
        private void dgvInsertCamion_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if(e.ColumnIndex == dgvInsertCamion.Columns["insertar_llegada"].Index)
            {
                try
                {
                    if (dgvInsertCamion.Rows[e.RowIndex].Cells["insertar_llegada"].Value.ToString() == "True")
                    {
                        insert.desmarcarLlegadaRma(dgvInsertCamion.Rows[e.RowIndex].Cells["insertar_RMA"].Value.ToString());
                        eAux = e;
                    }
                }
                catch (NullReferenceException) { }
            }
        }

        private void pnlCambiarEntrada_consultarTest_Click(object sender, EventArgs e)
        {
            InsercionCampo insercionCampo = new InsercionCampo(idUsuario, dgvConsultarTest, cmbFechaEntrada_consultarTest);
            insercionCampo.ShowDialog();
        }

        private void pnlEliminarRMA_consultarRMA_Click(object sender, EventArgs e)
        {
            consultar.eliminarRMA(dgvConsultarLote, idUsuario);
        }

        private void pnlCambiarNombre_consultarCamion_Click(object sender, EventArgs e)
        {
            consultar.cambiarNombreCamionSalida(dgvConsultarCamion, idUsuario);
        }

        private void btnAdd_tiemposMedios_Click(object sender, EventArgs e)
        {
            if(tbReferencia_tiemposMedios.Text != "" && tbTiempoMedio_tiemposMedios.Text != "" && cmbProceso_tiemposMedios.Text != "")
            {
                try
                {
                    TimeSpan tiempoMedio = TimeSpan.Parse(tbTiempoMedio_tiemposMedios.Text);

                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    String query = "";

                    if (btnAdd_tiemposMedios.Text == "ACTUALIZAR")
                    {
                        query = "UPDATE tiempos_medios_test SET tiempoMedio = '" + tbTiempoMedio_tiemposMedios.Text + "' " +
                            "WHERE id = '" + lblIdFila_tiemposMedios.Text + "'";
                        btnCancelar_tiemposMedios.Visible = false;
                        tbReferencia_tiemposMedios.Enabled = true;
                        btnAdd_tiemposMedios.Text = "AÑADIR";
                    }
                    else
                    {
                        query = "INSERT INTO tiempos_medios_test (proceso, inicioReferencia, tiempoMedio) VALUES " +
                        "('" + cmbProceso_tiemposMedios.Text + "', '" + tbReferencia_tiemposMedios.Text + "', '" + tbTiempoMedio_tiemposMedios.Text + "')";
                    }

                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    tbReferencia_tiemposMedios.Text = "";
                    tbTiempoMedio_tiemposMedios.Text = "";
                    cmbProceso_tiemposMedios.SelectedIndex = 0;

                    consultar.cargaTiemposMedios(dgvTiemposMedios);

                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                }
                catch (Exception)
                {
                    MessageBox.Show("Has introducido un foramto de hora incorrecto.\n\nPor favor, introduzca la hora de la siguiente forma -> HH:mm:ss",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            else
            {
                MessageBox.Show("No has introducido toda la información.\n\nPor favor, introduce los dos datos requeridos.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void dgvTiemposMedios_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            tbReferencia_tiemposMedios.Text = dgvTiemposMedios.Rows[e.RowIndex].Cells["referencia_tiemposMedios"].Value.ToString();
            tbTiempoMedio_tiemposMedios.Text = dgvTiemposMedios.Rows[e.RowIndex].Cells["tiempoMedio_tiemposMedios"].Value.ToString();
            cmbProceso_tiemposMedios.SelectedItem = dgvTiemposMedios.Rows[e.RowIndex].Cells["proceso_tiemposMedios"].Value.ToString();

            tbReferencia_tiemposMedios.Enabled = false;
            btnCancelar_tiemposMedios.Visible = true;
            lblIdFila_tiemposMedios.Text = dgvTiemposMedios.Rows[e.RowIndex].Cells["id_tiemposMedios"].Value.ToString();
            btnAdd_tiemposMedios.Text = "ACTUALIZAR";
        }

        private void btnCancelar_tiemposMedios_Click(object sender, EventArgs e)
        {
            tbReferencia_tiemposMedios.Text = "";
            tbTiempoMedio_tiemposMedios.Text = "";
            cmbProceso_tiemposMedios.SelectedIndex = 0;

            tbReferencia_tiemposMedios.Enabled = true;
            btnCancelar_tiemposMedios.Visible = false;
            lblIdFila_tiemposMedios.Text = "";
            btnAdd_tiemposMedios.Text = "AÑADIR";
        }

        private void dgvTiemposMedios_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if(e.ColumnIndex == dgvTiemposMedios.Columns["eliminar_tiemposMedios"].Index)
            {
                DialogResult confirm = MessageBox.Show("¿Estás seguro que quieres eliminar el registro seleccionado permanentemente?",
                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if(confirm == DialogResult.Yes)
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    String query = "DELETE FROM tiempos_medios_test WHERE id = '" + dgvTiemposMedios.Rows[e.RowIndex].Cells["id_tiemposMedios"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    consultar.cargaTiemposMedios(dgvTiemposMedios);

                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                }
            }
        }

        private void tbNumPedido_consultar_TextChanged(object sender, EventArgs e)
        {

        }

        private void dgvConsultarLote_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void Interfaz_Principal_Load(object sender, EventArgs e)
        {

        }

        private void pnlHojaRuta_consultarRMA_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlGuardarDatos_consultar_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlGestionPortugal_consultarRMA_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlAnularRMA_consultar_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlGenerarExcelPortugal_consultarRMA_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlImprimirRMAs_consultar_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlEliminarRMA_consultarRMA_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlAddCamion_consultarAcer_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlAddCamion_consultarCabeceraRoturas_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlEditar_consultarNoSeb_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlCambiarEntrada_consultarTest_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlMarcarNoAbonar_consultarTest_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlCambiarPallet_consultarTest_Paint(object sender, PaintEventArgs e)
        {

        }

        private void btnCambiarRMA_consultarTest_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlAgora_consultarTest_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlAsignarRMA_consultarTest_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlTotalDestinos_consultarTest_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlCambiarNombre_consultarCamion_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlExcelCamion_consultarPallet_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlModificarFechaEntrega_consultar_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlReabrirPallet_consultarPallet_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlSalidaPallet_consultarPallet_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlCambiarNombre_consultarPallet_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlGenerarPackingList_consultarPallet_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlExportarInfoPallet_consultarPallet_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlControlGestion_consultarGestionAdicional_Paint(object sender, PaintEventArgs e)
        {

        }

        private void cmbNumCamion_validar_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void pnlIconoAseo_ajustes_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlActualizarMaestro_config_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnl_config_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnl_insertar_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnl_usuarios_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlHojaEnBlanco_test_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlMandarLineas_roturas_Paint(object sender, PaintEventArgs e)
        {

        }

        private void panel2_Paint(object sender, PaintEventArgs e)
        {

        }

        private void dgvInsertCamion_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.ColumnIndex == dgvInsertCamion.Columns["insertar_llegada"].Index)
                {
                    if (dgvInsertCamion.Rows[e.RowIndex].Cells["insertar_llegada"].Value.ToString() == "False")
                    {
                        dgvInsertCamion.Rows.RemoveAt(eAux.RowIndex);
                        eAux = null;
                    }
                }
            }
            catch (Exception) { }
        }

        private void pnlCambiarNombre_consultarPallet_Click(object sender, EventArgs e)
        {
            int error = 0;

            if (permisosCambiarNombres == "Si")
            {
                if (dgv_consultarPallet.SelectedRows.Count == 0)
                {
                    error = 1; goto finCambiarNombre;
                }

                if (dgv_consultarPallet.SelectedRows.Count > 1)
                {
                    error = 2; goto finCambiarNombre;
                }

                InsercionCampo insercionCampo = new InsercionCampo(idUsuario, dgv_consultarPallet);
                insercionCampo.ShowDialog();
            }
            else
            {
                error = 3;
            }

        finCambiarNombre:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha seleccionado ningún pallet al cual cambiarle el nombre.\n\nPor favor, seleccione un pallet.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 2:
                    MessageBox.Show("Se ha seleccionado más de un pallet.\n\nPor favor, seleccione solo un pallet.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 3:
                    MessageBox.Show("No tienes permisos para acceder a esta función.\n\nPóngase en contacto con oficina.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
            }
        }

        private void dgvCamionDev_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            utiles.visualizar_lineasPallet(dgvCamionDev, e, 1, "", idUsuario);
        }

        //Valida los camiones
        private void btn_confirmarValidar_Click(object sender, EventArgs e)
        {
            try
            {
                int error = 0, bultosTotales = 0;

                if(cmbNumCamion_validar.Text == "")
                {
                    error = 5; goto fin_validar;
                }

                DialogResult confirmar = MessageBox.Show("¿Estás seguro que deseas confirmar todos los RMA's que quedan en el camión: " + cmbNumCamion_validar.Text + "?",
                                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (confirmar == DialogResult.No)
                {
                    error = 2; goto fin_validar;
                }

                //Se necesitan dos conexiones mySql ya que se va a ejecutar unas querys dentro de un mySqlReader (que ya ocupa una conexión).
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                String query, estadoBulto = "";
                //long ultimoPallet = 0;

                String rma = "", agencia = "";
                Boolean mixto = false;

                //Limpiamos todos los elementos de array.
                arrPallets.Clear();

                //Comprueba si esta check y si la informacion ha sido rellenada o no.
                for (int i = 0; i < dgv_validar.RowCount; i++)
                {
                    try
                    {
                        if (dgv_validar.Rows[i].Cells["validar_confirmar"].Value.ToString() == "True")
                        {
                            try
                            {
                                if (dgv_validar.Rows[i].Cells["validar_numPallet"].Value.ToString() != "") { }
                            }
                            catch (NullReferenceException)
                            {
                                error = 1; goto fin_validar;
                            }

                            try
                            {
                                //Compruebo que si me introduce bultos cumpla el formato correcto
                                //1. Si me pone más especificaciones a parte de los bultos, que me lo separe con un espacio
                                //2. Me haya introducido correctamente los bultos, poniéndolos así: 14b, 2b, 1p, 11p, etc.
                                String bultos = dgv_validar.Rows[i].Cells["validar_bultos"].Value.ToString();
                                if (bultos != "")
                                {
                                    int hasta = 0;

                                    if(bultos.Length == 2)
                                    {
                                        hasta = 2;
                                    }
                                    else
                                    {
                                        hasta = 3;
                                    }

                                    if(bultos.Length > 3 && !bultos.Substring(2, 2).Contains(" "))
                                    {
                                        error = 4; goto fin_validar;
                                    }
                                    else if (!bultos.Substring(0, hasta).Contains("p") &&
                                    !bultos.Substring(0, hasta).Contains("P") &&
                                    !bultos.Substring(0, hasta).Contains("b") &&
                                    !bultos.Substring(0, hasta).Contains("B"))
                                    {
                                        error = 3; goto fin_validar;
                                    }
                                }
                            }
                            catch (NullReferenceException) { }
                        }
                    }
                    catch (NullReferenceException) { }
                }

                //Recorremos todo el dgv.
                for (int i = 0; i < dgv_validar.RowCount; i++)
                {
                    DataGridViewRow row = dgv_validar.Rows[i];

                    //Try catch que captura la excepcion lanzada al comprobar que el checkbox es false.
                    try
                    {
                        rma = row.Cells["validar_RMA"].Value.ToString();
                        String primeraFechaEntrega = "";

                        if (row.Cells["validar_confirmar"].Value.ToString() == "True")
                        {
                            //Comprobamos si se ha validado anteriormente el RMA para saber si se trata o no de una segunda entrada
                            query = "SELECT fechaEntrega, numEntradas FROM cabeceras_rma WHERE rma = '" + rma + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            int numEntradas = 0;

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                numEntradas = int.Parse(mySqlDataReader["numEntradas"].ToString());
                                primeraFechaEntrega = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                            }
                            mySqlDataReader.Close();

                            String numero_pallet = row.Cells["validar_numPallet"].Value.ToString();

                            mixto = false;
                            //Recorremos la lista para ver si ya existe, con la finalidad de comprobar si es mixto o no
                            for (int j = 0; j < arrPallets.Count; j++)
                            {
                                if (numero_pallet.Equals(arrPallets[j]))
                                {
                                    mixto = true;
                                }
                            }

                            query = "SELECT idPallet FROM pallets ORDER BY idPallet DESC LIMIT 1";
                            mySqlCommand = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            String idPallet = "", nombrePallet = "";
                            Boolean primerPallet = false;

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                idPallet = mySqlDataReader["idPallet"].ToString();
                            }
                            else
                            {
                                primerPallet = true;
                                idPallet = "8400000000017";
                            }
                            mySqlDataReader.Close();

                            Boolean rmaValidado = false;

                            query = "SELECT idPallet, bultos FROM pallet_lote WHERE rma = '" + rma + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            String bultosQuery = "";

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                bultosQuery = mySqlDataReader["bultos"].ToString();
                                rmaValidado = true;
                            }
                            mySqlDataReader.Close();

                            if (!mixto)
                            {
                                arrPallets.Add(numero_pallet);

                                if (!primerPallet)
                                {
                                    Utiles utiles = new Utiles();
                                    idPallet = utiles.calculaUltimoDigitoCodigo(idPallet);
                                }

                                //Cogemos el último nombre del pallet de tipo Pre test
                                query = "SELECT nombrePallet FROM pallets WHERE tipoPallet = 'Pre test' ORDER BY idPallet DESC LIMIT 1";
                                mySqlCommand = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();
                                    nombrePallet = mySqlDataReader["nombrePallet"].ToString();

                                    String[] infoPallet = nombrePallet.Split('-');
                                    int newIndex = int.Parse(infoPallet[1]) + 1;
                                    nombrePallet = infoPallet[0] + "-" + newIndex.ToString();
                                }
                                else
                                {
                                    nombrePallet = "Pre test-1";
                                }
                                mySqlDataReader.Close();

                                //Si rmaValidado es false significa que es la primera vez que se valida este RMA, por lo tanto creo el pallet
                                if (!rmaValidado)
                                {
                                    //Creamos un pallet de tipo pre test que llevara asignados todos los lotes validados. Comprobamos si es por agencia o no.
                                    query = "INSERT INTO PALLETS (idPallet, nombrePallet, localizacion, tipoPallet) VALUES ('" + idPallet + "', '" + nombrePallet + "', 'Almacen interior', 'Pre test')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                            }
                            else
                            {
                                //Recogemos el id del pallet que es mixto.
                                query = "SELECT idPallet FROM pallet_lote " +
                                    " WHERE numero_pallet = '" + numero_pallet + "'" +
                                    " ORDER BY idPallet DESC LIMIT 1";
                                mySqlCommand = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();
                                    idPallet = mySqlDataReader["idPallet"].ToString();
                                }
                                mySqlDataReader.Close();
                            }

                            //Comprobamos el color, y dependiendo del color en el que se encuentre se le asigna en que estado se encuentra.
                            if (dgv_validar.Rows[i].Cells["validar_estado"].Style.BackColor == Color.FromArgb(255, 200, 230, 201))
                            {
                                estadoBulto = "Perfecto";
                            }
                            else if (dgv_validar.Rows[i].Cells["validar_estado"].Style.BackColor == Color.FromArgb(255, 255, 224, 178))
                            {
                                estadoBulto = "Manipulado";
                            }
                            else
                            {
                                estadoBulto = "Mal";
                            }

                            String fechaEntrega = "";

                            if(cmbNumCamion_validar.Text != "")
                            {
                                query = "SELECT fechaEntrega FROM cabecera_camion WHERE idCamion = (SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + cmbNumCamion_validar.Text.Split('-')[1] + "' " +
                               "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbNumCamion_validar.Text.Split('-')[0] + "') " +
                               "AND fechaEntrega LIKE '" + DateTime.Today.ToString("yyyy") + "%')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();
                                    fechaEntrega = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                                    fechaEntrega = fechaEntrega.Split('/')[2] + "-" + fechaEntrega.Split('/')[1] + "-" + fechaEntrega.Split('/')[0];
                                }
                                else
                                {
                                    fechaEntrega = DateTime.Today.ToString("yyyy-MM-dd");
                                }
                                mySqlDataReader.Close();
                            }
                            else
                            {
                                fechaEntrega = DateTime.Today.ToString("yyyy-MM-dd");
                            }

                            Boolean validarCorrecto = true;
                            /*
                            //Si se trata de una segunda entrada realizaremos las operaciones necesarias
                            if (numEntradas > 1)
                            {
                                validarCorrecto = false;
                                String listaEntradas = "1. " + primeraFechaEntrega + "\n";

                                query = "SELECT numEntrada, fecha FROM entradas WHERE rma = '" + rma + "' ORDER BY numEntrada";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    while (mySqlDataReader.Read())
                                    {
                                        listaEntradas += mySqlDataReader["numEntrada"].ToString() + ". " + mySqlDataReader["fecha"].ToString().Substring(0, 10) + "\n";
                                    }

                                }
                                mySqlDataReader.Close();

                                DialogResult confirm = MessageBox.Show("El RMA " + rma + " tiene " + numEntradas + " entrada/s reigstrada/s:\n\n" + listaEntradas + " \n¿Deseas marcar una nueva entrada?",
                                           "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                                numEntradas = numEntradas + 1;

                                if (confirm == DialogResult.Yes)
                                {
                                    validarCorrecto = true;

                                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                    "VALUES('" + idUsuario + "', 'Marcada una nueva entrada, la número: " + numEntradas + ", para el RMA " + rma + "', '" + DateTime.Now + "', 'Almacen')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();

                                    String camion = "Agencia";
                                    if (cmbNumCamion_validar.Text != "")
                                    {
                                        camion = cmbNumCamion_validar.Text.Split('-')[1] + ". " + cmbNumCamion_validar.Text.Split('-')[0];
                                    }

                                    query = "INSERT INTO entradas (rma, numEntrada, fecha, numCamion, informacion) " +
                                    "VALUES('" + rma + "', '" + numEntradas + "', '" + fechaEntrega + "', '" + camion + "', '" + row.Cells["validar_numPallet"].Value.ToString() + ": " + row.Cells["validar_bultos"].Value.ToString() + "')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                else
                                {
                                    error = -1;
                                }
                            }
                            */
                            if(validarCorrecto == true)
                            {
                                //Actualizamos la cabecera para establecer que el pedido ya se encuentra en el almacén
                                if (numEntradas > 1)
                                {
                                    query = "UPDATE cabeceras_rma SET estado = 'En almacen' WHERE rma = '" + rma + "'";
                                }
                                else
                                {
                                    query = "UPDATE cabeceras_rma SET estado = 'En almacen', estadoBulto = '" + estadoBulto + "', fechaEntrega = '" + fechaEntrega + "' WHERE rma = '" + rma + "'";
                                }
                                mySqlCommand = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand.ExecuteNonQuery();

                                String bultos = dgv_validar.Rows[i].Cells["validar_bultos"].Value.ToString();

                                if (bultos.Length == 3)
                                {
                                    bultosTotales += int.Parse(bultos.Substring(0, 2));
                                }
                                else if (bultos.Length == 2)
                                {
                                    bultosTotales += int.Parse(bultos.Substring(0, 1));
                                }
                                else
                                {
                                    if (bultos.Split(' ')[0].Length == 3)
                                    {
                                        bultosTotales += int.Parse(bultos.Split(' ')[0].Substring(0, 2));
                                    }
                                    else
                                    {
                                        bultosTotales += int.Parse(bultos.Split(' ')[0].Substring(0, 1));
                                    }
                                }

                                agencia = "No";

                                //Comprobamos si es por agencia o no
                                if (cmbNumCamion_validar.Text == "")
                                {
                                    agencia = "Si";
                                }

                                if (!rmaValidado)
                                {
                                    //Si rmaValidado es false significa que es la primera vez que se valida este RMA, por lo tanto creo la relación entre el pallet y el RMA
                                    query = "INSERT INTO pallet_lote (rma, idPallet, numero_pallet, bultos, Agencia) VALUES ('" + rma + "', '" + idPallet + "', '" + numero_pallet + "', '" + bultos + "', '" + agencia + "')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                else
                                {
                                    /*
                                     * YA NO HARÍA FALTA CALCULAR LOS BULTOS QUE SE AÑADEN AL RMA, DEBIDO
                                     * QUE LOS SEPARAREMOS POR ENTRADAS
                                     * 
                                    int numBultos = 0;

                                    //Si han introducido en la BBDD el siguiente formato:  12b o 11B, 14p o 10P
                                    if (bultosQuery.Length == 3)
                                    {
                                        numBultos = int.Parse(bultosQuery.Substring(0, 2));
                                    }
                                    //Si ha introducido en la BBDD el siguiente formato:  9b o 3B, 1p o 4P
                                    else if (bultosQuery.Length == 2)
                                    {
                                        numBultos = int.Parse(bultosQuery.Substring(0, 1));
                                    }
                                    //Si ha introducido en la BBDD el siguiente formato:  enumeración bultos/pallets + texto
                                    //Ejemplos:  7b 18-19-21, 1p SIN ABRIR, etc...
                                    else
                                    {
                                        String infoBultos = bultosQuery.ToString().Split(' ')[0];

                                        if (infoBultos.Length == 3)
                                        {
                                            numBultos = int.Parse(bultosQuery.Substring(0, 2));
                                        }
                                        else if (infoBultos.Length == 2)
                                        {
                                            numBultos = int.Parse(bultosQuery.Substring(0, 1));
                                        }
                                    }

                                    if (bultos.Length == 3)
                                    {
                                        numBultos += int.Parse(bultos.Substring(0, 2));
                                    }
                                    else if (bultos.Length == 2)
                                    {
                                        numBultos += int.Parse(bultos.Substring(0, 1));
                                    }
                                    else
                                    {
                                        String infoBultos = bultos.ToString().Split(' ')[0];

                                        if (infoBultos.Length == 3)
                                        {
                                            numBultos += int.Parse(infoBultos.Substring(0, 2));
                                        }
                                        else if (infoBultos.Length == 2)
                                        {
                                            numBultos += int.Parse(infoBultos.Substring(0, 1));
                                        }
                                    }

                                    //bultos = numBultos + especificacionBultos;

                                    query = "UPDATE pallet_lote SET bultos = '" + numBultos + "' " +
                                            "WHERE rma = '" + rma + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand.ExecuteNonQuery();
                                    */
                                }

                                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                "VALUES('" + idUsuario + "', 'Validado el RMA: " + rma + " con la opción de confirmar perteneciente al camion: " + cmbNumCamion_validar.Text + " " +
                                "con la información número pallet: " + row.Cells["validar_numPallet"].Value.ToString() + " y bultos: " +
                                row.Cells["validar_bultos"].Value.ToString() + "', '" + DateTime.Now + "', 'Almacen')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                        }
                    }
                    catch (NullReferenceException) 
                    {
                        /*
                        query = "UPDATE cabeceras_rma SET estado = 'En proceso' WHERE rma = '" + rma + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand.ExecuteNonQuery();

                        //Eliminamos también la línea porque si no no podrá añadirse a otro camión
                        query = "DELETE FROM linea_camion WHERE rma = '" + rma + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand.ExecuteNonQuery();

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                       "VALUES('" + idUsuario + "', 'Marcado como que no ha llegado y devuelto a \"En proceso\" el RMA: " + rma + " con la opción de confirmar perteneciente al camion: " + cmbNumCamion_validar.Text + "', '" + DateTime.Now + "', 'Almacen')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                        */
                    }
                }

                /*
                //Esto solo lo haremos si no viene por agencia, debido a que por agencia no habría que hacer un update de ningún camión
                if (agencia == "No")
                {
                    //Cogemos el último idCamion que nos sale por si el mismo rma se ha asociado a dos camiones (raro, pero puede pasar)
                    query = "UPDATE cabecera_camion SET validado = 1, bultosTotales = (bultosTotales + " + bultosTotales + ") WHERE idCamion = " +
                        "(SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + cmbNumCamion_validar.Text.Split('-')[1] + "' AND idTransporte = " +
                        "(SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbNumCamion_validar.Text.Split('-')[0] + "') AND fechaEntrega LIKE " +
                        "'" + DateTime.Today.ToString("yyyy") + "%')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection2);
                    mySqlCommand.ExecuteNonQuery();
                }
                */

            fin_validar:
                if (error > 0)
                {
                    switch (error)
                    {
                        case 1:
                            MessageBox.Show("Es necesario introducir en todos los registros el número de pallet.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;
                        case 2:
                            //No hago nada, aquí entrará cuando le de a que no quiere confirmar definitivamente la validación.
                            break;
                        case 3:
                            MessageBox.Show("El formato introducido de bultos es incorrecto, por favor, introduzca el siguiente formato:\n" +
                                "4b, 15b, 1p, 12p.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            break;
                        case 4:
                            MessageBox.Show("Si vas a introducir información adicional en los bultos deja un espacio entre medias:\n" +
                                "4b 89-91, 15b Informacion, etc.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            break;
                        case 5:
                            MessageBox.Show("El botón de confirmar solo debe utilizarse para confirmar camiones, para confirmar por agencia usa el botón de validar línea.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            break;
                    }
                }
                else
                {
                    DateTime ahora = DateTime.Now;

                    /*
                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                       "VALUES('" + idUsuario + "', 'Validado el camion con el Numero de camion: " + cmbNumCamion_validar.Text + "', '" + ahora + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                    

                    MessageBox.Show("Información validada correctamente",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    */

                    validar.cargaComboBoxValidar(cmbNumCamion_validar);
                    dgv_validar.Rows.Clear();
                    lbl_empresa_transporte.Text = "";
                    lbl_fecha_llegada.Text = "";
                    cmbNumCamion_validar.Text = "";
                    cmbNumCamion_validar.Enabled = true;
                    cmbNumCamion_validar.DropDownStyle = ComboBoxStyle.DropDownList;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al validar el camión. Por favor, contacte con FTP Computers.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }
    }
}
