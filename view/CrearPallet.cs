using Gestor_Monal.controller;
using Gestor_Monal.model;
using Gestor_Monal_prueba.controller;
using Gestor_Monal_prueba.utilities;
using MySql.Data.MySqlClient;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Printing;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace Gestor_Monal_prueba.view
{
    //Ventana para abrir un pallet nuevo y cerrar el anterior en test
    public partial class CrearPallet : Form
    {
        private Test test = new Test();
        private int tipo, tipo2, idUsuario;
        private String cmmf;

        //Variables de conexion.
        private MySqlConnection mySqlConection = null, mySqlConection2 = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand, mySqlCommand2;
        private MySqlDataReader mySqlDataReader, mySqlDataReader2;

        private ComboBox cmbPallet_testIris;
        private ComboBox cmbPalletDestinoB_limpieza;
        private ComboBox cmbPalletDestinoRe_limpieza;
        private ComboBox cmbPalletDestinoCH_limpieza;

        //Tipo = Si entra con el botón de abrir pallet o cerrar pallet (1 = Abrir, Else = Cerrar)
        //Tìpo2 = Si entra desde los botones de test, limpieza, o PN (1 = test, 2 = limpieza, 3 = PN)
        public CrearPallet(ComboBox cmbPallet_testIris, ComboBox cmbPalletDestinoB_limpieza, ComboBox cmbPalletDestinoRe_limpieza, ComboBox cmbPalletDestinoCH_limpieza, int tipo, int tipo2, int idUsuario, String cmmf)
        {
            InitializeComponent();
            this.cmbPallet_testIris = cmbPallet_testIris;
            this.cmbPalletDestinoB_limpieza = cmbPalletDestinoB_limpieza;
            this.cmbPalletDestinoRe_limpieza = cmbPalletDestinoRe_limpieza;
            this.cmbPalletDestinoCH_limpieza = cmbPalletDestinoCH_limpieza;
            this.tipo = tipo;
            this.tipo2 = tipo2;
            this.idUsuario = idUsuario;
            this.cmmf = cmmf;

            pnlMandarLineas.Visible = false;
            pnlHistoricoArtLimp.Visible = false;
            pnlGestionNoSebAlmacen.Visible = false;
            lblAsociacion_abrir.Visible = false;
            cmbAsociacion_abrir.Visible = false;
            pnlAddPalletsCamion.Visible = false;

            if (tipo == 1)
            {
                pnlAbrirPallet.Visible = true;
                pnlCerrarPallet.Visible = false;
            }
            else
            {
                pnlAbrirPallet.Visible = false; 
                pnlCerrarPallet.Visible = true;
                test.cargaComboBoxCrearPallet(cmbCerrarPallet_crearPallet, tipo2);
            }
            cargaComboBoxTipoPallets();
        }

        private DataGridView dgv;
        private String rmaGlobal;
        private int idUser;
        private int rehacer;
        private String diaTest;
        private Label lblNumTests_test;
        public CrearPallet(DataGridView dgv, String rma, int idUser, String diaTest, Label lblNumTests_test, int rehacer, Boolean descatalogadas)
        {
            this.dgv = dgv;
            this.rmaGlobal = rma;
            this.idUser = idUser;
            this.rehacer = rehacer;
            this.diaTest = diaTest;
            this.lblNumTests_test = lblNumTests_test;

            InitializeComponent();
            pnlAbrirPallet.Visible = false;
            pnlCerrarPallet.Visible = false;
            pnlMandarLineas.Visible = true;
            pnlHistoricoArtLimp.Visible = false;
            pnlGestionNoSebAlmacen.Visible = false;
            pnlConsultarDatosAlmacenNoSeb.Visible = false;
            pnlAddPalletsCamion.Visible = false;

            tbNumLineas_mandarLineas.Text = dgv.SelectedRows.Count.ToString();
            cargaPalletsDestino("", descatalogadas);
        }

        public CrearPallet(DataGridView dgv, String conclusionFinal, ComboBox cmbPallet_apartado, int idUsuario)
        {
            InitializeComponent();

            this.dgv = dgv;
            //Uso este comboBox para no crear otro
            this.cmbPallet_testIris = cmbPallet_apartado;
            this.idUsuario = idUsuario;

            pnlAbrirPallet.Visible = false;
            pnlCerrarPallet.Visible = false;
            pnlMandarLineas.Visible = true;
            pnlHistoricoArtLimp.Visible = false;
            pnlGestionNoSebAlmacen.Visible = false;
            pnlConsultarDatosAlmacenNoSeb.Visible = false;
            pnlAddPalletsCamion.Visible = false;

            tbNumLineas_mandarLineas.Text = dgv.SelectedRows.Count.ToString();
            cargaPalletsDestino(conclusionFinal, false);
        }

        public CrearPallet(int idUser)
        {
            InitializeComponent();

            this.idUser = idUser;

            pnlAbrirPallet.Visible = false;
            pnlCerrarPallet.Visible = false;
            pnlMandarLineas.Visible = false;
            pnlHistoricoArtLimp.Visible = true;
            pnlGestionNoSebAlmacen.Visible = false;
            pnlConsultarDatosAlmacenNoSeb.Visible = false;
            pnlAddPalletsCamion.Visible = false;

            cargaHistorico();
        }

        private DataGridViewCellEventArgs eDgvNoSebAlmacen;

        public CrearPallet(int idUser, DataGridView dgvNoSebAlmacen, DataGridViewCellEventArgs e)
        {
            InitializeComponent();

            this.idUser = idUser;
            this.dgv = dgvNoSebAlmacen;
            this.eDgvNoSebAlmacen = e;

            pnlAbrirPallet.Visible = false;
            pnlCerrarPallet.Visible = false;
            pnlMandarLineas.Visible = false;
            pnlHistoricoArtLimp.Visible = false;
            pnlGestionNoSebAlmacen.Visible = true;
            pnlConsultarDatosAlmacenNoSeb.Visible = false;
            pnlAddPalletsCamion.Visible = false;

            inicializaNoSebAlmacen();
        }

        public CrearPallet(int idMercancia, String aux)
        {
            InitializeComponent();

            pnlAbrirPallet.Visible = false;
            pnlCerrarPallet.Visible = false;
            pnlMandarLineas.Visible = false;
            pnlHistoricoArtLimp.Visible = false;
            pnlGestionNoSebAlmacen.Visible = false;
            pnlConsultarDatosAlmacenNoSeb.Visible = true;
            pnlAddPalletsCamion.Visible = false;

            cargaDatosFinalesAlmacenNoSeb(idMercancia);
        }

        private int idCamion;
        private Mostrar_Lineas_Pallet mostrar_lineas_pallet;

        public CrearPallet(int idCamion, int idUsuario, String totalPalletsActuales, Mostrar_Lineas_Pallet mostrar_lineas_pallet)
        {
            InitializeComponent();

            this.idUsuario = idUsuario;
            this.idCamion = idCamion;
            this.mostrar_lineas_pallet = mostrar_lineas_pallet;

            tbPalletsActuales_palletsCamion.Text = totalPalletsActuales;

            pnlAbrirPallet.Visible = false;
            pnlCerrarPallet.Visible = false;
            pnlMandarLineas.Visible = false;
            pnlHistoricoArtLimp.Visible = false;
            pnlGestionNoSebAlmacen.Visible = false;
            pnlConsultarDatosAlmacenNoSeb.Visible = false;
            pnlAddPalletsCamion.Visible = true;

            cargaDatosInicialesPalletsCamion();
        }

        private String nombrePallet = "";

        public CrearPallet(int idUsuario, DataGridView dgv_lineasPallet, String nombrePallet)
        {
            InitializeComponent();

            this.idUsuario = idUsuario;
            this.dgv = dgv_lineasPallet;
            this.nombrePallet = nombrePallet;

            pnlMandarLineas.Visible = true;

            cargaPalletsDestino("", true);

            tbNumLineas_mandarLineas.Text = dgv_lineasPallet.SelectedRows.Count.ToString();
        }

        private void cargaComboBoxTipoPallets()
        {
            cmbAbrirPallet_abrir.Items.Clear();
            String query = "noQuery";
            ComboBox cmb;

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if (tipo == 1)
                {
                    if (tipo2 == 1)
                    {
                        query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'Test'";
                    }
                    else if (tipo2 == 2)
                    {
                        query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'Limpieza'";
                    }
                    else
                    {
                        cargaTiposPN(cmbAbrirPallet_abrir);
                    }
                    cmb = cmbAbrirPallet_abrir;
                }
                else
                {
                    if (tipo2 == 1)
                    {
                        query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'Test'";
                    }
                    else if (tipo2 == 2)
                    {
                        query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'Limpieza'";
                    }
                    else
                    {
                        cargaTiposPN(cmbTipoPallet_crearPallet);
                    }
                    cmb = cmbTipoPallet_crearPallet;
                }

                if (query != "noQuery")
                {
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            cmb.Items.Add(mySqlDataReader["nombrePallet"].ToString());
                        }

                    }
                    mySqlDataReader.Close();
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar los nombres de pallet. Contacte con FTP Computers.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        private void cmbAbrirPallet_abrirSelectedIndexChanged(object sender, EventArgs e)
        {
            cargaCmbEspecificaciones(cmbAbrirPallet_abrir, cmbEspecificacion_abrir, lblEspecificacion_abrir, lblUdMax_abrir, tbUdMax_abrir);
        }

        private void cmbTipoPallet_crearPalletSelectedIndexChanged(object sender, EventArgs e)
        {
            cargaCmbEspecificaciones(cmbTipoPallet_crearPallet, cmbEspecificacion_cerrar, lblEspecificacion_cerrar, lblUdMax_cerrar, tbUdMax_cerrar);
        }

        private void cargaCmbEspecificaciones(ComboBox cmbTipoPallet, ComboBox cmbEspecificaciones, Label lblEspecificaciones, Label lblUdMax, TextBox tbUdMax)
        {
            String query = "noQuery";

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                lblUdMax.Visible = false;
                tbUdMax.Visible = false;

                if (cmbTipoPallet.Text == "C")
                {
                    lblEspecificaciones.Visible = true;
                    cmbEspecificaciones.Visible = true;
                    cmbEspecificaciones.DropDownStyle = ComboBoxStyle.DropDownList;
                    cmbEspecificaciones.Items.Clear();

                    query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'C'";
                }
                else if (cmbTipoPallet.Text == "PBT")
                {
                    lblEspecificaciones.Visible = true;
                    cmbEspecificaciones.Visible = true;
                    cmbEspecificaciones.DropDownStyle = ComboBoxStyle.DropDownList;
                    cmbEspecificaciones.Items.Clear();

                    query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'PBT'";
                }
                else if (cmbTipoPallet.Text.ToLower().Contains("especial"))
                {
                    lblEspecificaciones.Visible = true;
                    cmbEspecificaciones.Visible = true;

                    if(tipo2 == 3)
                    {
                        cmbEspecificaciones.DropDownStyle = ComboBoxStyle.DropDownList;
                        query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'Especial'";
                    }
                    else
                    {
                        cmbEspecificaciones.DropDownStyle = ComboBoxStyle.DropDown;
                    }

                    cmbEspecificaciones.Items.Clear();
                }
                else if (cmbTipoPallet.Text == "PPA")
                {
                    lblEspecificaciones.Visible = true;
                    cmbEspecificaciones.Visible = true;
                    cmbEspecificaciones.DropDownStyle = ComboBoxStyle.DropDown;
                    cmbEspecificaciones.Items.Clear();

                    lblUdMax.Visible = true;
                    tbUdMax.Visible = true;
                    tbUdMax.Text = "";

                    if (pnlCerrarPallet.Visible == true)
                    {
                        try
                        {
                            cmbEspecificaciones.Text = cmbCerrarPallet_crearPallet.Text.Split('-')[0].Split(' ')[1];
                        }
                        catch (Exception) { }
                    }
                }
                else if (cmbTipoPallet.Text == "PB")
                {
                    lblEspecificaciones.Visible = true;
                    cmbEspecificaciones.Visible = true;
                    cmbEspecificaciones.DropDownStyle = ComboBoxStyle.DropDownList;
                    cmbEspecificaciones.Items.Clear();

                    query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'PB'";
                }
                else
                {
                    lblEspecificaciones.Visible = false;
                    cmbEspecificaciones.Visible = false;
                }

                if (query != "noQuery")
                {
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            cmbEspecificaciones.Items.Add(mySqlDataReader["nombrePallet"].ToString());
                        }
                    }
                    mySqlDataReader.Close();
                }

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            catch(Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar las especificaciones de este tipo de pallet. Contacte con FTP Computers.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        //Cierra el pallet antiguo seleccionado y crea uno nuevo dado el tipo que se desea crear, asignando el nombre a partir del anterior.
        private void btnConfirmar_crearPallet_Click(object sender, EventArgs e)
        {
            int error = 0;
            String idPallet = "", nombrePallet = "", nombrePalletCerrado = "", query = "", textoHistorico = "";

            try
            {
                if(cmbCerrarPallet_crearPallet.Text == "")
                {
                    error = 1; goto finConfirmar;
                }
                else if (cmbTipoPallet_crearPallet.Text == "Especial" && cmbEspecificacion_cerrar.Text == "")
                {
                    error = 3; goto finConfirmar;
                }
                else if (cmbTipoPallet_crearPallet.Text == "PBT" && cmbEspecificacion_cerrar.Text == "")
                {
                    error = 4; goto finConfirmar;
                }
                else
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                    if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                    nombrePalletCerrado = cmbCerrarPallet_crearPallet.Text;
                    String tipoPalletCerrado = "PN";
                    String palabraPalletCerrado = "PN FINAL%";
                    String tipoCamionSalida = "", queryCamionSalida = "";

                    //Si se trata de un pallet de PN o PB tendremos que darle su identificador final, el cual no se sabe hasta que se cierra.
                    if ((nombrePalletCerrado.Contains("PN ") && !nombrePalletCerrado.Contains("PN 25")) || nombrePalletCerrado.Contains("PB-"))
                    {
                        if (nombrePalletCerrado.Contains("PB-"))
                        {
                            palabraPalletCerrado = "PB FINAL%";
                            tipoPalletCerrado = "PB";
                        }

                        query = "SELECT nombrePallet FROM pallets WHERE nombrePallet LIKE '" + palabraPalletCerrado + "' ORDER BY idPallet DESC LIMIT 500";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        int ultimoPallet = 0, numeroPallet = 0;

                        if (mySqlDataReader.HasRows)
                        {
                            while (mySqlDataReader.Read())
                            {
                                numeroPallet = int.Parse(mySqlDataReader["nombrePallet"].ToString().Split('-')[1]);

                                if (ultimoPallet < numeroPallet)
                                {
                                    ultimoPallet = numeroPallet;
                                }
                            }

                            nombrePalletCerrado = tipoPalletCerrado + " FINAL-" + (ultimoPallet + 1);
                        }
                        else
                        {
                            nombrePalletCerrado = tipoPalletCerrado + " FINAL-1";
                        }
                        mySqlDataReader.Close();

                        switch (tipoPalletCerrado)
                        {
                            case "PB":
                            case "PN":
                                tipoCamionSalida = "B";
                                break;
                        }

                        if (tipoCamionSalida != "")
                        {
                            //Si el camion es de los siguientes tipos comprobamos que haya un camión creado del tipo equivalente, debido a que puede haber un envió mixto
                            //y que actualmente de dichos tipos no haya ninguno, por lo que si se da el caso cambiaremos el tipo de envío por AB.
                            if (tipoCamionSalida == "B" || tipoCamionSalida == "A")
                            {
                                query = "SELECT idCamion FROM cabecera_camion WHERE tipoCamion = 'Salida' AND cerrado = 'No' AND tipoEnvio = '" + tipoCamionSalida + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (!mySqlDataReader.HasRows)
                                {
                                    tipoCamionSalida = "AB";
                                }
                                mySqlDataReader.Close();
                            }

                            queryCamionSalida = ", idCamionSalida = (SELECT idCamion FROM cabecera_camion WHERE tipoCamion = 'Salida' " +
                                "AND cerrado = 'No' AND tipoEnvio = '" + tipoCamionSalida + "' ORDER BY idCamion DESC LIMIT 1)";
                        }

                        //Cierra el pallet anterior
                        query = "UPDATE pallets SET cerrado = 1, nombrePallet = '" + nombrePalletCerrado + "', nombrePalletAntiguo = '" + cmbCerrarPallet_crearPallet.Text + "', " +
                            "fechaCerrado = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'" + queryCamionSalida + " WHERE nombrePallet = '" + cmbCerrarPallet_crearPallet.Text + "'";
                        textoHistorico = " y cambiado el nombre por: " + nombrePalletCerrado;
                    }
                    else
                    {
                        //Cierra el pallet anterior

                        query = "SELECT tipoPallet FROM pallets WHERE nombrePallet LIKE '" + nombrePalletCerrado + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            tipoPalletCerrado = mySqlDataReader["tipoPallet"].ToString();

                            if(tipoPalletCerrado.Contains("PN "))
                            {
                                tipoPalletCerrado = "PN";
                            }
                            else if (tipoPalletCerrado.Contains("PPA"))
                            {
                                tipoPalletCerrado = "PPA";
                            }

                            switch (tipoPalletCerrado)
                            {
                                case "CH":
                                    tipoCamionSalida = "CH";
                                    break;
                                case "ST":
                                case "PB":
                                case "PN":
                                    tipoCamionSalida = "B";
                                    break;
                                case "C":
                                    tipoCamionSalida = "C";
                                    break;
                                case "PA":
                                    tipoCamionSalida = "A";
                                    break;
                                case "PPA":
                                    tipoCamionSalida = "PPA";
                                    break;
                            }

                            if (tipoCamionSalida != "")
                            {
                                //Si el camion es de los siguientes tipos comprobamos que haya un camión creado del tipo equivalente, debido a que puede haber un envió mixto
                                //y que actualmente de dichos tipos no haya ninguno, por lo que si se da el caso cambiaremos el tipo de envío por AB.
                                if (tipoCamionSalida == "B" || tipoCamionSalida == "A")
                                {
                                    query = "SELECT idCamion FROM cabecera_camion WHERE tipoCamion = 'Salida' AND cerrado = 'No' AND tipoEnvio = '" + tipoCamionSalida + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                    if (!mySqlDataReader2.HasRows)
                                    {
                                        tipoCamionSalida = "AB";
                                    }
                                    mySqlDataReader2.Close();
                                }

                                queryCamionSalida = ", idCamionSalida = (SELECT idCamion FROM cabecera_camion WHERE tipoCamion = 'Salida' " +
                                    "AND cerrado = 'No' AND tipoEnvio = '" + tipoCamionSalida + "' ORDER BY idCamion DESC LIMIT 1)";
                            }
                        }
                        mySqlDataReader.Close();

                        query = "UPDATE pallets SET cerrado = 1, fechaCerrado = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'" + queryCamionSalida + " WHERE nombrePallet = '" + cmbCerrarPallet_crearPallet.Text + "'";
                    }
                   
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    if(tipoCamionSalida != "")
                    {
                        int cantidadTotalPallets = 0, totalPalletsActuales = 0;

                        query = "SELECT cantidadPallets FROM tipos_camiones_salida WHERE tipoEnvio = '" + tipoCamionSalida + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            cantidadTotalPallets = int.Parse(mySqlDataReader["cantidadPallets"].ToString());
                        }
                        mySqlDataReader.Close();

                        query = "SELECT COUNT(*) AS totalPallets FROM pallets WHERE idCamionSalida = (SELECT idCamion FROM cabecera_camion WHERE tipoCamion = 'Salida' " +
                            "AND cerrado = 'No' AND tipoEnvio = '" + tipoCamionSalida + "' ORDER BY idCamion DESC LIMIT 1)";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            totalPalletsActuales = int.Parse(mySqlDataReader["totalPallets"].ToString());
                        }
                        mySqlDataReader.Close();

                        if (totalPalletsActuales == cantidadTotalPallets)
                        {
                            query = "UPDATE cabecera_camion SET cerrado = 'PV' WHERE idCamion = (SELECT idCamion FROM cabecera_camion WHERE tipoCamion = 'Salida' " +
                                "AND cerrado = 'No' AND tipoEnvio = '" + tipoCamionSalida + "' ORDER BY idCamion DESC LIMIT 1)";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            String orQuery = "";

                            if(tipoCamionSalida == "A")
                            {
                                orQuery = " OR tipoEnvio = 'B'";
                            }
                            else if(tipoCamionSalida == "B")
                            {
                                orQuery = " OR tipoEnvio = 'A'";
                            }

                            query = "SELECT NCamion FROM cabecera_camion WHERE tipoEnvio = '" + tipoCamionSalida + "'" + orQuery + " ORDER BY idCamion DESC LIMIT 1";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            int nCamion = 0;

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();

                                nCamion = int.Parse(mySqlDataReader["NCamion"].ToString()) + 1;
                            }
                            else
                            {
                                nCamion = 1;
                            }
                            mySqlDataReader.Close();

                            if (tipoCamionSalida == "AB")
                            {
                                query = "INSERT INTO cabecera_camion (NCamion, fechaEntrega, idTransporte, bultosTotales, Validado, tipoCamion, numEntradas, nombreCamion, fechaCreacion, tipoEnvio, cerrado) " +
                                    "VALUES ('" + nCamion + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '6', '0', '0', 'Salida', '1', " +
                                    "'Envío " + nCamion + " A', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', 'A', 'No')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "INSERT INTO cabecera_camion (NCamion, fechaEntrega, idTransporte, bultosTotales, Validado, tipoCamion, numEntradas, nombreCamion, fechaCreacion, tipoEnvio, cerrado) " +
                                    "VALUES ('" + nCamion + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '6', '0', '0', 'Salida', '1', " +
                                    "'Envío " + nCamion + " B', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', 'B', 'No')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                            else
                            {
                                query = "INSERT INTO cabecera_camion (NCamion, fechaEntrega, idTransporte, bultosTotales, Validado, tipoCamion, numEntradas, nombreCamion, fechaCreacion, tipoEnvio, cerrado) " +
                                    "VALUES ('" + nCamion + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '0', '0', '0', 'Salida', '1', " +
                                    "'Envío " + nCamion + " " + tipoCamionSalida + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '" + tipoCamionSalida + "', 'No')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                        }
                    }

                    error = -1;

                    DateTime ahora = DateTime.Now;
                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                            "VALUES('" + idUsuario + "', 'Pallet cerrado: " + cmbCerrarPallet_crearPallet.Text + textoHistorico + "', '" + ahora + "', 'Pallet')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    //En el caso de ser un PN, como se cambia el nombre a PN FINAL, habrá que imprimir una nueva etiqueta para el pallet cerrado.
                    if (nombrePalletCerrado.Contains("PN FINAL") || nombrePalletCerrado.Contains("PB FINAL"))
                    {
                        GeneraPDF generaPDF = new GeneraPDF();
                        generaPDF.generaPDFCarteleraPallet(nombrePalletCerrado, idUsuario);

                        String idPalletPNFinal = "";

                        query = "SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePalletCerrado + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            idPalletPNFinal = mySqlDataReader["idPallet"].ToString();
                        }
                        mySqlDataReader.Close();

                        try
                        {
                            string filePath = Directory.GetCurrentDirectory() + "\\etibar\\etiqueta";
                            StreamWriter sw = new StreamWriter(filePath);

                            sw.WriteLine("^Q21,3\n^W108\n^H8\n^P1\n^S4\n^AD\n^C1\n^R8\n~Q+0\n^O0\n^D0\n^E18\n~R255\n^L\nDy2-me-dd\nTh:m:s\n" +
                            "BE,122,57,2,2,78,0,1," + idPalletPNFinal + "\n" +
                            "AB,62,27,1,1,0,0E," + nombrePalletCerrado + "\n" +
                            "AB,380,141,1,1,0,0E," + idUsuario + "\n" +
                            "BE,508,58,2,2,78,0,1," + idPalletPNFinal + "\n" +
                            "AB,448,28,1,1,0,0E," + nombrePalletCerrado + "\n" +
                            "AB,766,142,1,1,0,0E," + idUsuario + "\nE\n");

                            sw.Close();
                            System.Diagnostics.Process.Start(Directory.GetCurrentDirectory() + "\\etibar\\copieti.bat");
                            Thread.Sleep(1000);
                        }
                        catch (Exception)
                        {
                            error = 2; goto finConfirmar;
                        }
                    }

                    if (cmbTipoPallet_crearPallet.Text != "")
                    {
                        error = 0;
                        query = "SELECT idPallet FROM pallets ORDER BY idPallet DESC LIMIT 1";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            idPallet = mySqlDataReader["idPallet"].ToString();
                            Utiles utiles = new Utiles();
                            idPallet = utiles.calculaUltimoDigitoCodigo(idPallet);
                        }
                        else
                        {
                            idPallet = "8400000000017";
                        }
                        mySqlDataReader.Close();

                        String tipoPallet = "";

                        if (tipo2 == 3)
                        {
                            String[] infoPN = cmbTipoPallet_crearPallet.Text.Split('.');
                            tipoPallet = infoPN[0];
                        }
                        else if (cmbTipoPallet_crearPallet.Text.Contains("PPA") && cmbEspecificacion_cerrar.Text != "")
                        {
                            tipoPallet = "PPA " + cmbEspecificacion_cerrar.Text;
                        }
                        else
                        {
                            String[] infoPallet = cmbTipoPallet_crearPallet.Text.Split('-');
                            tipoPallet = infoPallet[0];
                        }

                        int totalFinales = 0;

                        if(tipoPallet == "PB" || tipoPallet.StartsWith("PN "))
                        {
                            query = "SELECT COUNT(*) AS totalFinales FROM pallets WHERE tipoPallet = '" + tipoPallet + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                totalFinales = int.Parse(mySqlDataReader["totalFinales"].ToString());
                            }
                            mySqlDataReader.Close();
                        }

                        //Anteriormente numerabamos todos los plallets de C con un mismo número, dando igual el subtipo. Al hacer el cambio a numeraciones finales nos dimos cuenta
                        //de que cada subtipo tenía su identificador que iba aumentando. Por lo que se cambia esto y se identifica cuándo es tipo C, para hacer el cálculo correcto
                        //del nuevo nombre del pallet.
                        String nombrePalletC = "";
                        if (tipoPallet == "C")
                        {
                            query = "SELECT nombrePallet FROM pallets " +
                                "WHERE nombrePallet LIKE '%" + cmbEspecificacion_cerrar.Text + "%' AND tipoPallet = 'C' " +
                                "ORDER BY idPallet DESC LIMIT 1";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                nombrePalletC = mySqlDataReader["nombrePallet"].ToString();
                            }
                            mySqlDataReader.Close();

                            nombrePallet = "C-0" + (int.Parse(nombrePalletC.Split('.')[0].Split('-')[1]) + 1).ToString();
                        }
                        //En caso de que  
                        else
                        {
                            //Cogemos el último nombre del pallet del tipo correspondiente
                            query = "SELECT nombrePallet FROM pallets WHERE tipoPallet = '" + tipoPallet + "' AND nombrePallet NOT LIKE 'PN FINAL%' AND nombrePallet NOT LIKE 'PB FINAL%' ORDER BY idPallet DESC LIMIT 1";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                nombrePallet = mySqlDataReader["nombrePallet"].ToString();

                                String[] infoPallet = nombrePallet.Split('-');
                                int newIndex = 0;

                                if (infoPallet[1].Contains("."))
                                {
                                    String[] infoPallet2 = infoPallet[1].Split('.');
                                    newIndex = int.Parse(infoPallet2[0]) + 1 + totalFinales;
                                }
                                else
                                {
                                    newIndex = int.Parse(infoPallet[1]) + 1 + totalFinales;
                                }

                                if (tipoPallet.Contains("PN ") || tipoPallet == "PB")
                                {
                                    nombrePallet = infoPallet[0] + "-" + (totalFinales + 1);
                                }
                                else
                                {
                                    nombrePallet = infoPallet[0] + "-" + newIndex.ToString();
                                }
                            }
                            else if (tipoPallet.Contains("PN ") || tipoPallet == "PB")
                            {
                                mySqlDataReader.Close();

                                query = "SELECT nombrePalletAntiguo FROM pallets WHERE tipoPallet = '" + tipoPallet + "' ORDER BY idPallet DESC LIMIT 1";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();
                                    nombrePallet = mySqlDataReader["nombrePalletAntiguo"].ToString();

                                    String[] infoPallet = nombrePallet.Split('-');
                                    int newIndex = 0;

                                    if (infoPallet[1].Contains("."))
                                    {
                                        String[] infoPallet2 = infoPallet[1].Split('.');
                                        newIndex = int.Parse(infoPallet2[0]) + 1;
                                    }
                                    else
                                    {
                                        newIndex = int.Parse(infoPallet[1]) + 1;
                                    }

                                    if (tipoPallet.Contains("PN ") || tipoPallet == "PB")
                                    {
                                        nombrePallet = infoPallet[0] + "-" + (totalFinales + 1);
                                    }
                                    else
                                    {
                                        nombrePallet = infoPallet[0] + "-" + newIndex.ToString();
                                    }
                                }
                                else
                                {
                                    nombrePallet = tipoPallet + "-1";
                                }
                            }
                            else
                            {
                                nombrePallet = tipoPallet + "-1";
                            }
                            mySqlDataReader.Close();
                        }

                        if (cmbEspecificacion_cerrar.Visible == true && cmbEspecificacion_cerrar.Text != ""
                            && !cmbTipoPallet_crearPallet.Text.Contains("PPA"))
                        {
                            if (cmbAsociacion_cerrar.Text != "")
                            {
                                nombrePallet = nombrePallet + ". A " + cmbAsociacion_cerrar.Text;
                            }
                            else
                            {
                                nombrePallet = nombrePallet + ". " + cmbEspecificacion_cerrar.Text;
                            }
                        }
                        else if (nombrePallet.Contains("PN"))
                        {
                            query = "SELECT nombreEtiqueta FROM tipos_pallet_pn WHERE tipoPallet = '" + tipoPallet + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                nombrePallet = nombrePallet + ". " + mySqlDataReader["nombreEtiqueta"].ToString();
                            }
                            mySqlDataReader.Close();
                        }

                        int udMax = 0;
                        try
                        {
                            if (tbUdMax_cerrar.Visible == true)
                            {
                                udMax = int.Parse(tbUdMax_cerrar.Text);
                            }
                        }
                        catch (Exception)
                        {
                            udMax = 0;
                        }
                        
                        String color = lblEjemplo_cerrar.ForeColor.Name;

                        //Si no se ha elegido color le asignamos el negro.
                        if (color == "ControlText")
                        {
                            color = "ff000001";
                        }

                        String palletLimpieza = "No";
                        if (tipo2 == 2)
                        {
                            if (nombrePallet.Contains("NS") || nombrePallet.Contains("SA") || nombrePallet.Contains("CE") || nombrePallet.Contains("COC"))
                            {
                                palletLimpieza = "No";
                            }
                            else
                            {
                                palletLimpieza = "Si";
                            }
                        }

                        if (tipoPallet == "PN Especial")
                        {
                            tipoPallet = "Especial";
                            palletLimpieza = "PN";
                        }

                        //Inserta el nuevo pallet en la BBDD
                        query = "INSERT INTO pallets (idPallet, nombrePallet, localizacion, tipoPallet, color, cerrado, gestionPN, udMax, limpieza, fechaAbierto, idCamionSalida) " +
                            "VALUES ('" + idPallet + "', '" + nombrePallet + "', 'Zona de Test', '" + tipoPallet + "', '" + color + "', '0', '0', '" + udMax + "', '" + palletLimpieza + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '1')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        try
                        {
                            string filePath = Directory.GetCurrentDirectory() + "\\etibar\\etiqueta";
                            StreamWriter sw = new StreamWriter(filePath);

                            sw.WriteLine("^Q21,3\n^W108\n^H8\n^P1\n^S4\n^AD\n^C1\n^R8\n~Q+0\n^O0\n^D0\n^E18\n~R255\n^L\nDy2-me-dd\nTh:m:s\n" +
                            "BE,122,57,2,2,78,0,1," + idPallet + "\n" +
                            "AB,62,27,1,1,0,0E," + nombrePallet + "\n" +
                            "AB,380,141,1,1,0,0E," + idUsuario + "\n" +
                            "BE,508,58,2,2,78,0,1," + idPallet + "\n" +
                            "AB,448,28,1,1,0,0E," + nombrePallet + "\n" +
                            "AB,766,142,1,1,0,0E," + idUsuario + "\nE\n");

                            sw.Close();
                            System.Diagnostics.Process.Start(Directory.GetCurrentDirectory() + "\\etibar\\copieti.bat");
                        }
                        catch (Exception)
                        {
                            error = 2; goto finConfirmar;
                        }

                        if(udMax == 0)
                        {
                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                "VALUES('" + idUsuario + "', 'Pallet abierto: " + nombrePallet + "', '" + ahora + "', 'Pallet')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                        else
                        {
                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                "VALUES('" + idUsuario + "', 'Pallet abierto: " + nombrePallet + " con " + udMax + " de unidades máximas.', '" + ahora + "', 'Pallet')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                    }
                }

            //Control de errores
            finConfirmar:
                switch (error)
                {
                    case 0:
                        MessageBox.Show("Pallet cerrado y abierto correctamente",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        GeneraPDF generaPDF = new GeneraPDF();
                        generaPDF.generaPDFCarteleraPallet(nombrePallet, idUsuario);

                        Test test = new Test();
                        this.Dispose();
                        break;
                    case -1:
                        MessageBox.Show("Pallet cerrado correctamente",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        Test test2 = new Test();
                        this.Dispose();
                        break;
                    case 1:
                        MessageBox.Show("Es necesario seleccionar el pallet a cerrar para continuar.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("Se ha producido un error al generar las etiquetas para el pallet recién creado.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        this.Dispose();
                        break;

                    case 3:
                        MessageBox.Show("Para crear un pallet de tipo especial es necesario agregar una especificación.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 4:
                        MessageBox.Show("Se ha seleccionado un PBT y no se ha especificado el tipo.\n\nPor favor, especifique el tipo.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }

                if(error == 0 || error == -1)
                {
                    GeneraPDF generaPDF = new GeneraPDF();
                    generaPDF.generaPDF(nombrePalletCerrado, idUsuario, false);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al abrir el nuevo pallet. Por favor, contacte con FTP Computers.\n\nError: "+ ex.Message,
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (tipo2 == 1)
                {
                    test.cargaComboBoxTestIris(cmbPallet_testIris, "", cmmf);
                }
                else
                {
                    test.cargaComboBoxLimpieza(cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza);
                }

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }

        private void btnConfirmar_abrir_Click(object sender, EventArgs e)
        {
            int error = 0;
            String idPallet = "", nombrePallet = "";

            try
            {
                if (cmbAbrirPallet_abrir.Text == "") 
                {
                    error = 1; goto finConfirmar;
                }
                else if (cmbAbrirPallet_abrir.Text == "Especial" && cmbEspecificacion_abrir.Text == "")
                {
                    error = 3; goto finConfirmar;
                }
                else if(cmbAbrirPallet_abrir.Text == "PBT" && cmbEspecificacion_abrir.Text == "")
                {
                    error = 4; goto finConfirmar;
                } 

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT idPallet FROM pallets ORDER BY idPallet DESC LIMIT 1";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    idPallet = mySqlDataReader["idPallet"].ToString();
                    Utiles utiles = new Utiles();
                    idPallet = utiles.calculaUltimoDigitoCodigo(idPallet);
                }
                else
                {
                    idPallet = "8400000000017";
                }
                mySqlDataReader.Close();

                String tipoPallet = "";

                if(tipo2 == 3)
                {
                    String[] infoPN = cmbAbrirPallet_abrir.Text.Split('.');
                    tipoPallet = infoPN[0];
                }
                else if (cmbAbrirPallet_abrir.Text.Contains("PPA") && cmbEspecificacion_abrir.Text != "")
                {
                    tipoPallet = "PPA " + cmbEspecificacion_abrir.Text;
                }
                else
                {
                    String[] infoPallet = cmbAbrirPallet_abrir.Text.Split('-');
                    tipoPallet = infoPallet[0];
                }

                int totalFinales = 0;
                if(tipoPallet == "PB" || tipoPallet.StartsWith("PN "))
                {
                    query = "SELECT COUNT(*) AS totalFinales FROM pallets WHERE tipoPallet = '" + tipoPallet + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        totalFinales = int.Parse(mySqlDataReader["totalFinales"].ToString());
                    }
                    mySqlDataReader.Close();
                }

                //Anteriormente numerabamos todos los plallets de C con un mismo número, dando igual el subtipo. Al hacer el cambio a numeraciones finales nos dimos cuenta
                //de que cada subtipo tenía su identificador que iba aumentando. Por lo que se cambia esto y se identifica cuándo es tipo C, para hacer el cálculo correcto
                //del nuevo nombre del pallet.
                String nombrePalletC = "";
                if(tipoPallet == "C")
                {
                    query = "SELECT nombrePallet FROM pallets " +
                        "WHERE nombrePallet LIKE '%" + cmbEspecificacion_abrir.Text + "%' AND tipoPallet = 'C' " +
                        "ORDER BY idPallet DESC LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        nombrePalletC = mySqlDataReader["nombrePallet"].ToString();
                    }
                    mySqlDataReader.Close();

                    nombrePallet = "C-0" + (int.Parse(nombrePalletC.Split('.')[0].Split('-')[1]) + 1).ToString();
                }
                else
                {
                    //Cogemos el último nombre del pallet del tipo correspondiente
                    query = "SELECT nombrePallet FROM pallets WHERE tipoPallet = '" + tipoPallet + "' AND nombrePallet NOT LIKE 'PN FINAL%' AND nombrePallet NOT LIKE 'PB FINAL%' ORDER BY idPallet DESC LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        nombrePallet = mySqlDataReader["nombrePallet"].ToString();

                        String[] infoPallet = nombrePallet.Split('-');
                        int newIndex = 0;

                        if (infoPallet[1].Contains("."))
                        {
                            String[] infoPallet2 = infoPallet[1].Split('.');
                            newIndex = int.Parse(infoPallet2[0]) + 1;
                        }
                        else
                        {
                            newIndex = int.Parse(infoPallet[1]) + 1;
                        }

                        if (tipoPallet.Contains("PN ") || tipoPallet == "PB")
                        {
                            nombrePallet = infoPallet[0] + "-" + (totalFinales + 1);
                        }
                        else
                        {
                            nombrePallet = infoPallet[0] + "-" + newIndex.ToString();
                        }

                    }
                    else if(tipoPallet.Contains("PN ") || tipoPallet == "PB")
                    {
                        mySqlDataReader.Close();

                        query = "SELECT nombrePalletAntiguo FROM pallets WHERE tipoPallet = '" + tipoPallet + "' ORDER BY idPallet DESC LIMIT 1";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            nombrePallet = mySqlDataReader["nombrePalletAntiguo"].ToString();

                            String[] infoPallet = nombrePallet.Split('-');
                            int newIndex = 0;

                            if (infoPallet[1].Contains("."))
                            {
                                String[] infoPallet2 = infoPallet[1].Split('.');
                                newIndex = int.Parse(infoPallet2[0]) + 1;
                            }
                            else
                            {
                                newIndex = int.Parse(infoPallet[1]) + 1;
                            }

                            if (tipoPallet.Contains("PN ") || tipoPallet == "PB")
                            {
                                nombrePallet = infoPallet[0] + "-" + (totalFinales + 1);
                            }
                            else
                            {
                                nombrePallet = infoPallet[0] + "-" + newIndex.ToString();
                            }
                        }
                        else
                        {
                            nombrePallet = tipoPallet + "-1";
                        }
                    }
                    else
                    {
                        nombrePallet = tipoPallet + "-1";
                    }
                    mySqlDataReader.Close();
                }

                if (cmbEspecificacion_abrir.Visible == true && cmbEspecificacion_abrir.Text != ""
                   && !cmbAbrirPallet_abrir.Text.Contains("PPA"))
                {
                    if(cmbAsociacion_abrir.Text != "")
                    {
                        nombrePallet = nombrePallet + ". A " + cmbAsociacion_abrir.Text;
                    }
                    else
                    {
                        nombrePallet = nombrePallet + ". " + cmbEspecificacion_abrir.Text;
                    }
                }
                else if (nombrePallet.Contains("PN"))
                {
                    query = "SELECT nombreEtiqueta FROM tipos_pallet_pn WHERE tipoPallet = '" + tipoPallet + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        nombrePallet = nombrePallet + ". " + mySqlDataReader["nombreEtiqueta"].ToString();
                    }
                    mySqlDataReader.Close();
                }

                int udMax = 0;
                try
                {
                    if (tbUdMax_abrir.Visible == true)
                    {
                        udMax = int.Parse(tbUdMax_abrir.Text);
                    }
                }
                catch (Exception)
                {
                    udMax = 0;
                }

                //String[] infoPallet = nombrePallet.Split('-');
                String color = lblEjemplo_abrir.ForeColor.Name;

                //Si no se ha elegido color le asignamos el negro.
                if (color == "ControlText")
                {
                    color = "ff000001";
                }

                String palletLimpieza = "No";
                if(tipo2 == 2)
                {
                    if(nombrePallet.Contains("NS") || nombrePallet.Contains("SA") || nombrePallet.Contains("CE") || nombrePallet.Contains("COC"))
                    {
                        palletLimpieza = "No";
                    }
                    else{
                        palletLimpieza = "Si";
                    }
                }

                if(tipoPallet == "PN Especial")
                {
                    tipoPallet = "Especial";
                    palletLimpieza = "PN";
                }

                //Inserta el nuevo pallet en la BBDD
                query = "INSERT INTO pallets (idPallet, nombrePallet, localizacion, tipoPallet, color, cerrado, gestionPN, udMax, limpieza, fechaAbierto, idCamionSalida) " +
                    "VALUES ('" + idPallet + "', '" + nombrePallet + "', 'Zona de Test', '" + tipoPallet + "', '" + color + "', '0', '0', '" + udMax + "', '" + palletLimpieza + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '1')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                try
                {
                    string filePath = Directory.GetCurrentDirectory() + "\\etibar\\etiqueta";
                    StreamWriter sw = new StreamWriter(filePath);
                    sw.WriteLine("^Q21,3\n^W108\n^H8\n^P1\n^S4\n^AD\n^C1\n^R8\n~Q+0\n^O0\n^D0\n^E18\n~R255\n^L\nDy2-me-dd\nTh:m:s\n" +
                    "BE,122,57,2,2,78,0,1," + idPallet + "\n" +
                    "AB,62,27,1,1,0,0E," + nombrePallet + "\n" +
                    "AB,380,141,1,1,0,0E," + idUsuario + "\n" +
                    "BE,508,58,2,2,78,0,1," + idPallet + "\n" +
                    "AB,448,28,1,1,0,0E," + nombrePallet + "\n" +
                    "AB,766,142,1,1,0,0E," + idUsuario + "\nE\n");

                    sw.Close();
                    System.Diagnostics.Process.Start(Directory.GetCurrentDirectory() + "\\etibar\\copieti.bat");
                }
                catch (Exception)
                {
                    error = 2; goto finConfirmar;
                }

                DateTime ahora = DateTime.Now;

                if (udMax == 0)
                {
                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                        "VALUES('" + idUsuario + "', 'Pallet abierto: " + nombrePallet + "', '" + ahora + "', 'Pallet')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
                else
                {
                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                        "VALUES('" + idUsuario + "', 'Pallet abierto: " + nombrePallet + " con " + udMax + " de unidades máximas.', '" + ahora + "', 'Pallet')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }

            //Control de errores
            finConfirmar:
                switch (error)
                {
                    case 0:
                        MessageBox.Show("Pallet abierto correctamente",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        GeneraPDF generaPDF = new GeneraPDF();
                        generaPDF.generaPDFCarteleraPallet(nombrePallet, idUsuario);

                        Test test = new Test();
                        this.Dispose();
                        break;
                    case 1:
                        MessageBox.Show("Es necesario seleccionar un tipo de pallet para continuar.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("Se ha producido un error al generar las etiquetas para el pallet recién creado.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        this.Dispose();
                        break;

                    case 3:
                        MessageBox.Show("Para crear un pallet de tipo especial es necesario agregar una especificación.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 4:
                        MessageBox.Show("Se ha seleccionado un PBT y no se ha especificado el tipo.\n\nPor favor, especifique el tipo.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al abrir el nuevo pallet. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (tipo2 == 1)
                {
                    test.cargaComboBoxTestIris(cmbPallet_testIris, "", cmmf);
                }
                else
                {
                    test.cargaComboBoxLimpieza(cmbPalletDestinoB_limpieza, cmbPalletDestinoRe_limpieza, cmbPalletDestinoCH_limpieza);
                }

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void cargaTiposPN(ComboBox cmbTipoPalletAbrir)
        {
            cmbTipoPalletAbrir.Items.Clear();

            if(tipo == 1)
            {
                lblTipoPallet_abrir.Location = new Point(148, 15);
                cmbTipoPalletAbrir.Location = new Point(16, 55);
            }
            else
            {
                lblTipoPallet_cerrar.Location = new Point(155, 55);
                cmbTipoPalletAbrir.Location = new Point(16, 83);
                cmbEspecificacion_cerrar.Location = new Point(176, 125);
                lblEspecificacion_cerrar.Location = new Point(29, 130);
                cmbAsociacion_cerrar.Location = new Point(176, 165);
                lblAsociacion_cerrar.Location = new Point(29, 170);
            }
            cmbTipoPalletAbrir.Size = new Size(475, 26);

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT tipoPallet, nombrePN FROM tipos_pallet_pn";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            String nombrePN = "";
            
            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    if(mySqlDataReader["nombrePN"].ToString() == "")
                    {
                        nombrePN = mySqlDataReader["tipoPallet"].ToString();
                    }
                    else
                    {
                        nombrePN = mySqlDataReader["tipoPallet"].ToString() + ". " + mySqlDataReader["nombrePN"].ToString();
                    }
                    
                    cmbTipoPalletAbrir.Items.Add(nombrePN);
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        private void cmbEspecificacion_abrir_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbEspecificacion_abrir.Text == "Asociacion")
            {
                lblAsociacion_abrir.Visible = true;
                cmbAsociacion_abrir.Visible = true;

                cmbAsociacion_abrir.Items.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'Asociacion'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        cmbAsociacion_abrir.Items.Add(mySqlDataReader["nombrePallet"].ToString());
                    }
                }
                mySqlDataReader.Close();

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            else
            {
                lblAsociacion_abrir.Visible = false;
                cmbAsociacion_abrir.Visible = false;
            }
        }

        private void cmbEspecificacion_cerrar_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbEspecificacion_cerrar.Text == "Asociacion")
            {
                lblAsociacion_cerrar.Visible = true;
                cmbAsociacion_cerrar.Visible = true;

                cmbAsociacion_cerrar.Items.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'Asociacion'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        cmbAsociacion_cerrar.Items.Add(mySqlDataReader["nombrePallet"].ToString());
                    }
                }
                mySqlDataReader.Close();

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            else
            {
                lblAsociacion_cerrar.Visible = false;
                cmbAsociacion_cerrar.Visible = false;
            }
        }

        //------------------------------------FUNCIONES BOTONES DE COLORES------------------------------------------

        private void pnlColor_Click(object sender, EventArgs e)
        {
            Panel pnlColor = ((Panel)sender);

            if(pnlAbrirPallet.Visible == true)
            {
                lblEjemplo_abrir.Visible = true;
                lblEjemplo_abrir.ForeColor = pnlColor.BackColor;
            }
            else
            {
                lblEjemplo_cerrar.Visible = true;
                lblEjemplo_cerrar.ForeColor = pnlColor.BackColor;
            }
        }

        private void cmbCerrarPallet_crearPallet_DrawItem(object sender, DrawItemEventArgs e)
        {
            
            ComboBox combo;

            try
            {
                combo = (ComboBox)sender;


                if(e.Index != index)
                {
                    e.DrawBackground();
                }

                Pallet pdt = (Pallet)combo.Items[e.Index];

                Brush brush = new SolidBrush(pdt.ColorPallet);
                
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                e.Graphics.DrawString(pdt.NombrePallet, combo.Font, brush, e.Bounds.X, e.Bounds.Y);

            }
            catch (Exception){}
            
        }
        private int index;
        private void cmbCerrarPallet_crearPallet_SelectedIndexChanged(object sender, EventArgs e)
        {
            index = cmbCerrarPallet_crearPallet.SelectedIndex;
            cmbTipoPallet_crearPallet.Focus();
        }

        //------------------------------------MANDAR LINEAS------------------------------------------

        private void cargaPalletsDestino(String conclusionFinal, Boolean descatalogadas)
        {
            try
            {
                cmbPallets_mandarLineas.Items.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT nombrePallet, color FROM `pallets` " +
                    "WHERE (tipoPallet = 'CH' OR tipoPallet = 'PA' OR tipoPallet LIKE 'PPA%' OR tipoPallet = 'PNT' OR tipoPallet = 'ST' OR tipoPallet = 'Especial') " +
                    "AND cerrado = 0 ORDER BY tipoPallet";

                if (conclusionFinal != "")
                {
                    String whereQuery = "";

                    if (conclusionFinal == "PNT")
                    {
                        whereQuery = " OR tipoPallet LIKE 'PN %'";
                    }

                    if (conclusionFinal == "PPA")
                    {
                        conclusionFinal = "PPA%";
                    }

                    query = "SELECT nombrePallet, color FROM `pallets` WHERE (tipoPallet LIKE '" + conclusionFinal + "'" + whereQuery + " OR tipoPallet LIKE 'CH') AND cerrado = 0 ORDER BY tipoPallet";
                }
                else if (descatalogadas)
                {
                    query = "SELECT nombrePallet, color FROM `pallets` WHERE (tipoPallet LIKE 'CH' OR tipoPallet LIKE 'Especial') AND cerrado = 0 ORDER BY nombrePallet";
                }

                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    List<Pallet> pallets = new List<Pallet>();

                    while (mySqlDataReader.Read())
                    {
                        String nombrePallet = mySqlDataReader["nombrePallet"].ToString();

                        if (nombrePallet != "")
                        {
                            String colorRegistro = "#" + mySqlDataReader["color"].ToString().Substring(2);
                            Color colorcito = ColorTranslator.FromHtml(colorRegistro);

                            Pallet newPallet = new Pallet(nombrePallet, colorcito);
                            pallets.Add(newPallet);
                        }
                    }

                    cmbPallets_mandarLineas.DataSource = pallets;
                    cmbPallets_mandarLineas.DisplayMember = "nombrePallet";
                    cmbPallets_mandarLineas.ValueMember = "colorPallet";

                    cmbPallets_mandarLineas.DrawMode = DrawMode.OwnerDrawVariable;
                    cmbPallets_mandarLineas.SelectedItem = null;
                }
                mySqlDataReader.Close();

                /*String query = "SELECT nombrePallet, color FROM `pallets` " +
                    "WHERE (tipoPallet = 'CH' OR tipoPallet = 'PA' OR tipoPallet = 'PPA' OR tipoPallet = 'PNT' OR tipoPallet = 'ST') " +
                    "AND cerrado = 0 ORDER BY tipoPallet";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    List<Pallet> pallets = new List<Pallet>();

                    while (mySqlDataReader.Read())
                    {
                        String nombrePallet = mySqlDataReader["nombrePallet"].ToString();
                        String colorRegistro = "#" + mySqlDataReader["color"].ToString().Substring(2);
                        Color colorcito = ColorTranslator.FromHtml(colorRegistro);

                        Pallet newPallet = new Pallet(nombrePallet, colorcito);
                        pallets.Add(newPallet);
                    }

                    cmbPallets_mandarLineas.DataSource = pallets;
                    cmbPallets_mandarLineas.DisplayMember = "nombrePallet";
                    cmbPallets_mandarLineas.ValueMember = "colorPallet";

                    cmbPallets_mandarLineas.DrawMode = DrawMode.OwnerDrawVariable;
                    cmbPallets_mandarLineas.SelectedItem = null;
                }
                mySqlDataReader.Close();*/

            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar el ComboBox de Pallets en la ventana mandar lineas. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void cmbPallets_mandarLineas_SelectedIndexChanged(object sender, EventArgs e)
        {
            index = cmbPallets_mandarLineas.SelectedIndex;
            btnConfirmar_mandarLineas.Focus();

            if (cmbPallets_mandarLineas.Text.Contains("Especial"))
            {
                lblConclusionFinal_mandarLineas.Visible = true;
                cmbConclusionFinal_mandarLineas.Visible = true;
            }
            else
            {
                lblConclusionFinal_mandarLineas.Visible = false;
                cmbConclusionFinal_mandarLineas.Visible = false;
            }
        }

        //Función para pintar los colorcitos en el comboBox
        private void cmbPallets_mandarLineas_DrawItem(object sender, DrawItemEventArgs e)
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

        private void btnConfirmar_mandarLineas_Click(object sender, EventArgs e)
        {
            if(dgv.Name == "dgvApartado")
            {
                reintegraApartadoMandarLineas();
            }
            else if(dgv.Name == "dgv_lineasPallet")
            {
                mueveArticulosPallet();
            }
            else
            {
                int error = 2;
                String query = "", terminacion = "vo";
                int udMax = 0, udActuales = 0, numEntradas = 0;

                if (dgv.Name == "dgvTest")
                {
                    terminacion = "test";
                }

                try
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    if (cmbPallets_mandarLineas.Text == "")
                    {
                        error = 1; goto fin_confirmar;
                    }

                    //Compruebo que si el pallet destino es de Chatarra solo me pueda mandar de 10 en 10 los artículos.
                    if (cmbPallets_mandarLineas.Text.Contains("CH") && int.Parse(tbNumLineas_mandarLineas.Text) > 10)
                    {
                        error = 3; goto fin_confirmar;
                    }

                    String conclusionFinal = "";
                    if (cmbPallets_mandarLineas.Text.Contains("Especial"))
                    {
                        if (cmbConclusionFinal_mandarLineas.Text == "")
                        {
                            error = 2; goto fin_confirmar;
                        }
                        else
                        {
                            conclusionFinal = cmbConclusionFinal_mandarLineas.Text;
                        }
                    }

                    DialogResult confirmar = MessageBox.Show("¿Está seguro que desea mandar al pallet seleccionado " +
                        "estas " + tbNumLineas_mandarLineas.Text + " lineas seleccionadas?", "Confirmar", MessageBoxButtons.YesNo);

                    if (confirmar == DialogResult.Yes)
                    {
                        query = "SELECT idPallet, udMax FROM pallets WHERE nombrePallet = '" + cmbPallets_mandarLineas.Text + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        String idPallet = "";
                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            idPallet = mySqlDataReader["idPallet"].ToString();
                            udMax = int.Parse(mySqlDataReader["udMax"].ToString());
                        }
                        mySqlDataReader.Close();

                        String[] tipoPallet = cmbPallets_mandarLineas.Text.Split('-');
                        String conclusion = test.calculaDestino(tipoPallet[0], "", conclusionFinal);

                        if (cmbPallets_mandarLineas.Text.Contains("PPA") && udMax != 0)
                        {
                            query = "SELECT COUNT(*) as udActuales FROM linea_test_productos WHERE idPallet = '" + idPallet + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();
                            mySqlDataReader.Read();

                            udActuales = int.Parse(mySqlDataReader["udActuales"].ToString());

                            mySqlDataReader.Close();

                            if ((int.Parse(tbNumLineas_mandarLineas.Text) + udActuales) > udMax)
                            {
                                error = 4; goto fin_confirmar;
                            }
                        }

                        DateTime ahora = DateTime.Today;
                        String ahoraS = ahora.ToString("dd/MM/yyyy");

                        if(dgv.Name == "dgvRoturas")
                        {
                            mandarLineasRoturas(idPallet, tipoPallet, conclusion);
                            goto fin_confirmar;
                        }

                        foreach (DataGridViewRow row in dgv.SelectedRows)
                        {
                            String referencia = "";
                            if (dgv.Name == "dgvTest")
                            {
                                referencia = row.Cells["refProducto_test"].Value.ToString();
                            }
                            else
                            {
                                referencia = row.Cells["referencia_vo"].Value.ToString();
                            }

                            String destinoAnterior = "";
                            if (rehacer == 1)
                            {
                                destinoAnterior = row.Cells["palletDestino_" + terminacion].Value.ToString().Split('-')[0];
                            }

                            String idProducto = "";
                            int idFamilia = int.Parse(row.Cells["familia_" + terminacion].Value.ToString().Split('.')[0]);

                            try
                            {
                                idProducto = row.Cells["id_" + terminacion].Value.ToString();
                            }
                            catch (NullReferenceException)
                            {
                                query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();

                                    idProducto = mySqlDataReader["idLineas_rma"].ToString();
                                }
                                mySqlDataReader.Close();

                                Utiles utiles = new Utiles();
                                idProducto = utiles.calculaUltimoDigitoCodigo(idProducto);

                                String descripcion = "";
                                if (dgv.Name == "dgvTest")
                                {
                                    descripcion = row.Cells["descripcion_test"].Value.ToString();
                                }

                                query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, referencia, " +
                                    "descripcion, mr, alarma, facturado, motivoRechazo, udPedido, udAnuladas, udAlbaran, codFamilia, subCodFamilia, descripcionMarca, llegada) VALUES " +
                                    "('" + idProducto + "','','" + rmaGlobal + "','" + row.Cells["cmmf_" + terminacion].Value.ToString() + "','" + referencia + "', " +
                                    "'" + descripcion + "','','','','','1','0','0','" + idFamilia + "','','','')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                row.Cells["id_" + terminacion].Value = idProducto;
                            }

                            query = "SELECT numEntradas FROM cabeceras_rma WHERE rma = '" + rmaGlobal + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();

                                numEntradas = int.Parse(mySqlDataReader["numEntradas"].ToString());
                            }
                            mySqlDataReader.Close();

                            Test test = new Test();

                            query = "SELECT idTest_linea FROM linea_test_productos WHERE idTest_linea = '" + idProducto + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Close();

                                int numOrden = test.cargaNumOrden(idPallet, idProducto, 1, 0);

                                query = "UPDATE linea_test_productos SET conclusion =  '" + conclusion + "', conclusionFinal = '" + conclusionFinal + "', " +
                                    "idPallet =  '" + idPallet + "', idUser = '" + idUser + "', diaTest = '" + ahoraS + "', numOrden = '" + numOrden + "', numEntrada = '" + numEntradas + "', fechaTest = '" + DateTime.Now.ToString("yyyy-MM-dd") + "' " +
                                "WHERE idTest_linea = '" + idProducto + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                            else
                            {
                                mySqlDataReader.Close();

                                String fechaFabricacion = "", garantia = "";
                                try
                                {
                                    fechaFabricacion = row.Cells["fechaFabricacion_" + terminacion].Value.ToString();
                                    garantia = row.Cells["garantia_" + terminacion].Value.ToString();
                                }
                                catch (NullReferenceException) { }

                                int numOrden = test.cargaNumOrden(idPallet, idProducto, 0, 0);

                                //______________________CALCULAR TIEMPO TARDADO_________________________

                                String tiempoTardadoString = "";
                                DateTime tiempoFin = DateTime.Now;
                                DateTime tiempoInicio = DateTime.Now;
                                TimeSpan tiempoTardado = tiempoFin - tiempoInicio;
                                    ;
                                //Si el fondo de la celda pulsada es amarillo significa que el test estaba en pausa, por lo que habrá que coger su tiempo guardado de inicio
                                if (row.Cells["cmmf_" + terminacion].Style.BackColor == Color.FromArgb(255, 237, 187, 153))
                                {
                                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                                    query = "SELECT idArticulo, tiempoInicio FROM tiempo_test_aux WHERE idArticulo = '" + idProducto + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlDataReader = mySqlCommand.ExecuteReader();

                                    if (mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Read();
                                        tiempoInicio = DateTime.Parse(mySqlDataReader["tiempoInicio"].ToString());

                                        tiempoTardado = tiempoFin - tiempoInicio;
                                    }
                                    mySqlDataReader.Close();
                                    tiempoTardadoString = tiempoTardado.ToString().Substring(0, 8);

                                    query = "DELETE FROM `tiempo_test_aux` WHERE idArticulo = '" + idProducto + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();
                                }

                                query = "INSERT INTO `linea_test_productos`(`idTest_linea`, `CMMF`, `referenciaProductoTest`, `idFamilia`, fechaCompra, fechaFabricacion, garantia, codigoIris, " +
                                    "conclusion, conclusionFinal, idPallet, `rma`, diaTest, idUser, numOrden, numEntrada, horaInicioTest, horaTest, tiempoTardado) " +
                                    "VALUES ('" + idProducto + "', '" + row.Cells["cmmf_" + terminacion].Value.ToString() + "','" + referencia + "','" + idFamilia + "', " +
                                    "'" + row.Cells["fechaCompra_" + terminacion].Value.ToString() + "', '" + fechaFabricacion + "', " +
                                    "'" + garantia + "', '', '" + conclusion + "', '" + conclusionFinal + "', '" + idPallet + "', " +
                                    "'" + rmaGlobal + "', '" + ahoraS + "', '" + idUser + "', '" + numOrden + "', '" + numEntradas + "', '" + tiempoInicio.ToString("HH:mm:ss") + "', '" + tiempoFin.ToString("HH:mm:ss") + "', '" + tiempoTardadoString + "')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "INSERT INTO relacion_num_orden (idArticulo, idPallet, numOrden) " +
                                    "VALUES ('" + idProducto + "', '" + idPallet + "', '" + numOrden + "')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }

                            if (tipoPallet[0] == "PA")
                            {
                                row.Cells["conclusion_" + terminacion].Style.ForeColor = Color.FromArgb(255, 244, 67, 54);
                            }
                            else if (tipoPallet[0] == "PPA")
                            {
                                row.Cells["conclusion_" + terminacion].Style.ForeColor = Color.FromArgb(255, 33, 150, 243);
                            }
                            row.Cells["conclusion_" + terminacion].Value = conclusion;
                            row.Cells["test_" + terminacion].Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                            row.Cells["test_" + terminacion].Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);

                            row.Cells["palletDestino_" + terminacion].Value = cmbPallets_mandarLineas.Text;

                            test.insertHistorialArticulosHora(ahora, tipoPallet[0], idUser, 1);

                            if (destinoAnterior != "")
                            {
                                test.rectificaProduccion(destinoAnterior, dgv, idUser);
                            }

                            if ((!cmbPallets_mandarLineas.Text.Contains("PPA") && !cmbPallets_mandarLineas.Text.Contains("PA")) || cmbPallets_mandarLineas.Text.Contains("Especial"))
                            {
                                try
                                {
                                    String pallet = cmbPallets_mandarLineas.Text;
                                    String palletEspecial = "";

                                    if (cmbPallets_mandarLineas.Text.Contains("PBT"))
                                    {
                                        if (cmbPallets_mandarLineas.Text.Contains("Planchas"))
                                        {
                                            pallet = cmbPallets_mandarLineas.Text.Split('.')[0] + ". P/G";
                                        }
                                        else
                                        {
                                            try
                                            {
                                                pallet = cmbPallets_mandarLineas.Text.Split('.')[0] + "." + cmbPallets_mandarLineas.Text.Split('.')[1].Substring(0, 4);
                                            }
                                            catch (Exception)
                                            {
                                                pallet = cmbPallets_mandarLineas.Text;
                                            }
                                        }
                                    }
                                    else if (cmbPallets_mandarLineas.Text.Contains("Especial"))
                                    {
                                        try
                                        {
                                            pallet = cmbPallets_mandarLineas.Text.Split('.')[0].Replace("Especial", "ESP") + "." + cmbPallets_mandarLineas.Text.Split('.')[1].Substring(0, 4);
                                        }
                                        catch (Exception)
                                        {
                                            pallet = cmbPallets_mandarLineas.Text.Split('.')[0].Replace("Especial", "ESP") + "." + cmbPallets_mandarLineas.Text.Split('.')[1];
                                        }
                                        
                                        palletEspecial = cmbPallets_mandarLineas.Text;
                                    }

                                    Thread.Sleep(1000);

                                    Utiles utiles = new Utiles();
                                    utiles.imprimirEtiquetaArticulo(idProducto, referencia, row.Cells["cmmf_" + terminacion].Value.ToString(), idUser, pallet, rmaGlobal, palletEspecial);
                                }
                                catch (Exception) { }
                            }

                            query = "DELETE FROM tiempo_test_aux WHERE idArticulo = '" + idProducto + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "SELECT llegada FROM lineas_rma WHERE idLineas_rma = '" + idProducto + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            Boolean blanco = true;
                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();

                                if (mySqlDataReader["llegada"].ToString() == "Insertada")
                                {
                                    foreach (DataGridViewCell cell in dgv.Rows[row.Index].Cells)
                                    {
                                        //Si la columna es la del botón de realizar el test pondrá los colores distintos
                                        if (cell == dgv.Rows[row.Index].Cells["test_" + terminacion])
                                        {
                                            cell.Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                                            cell.Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);
                                        }
                                        else
                                        {
                                            cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                                            cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                                        }
                                    }
                                    blanco = false;
                                }
                            }
                            mySqlDataReader.Close();

                            if (blanco)
                            {
                                //Pintar de color base la linea.
                                foreach (DataGridViewCell cell in dgv.Rows[row.Index].Cells)
                                {
                                    if (cell.ColumnIndex > 0 && cell.ColumnIndex < 4)
                                    {
                                        cell.Style.BackColor = Color.FromArgb(255, 224, 224, 224);
                                        cell.Style.SelectionBackColor = SystemColors.Highlight;
                                    }
                                    else if (cell == dgv.Rows[row.Index].Cells["test_" + terminacion]) { }
                                    else
                                    {
                                        cell.Style.BackColor = Color.White;
                                        cell.Style.SelectionBackColor = SystemColors.Highlight;
                                    }
                                    cell.Style.SelectionForeColor = Color.White;
                                }
                            }

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                "('" + idUser + "', 'Realizado el test del producto con id: " + idProducto + " " +
                                "y mandado al pallet: " + cmbPallets_mandarLineas.Text + " perteneciente al rma: " + rmaGlobal + " con la opción de mandar líneas', " +
                                "'" + DateTime.Now + "', 'Test')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }

                        error = 0;
                        int testRealizados = int.Parse(lblNumTests_test.Text.Split('/')[0]);
                        testRealizados += dgv.SelectedRows.Count;
                        lblNumTests_test.Text = testRealizados.ToString() + "/" + lblNumTests_test.Text.Split('/')[1];
                    }

                fin_confirmar:
                    switch (error)
                    {
                        case 1:
                            MessageBox.Show("Es necesario especificar un pallet de destino.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;

                        case 3:
                            MessageBox.Show("Has seleccionado más de 10 líneas para mandar a un pallet de tipo CH, seleccione una cantidad máxima de 10.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            this.Dispose();
                            break;

                        case 4:
                            MessageBox.Show("Las líneas a mandar son demasiadas, el pallet tiene un tope de " + udMax + " unidades, actualmente dentro del pallet hay " + udActuales + " unidades y quieres mandar " +
                                tbNumLineas_mandarLineas.Text + ".\n\nSolo puedes mandar un máximo de " + (udMax - udActuales) + " unidades a este pallet.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;

                        case 0:
                            MessageBox.Show("Líneas confirmadas con éxito.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            this.Dispose();
                            break;
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ha ocurrido un error inesperado al mandar las lineas a el pallet seleccionado. Por favor, contacte con FTP Computers.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                }
            }
        }

        private void mueveArticulosPallet()
        {
            int error = 0;
            String query = "", idPallet = "", idPalletAnterior = "";
            Utiles utiles = new Utiles();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            if(cmbPallets_mandarLineas.Text == "")
            {
                error = 1; goto finMoverArticulos;
            }

            query = "SELECT idPallet, cerrado FROM pallets WHERE nombrePallet = '" + cmbPallets_mandarLineas.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                if (mySqlDataReader["cerrado"].ToString() == "1")
                {
                    mySqlDataReader.Close();
                    error = 2; goto finMoverArticulos;
                }
                else
                {
                    idPallet = mySqlDataReader["idPallet"].ToString();
                }
            }
            mySqlDataReader.Close();

            query = "SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePallet + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                idPalletAnterior = mySqlDataReader["idPallet"].ToString();
            }
            mySqlDataReader.Close();

            DialogResult confirmar = MessageBox.Show("¿Estás seguro de que quieres cambiar de pallet los aparatos seleccionados?", 
                "Confirmar", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if(confirmar == DialogResult.Yes)
            {
                foreach (DataGridViewRow row in dgv.SelectedRows)
                {
                    query = "SELECT idTest_linea FROM linea_test_productos WHERE idTest_linea = '" + row.Cells["id_lineasPallet"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Close();

                        query = "UPDATE linea_test_productos SET idPallet = '" + idPallet + "'" +
                            "WHERE idTest_linea = '" + row.Cells["id_lineasPallet"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                    else
                    {
                        mySqlDataReader.Close();

                        query = "SELECT idProducto FROM mercancia_parcel WHERE idProducto = '" + row.Cells["id_lineasPallet"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Close();

                            query = "UPDATE mercancia_parcel SET idPallet = '" + idPallet + "' " +
                            "WHERE idProducto = '" + row.Cells["id_lineasPallet"].Value.ToString() + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                        else
                        {
                            mySqlDataReader.Close();

                            query = "SELECT idLineasRoturas FROM lineas_roturas WHERE idLineasRoturas = '" + row.Cells["id_lineasPallet"].Value.ToString() + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Close();

                                query = "UPDATE lineas_roturas SET palletDestino = '" + idPallet + "' " +
                                    "WHERE idLineasRoturas = '" + row.Cells["id_lineasPallet"].Value.ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                            else
                            {
                                mySqlDataReader.Close();

                                query = "SELECT idLineasAcer FROM lineas_acer WHERE idLineasAcer = '" + row.Cells["id_lineasPallet"].Value.ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Close();

                                    query = "UPDATE lineas_acer SET palletDestino = '" + idPallet + "' " +
                                        "WHERE idLineasAcer = '" + row.Cells["id_lineasPallet"].Value.ToString() + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                            }
                        }
                    }

                    query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + row.Cells["id_lineasPallet"].Value.ToString() + "' " +
                        "AND idPallet = '" + idPalletAnterior + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    int numOrden = test.cargaNumOrden(idPallet, "", 0, 0);

                    query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) " +
                        "VALUES ('" + idPallet + "', '" + row.Cells["id_lineasPallet"].Value.ToString() + "', '" + numOrden + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    try
                    {
                        String pallet = cmbPallets_mandarLineas.Text;
                        String palletEspecial = "";

                        if (cmbPallets_mandarLineas.Text.Contains("Especial"))
                        {
                            pallet = cmbPallets_mandarLineas.Text.Split('.')[0].Replace("Especial", "ESP") + "." + cmbPallets_mandarLineas.Text.Split('.')[1].Substring(0, 4);
                            palletEspecial = cmbPallets_mandarLineas.Text;
                        }

                        utiles.imprimirEtiquetaArticulo(row.Cells["id_lineasPallet"].Value.ToString(), row.Cells["referencia_lineasPallet"].Value.ToString(), 
                            row.Cells["cmmf_lineasPallet"].Value.ToString(), idUsuario, pallet, row.Cells["rma_lineasPallet"].Value.ToString(), palletEspecial);
                    }
                    catch (Exception) { }

                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                        "('" + idUsuario + "', 'Cambiado el artículo con id: " + row.Cells["id_lineasPallet"].Value.ToString() + " del pallet: " +
                        nombrePallet + " al pallet: " + cmbPallets_mandarLineas.Text + " usando la opción de cambiar artículos de pallets cerrados', " +
                        "'" + DateTime.Now + "', 'Test')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    dgv.Rows.RemoveAt(row.Index);
                }

                MessageBox.Show("Aparatos cambiados de pallet correctamente.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.Close();
            }

            finMoverArticulos:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha seleccionado ningún pallet.\n\nPor favor, seleccione un pallet.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
                case 2:
                    MessageBox.Show("El pallet seleccionado acaba de cerrarse.\n\nPor favor, seleccione otro pallet.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void mandarLineasRoturas(String idPallet, String[] tipoPallet, String conclusion)
        {
            try
            {
                String query = "", destinoAnterior = "";
                int numOrden = 0;
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                foreach (DataGridViewRow row in dgv.SelectedRows)
                {

                    if (rehacer == 1)
                    {
                        destinoAnterior = row.Cells["palletDestino_roturas"].Value.ToString().Split('-')[0];


                    }

                    query = "UPDATE lineas_roturas SET palletDestino = '" + idPallet + "', idUser = '" + idUser + "', diaTest = '" + DateTime.Today.ToString("yyyy-MM-dd") + "', " +
                        "codigoIris = '', conclusion = '" + conclusion + "', observaciones = '" + row.Cells["observaciones_roturas"].Value.ToString() + "' " +
                        "WHERE idLineasRoturas = '" + row.Cells["id_roturas"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    numOrden = test.cargaNumOrden(idPallet, row.Cells["id_roturas"].Value.ToString(), rehacer, 0);

                    /*
                    if (rehacer == 0)
                    {
                        query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) VALUES " +
                            "('" + idPallet + "', '" + idArticulo + "', '" + numOrden + "')";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();
                    }
                    query = "INSERT INTO relacion_num_orden (idArticulo, idPallet, numOrden) " +
                                    "VALUES ('" + idProducto + "', '" + idPallet + "', '" + numOrden + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                    if (tipoPallet[0] == "PA")
                    {
                        row.Cells["conclusion_" + terminacion].Style.ForeColor = Color.FromArgb(255, 244, 67, 54);
                    }
                    else if (tipoPallet[0] == "PPA")
                    {
                        row.Cells["conclusion_" + terminacion].Style.ForeColor = Color.FromArgb(255, 33, 150, 243);
                    }
                    row.Cells["conclusion_" + terminacion].Value = conclusion;
                    row.Cells["test_" + terminacion].Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                    row.Cells["test_" + terminacion].Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);

                    row.Cells["palletDestino_" + terminacion].Value = cmbPallets_mandarLineas.Text;

                    test.insertHistorialArticulosHora(ahora, tipoPallet[0], idUser, 1);

                    if (destinoAnterior != "")
                    {
                        test.rectificaProduccion(destinoAnterior, dgv, idUser);
                    }

                    if (!cmbPallets_mandarLineas.Text.Contains("PPA") && !cmbPallets_mandarLineas.Text.Contains("PA"))
                    {
                        try
                        {
                            String pallet = cmbPallets_mandarLineas.Text;

                            if (cmbPallets_mandarLineas.Text.Contains("PBT"))
                            {
                                if (cmbPallets_mandarLineas.Text.Contains("Planchas"))
                                {
                                    pallet = cmbPallets_mandarLineas.Text.Split('.')[0] + ". P/G";
                                }
                                else
                                {
                                    pallet = cmbPallets_mandarLineas.Text.Split('.')[0] + "." + cmbPallets_mandarLineas.Text.Split('.')[1].Substring(0, 4);
                                }
                            }
                            else if (cmbPallets_mandarLineas.Text.Contains("Especial"))
                            {
                                pallet = cmbPallets_mandarLineas.Text.Split('.')[0].Replace("Especial", "ESP") + "." + cmbPallets_mandarLineas.Text.Split('.')[1].Substring(0, 4);
                            }

                            Utiles utiles = new Utiles();
                            utiles.imprimirEtiquetaArticulo(idProducto, referencia, row.Cells["cmmf_" + terminacion].Value.ToString(), idUser, pallet, rmaGlobal);
                            query = "DELETE FROM tiempo_test_aux WHERE idArticulo = '" + idProducto + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                        catch (Exception) { }
                    }
                    */
                }
            }
            catch (Exception)
            {

            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            
        }

        public void reintegraApartadoMandarLineas()
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String destino = test.calculaDestino(cmbPallets_mandarLineas.Text.Split(' ')[0].Split('-')[0], "", "");
            String idPallet = "", tipoPallet = "";
            int numOrden = 0;

            String query = "SELECT idPallet, tipoPallet FROM pallets WHERE nombrePallet = '" + cmbPallets_mandarLineas.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                idPallet = mySqlDataReader["idPallet"].ToString();
                tipoPallet = mySqlDataReader["tipoPallet"].ToString();
            }
            mySqlDataReader.Close();

            foreach(DataGridViewRow row in dgv.SelectedRows)
            {
                numOrden = test.cargaNumOrden(idPallet, row.Cells["id_apartado"].Value.ToString(), 0, 0);
                query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) VALUES " +
                               "('" + idPallet + "', '" + row.Cells["id_apartado"].Value.ToString() + "', '" + numOrden + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "UPDATE linea_test_productos SET idPallet = '" + idPallet + "', conclusion = '" + destino + "', idPalletPNT = '" + cmbPallet_testIris.Text + "', numOrden = '" + numOrden + "' " +
                "WHERE idTest_linea = '" + row.Cells["id_apartado"].Value.ToString() + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                String idArticulo = row.Cells["id_apartado"].Value.ToString();
                String referencia = row.Cells["referencia_apartado"].Value.ToString();
                String cmmf = row.Cells["cmmf_apartado"].Value.ToString();
                String rma = row.Cells["rma_apartado"].Value.ToString();

                String nombrePallet = cmbPallets_mandarLineas.Text;

                if (nombrePallet.Contains("PN"))
                {
                    query = "SELECT nombreEtiqueta FROM tipos_pallet_pn WHERE tipoPallet = '" + tipoPallet + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        nombrePallet = nombrePallet + ". " + mySqlDataReader["nombreEtiqueta"].ToString();
                    }
                    mySqlDataReader.Close();
                }

                if (destino != "PA" && destino != "PPA")
                {
                    String pallet = "";
                    String palletEspecial = "";

                    if (nombrePallet.Contains("PBT"))
                    {
                        if (nombrePallet.Contains("Planchas"))
                        {
                            pallet = nombrePallet.Split('.')[0] + ". P/G";
                        }
                        else
                        {
                            try
                            {
                                pallet = nombrePallet.Split('.')[0] + "." + nombrePallet.Split('.')[1].Substring(0, 4);
                            }
                            catch (Exception)
                            {
                                pallet = nombrePallet;
                            }
                        }
                    }
                    else if (nombrePallet.Contains("Especial"))
                    {
                        int limit = 4;
                        if (nombrePallet.Split('.')[1].Length < 4)
                        {
                            limit = nombrePallet.Split('.')[1].Length;
                        }

                        pallet = nombrePallet.Split('.')[0].Replace("Especial", "ESP") + "." + nombrePallet.Split('.')[1].Substring(0, limit);
                        palletEspecial = nombrePallet;
                    }
                    else
                    {
                        pallet = nombrePallet;
                    }

                    Utiles utiles = new Utiles();
                    utiles.imprimirEtiquetaArticulo(idArticulo, referencia, cmmf, idUsuario, pallet, rma, palletEspecial);
                }

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                        "('" + idUser + "', 'Reintegrada la mercancía con id: " + idArticulo + ", perteneciente al RMA: " + rma + " y integrada en el pallet: " +
                        "" + cmbPallets_mandarLineas.Text + "', '" + DateTime.Now + "', 'Test')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                foreach (DataGridViewCell cell in row.Cells)
                {
                    cell.Style.BackColor = Color.FromArgb(214, 234, 248);
                    cell.Style.ForeColor = Color.Black;
                    cell.Style.SelectionBackColor = Color.FromArgb(174, 214, 241);
                    cell.Style.SelectionForeColor = Color.Black;
                }
            }

            MessageBox.Show("Mercancia reintegrada correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
            this.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        //_________________________________________________________HISTÓRICO ARTÍCULOS LIMPIEZA_____________________________________________________________

        public void cargaHistorico()
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                DateTime today = DateTime.Today;
                String fechaHoy = today.ToString("dd/MM/yyyy");
                tbFecha.Text = fechaHoy;

                String query = "SELECT username FROM usuarios WHERE idUser = '" + idUser + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    String username = mySqlDataReader["username"].ToString();
                    tbUsuario.Text = idUser + ". " + username;
                }
                mySqlDataReader.Close();

                query = "SELECT hora, C, PB, CH FROM historial_articulos_hora " +
                    "WHERE idUsuario = '" + idUser + "' AND fecha = '" + fechaHoy + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int totalC = 0, totalB = 0, totalCH = 0;
                    int index = 0;
                    String hora = "";
                    mySqlDataReader.Read();

                    for (int i = 6; i < 19; i++)
                    {
                        String[] horas = mySqlDataReader["hora"].ToString().Split(':');
                        /*if (int.Parse(horas[0]) < 7){
                            horas[0] = (int.Parse(horas[0]) + 12).ToString();
                        }*/
                        if (int.Parse(horas[0]) != i)
                        {
                            hora = i.ToString() + ":00";
                            index = dgvHistoricoArtLimpieza.Rows.Add();
                            dgvHistoricoArtLimpieza.Rows[index].Cells["hora_historicoArtLimp"].Value = hora;
                            dgvHistoricoArtLimpieza.Rows[index].Cells["c_historicoArtLimp"].Value = 0;
                            dgvHistoricoArtLimpieza.Rows[index].Cells["b_historicoArtLimp"].Value = 0;
                            dgvHistoricoArtLimpieza.Rows[index].Cells["ch_historicoArtLimp"].Value = 0;

                            pintarFila(index);
                        }
                        else
                        {
                            hora = mySqlDataReader["hora"].ToString();
                            int c = int.Parse(mySqlDataReader["C"].ToString());
                            int b = int.Parse(mySqlDataReader["PB"].ToString());
                            int ch = int.Parse(mySqlDataReader["CH"].ToString());

                            index = dgvHistoricoArtLimpieza.Rows.Add();

                            dgvHistoricoArtLimpieza.Rows[index].Cells["hora_historicoArtLimp"].Value = hora;
                            dgvHistoricoArtLimpieza.Rows[index].Cells["c_historicoArtLimp"].Value = c;
                            dgvHistoricoArtLimpieza.Rows[index].Cells["b_historicoArtLimp"].Value = b;
                            dgvHistoricoArtLimpieza.Rows[index].Cells["ch_historicoArtLimp"].Value = ch;
                            dgvHistoricoArtLimpieza.Rows[index].Cells["totalLinea_historicoArtLimp"].Value = (c + b + ch);

                            totalC += c;
                            totalB += b;
                            totalCH += ch;

                            mySqlDataReader.Read();

                            pintarFila(index);
                        }
                    }
                    mySqlDataReader.Close();

                    tbTotalC.Text = totalC.ToString();
                    tbTotalB.Text = totalB.ToString();
                    tbTotalCH.Text = totalCH.ToString();

                    tbTotalTodos.Text = (totalC + totalB + totalCH).ToString();
                }
                else
                {
                    tbTotalTodos.Text = "0";
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar el histórico del dia de hoy. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            }
        }

        private void pintarFila(int index)
        {
            if (index % 2 == 0)
            {
                foreach (DataGridViewCell cell in dgvHistoricoArtLimpieza.Rows[index].Cells)
                {
                    //Pone de fondo morado
                    if (cell != dgvHistoricoArtLimpieza.Rows[index].Cells["totalLinea_historicoArtLimp"])
                    {
                        cell.Style.BackColor = Color.FromArgb(255, 213, 219, 219);
                    }
                }
            }
        }

        //_________________________________________________________________GESTIÓN NO SEB ALMACÉN____________________________________________________________________________

        public void inicializaNoSebAlmacen()
        {
            try
            {
                tbMercancia_noSebAlmacen.Text = dgv.Rows[eDgvNoSebAlmacen.RowIndex].Cells["mercancia_noSebAlmacen"].Value.ToString();
                tbEstado_noSebAlmacen.Text = dgv.Rows[eDgvNoSebAlmacen.RowIndex].Cells["estado_noSebAlmacen"].Value.ToString();
                tbResolucion_noSebAlmacen.Text = dgv.Rows[eDgvNoSebAlmacen.RowIndex].Cells["resolucion_noSebAlmacen"].Value.ToString();

                cmbConclusionFinal_noSebAlmacen.Items.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT gestion FROM gestion_adicional " +
                    "WHERE tipoGestion = 'Gestion no Seb'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        cmbConclusionFinal_noSebAlmacen.Items.Add(mySqlDataReader["gestion"].ToString());
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al ir a realizar la gestión de la mercancía seleccionada. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void cmbConclusionFinal_noSebAlmacen_SelectedIndexChanged(object sender, EventArgs e)
        {
            if(cmbConclusionFinal_noSebAlmacen.Text == "Chatarra (CH)")
            {
                cmbPalletDestinoCh_noSebAlmacen.DataSource = null;
                cmbPalletDestinoCh_noSebAlmacen.Visible = true;
                lblPalletDestino_noSebAlmacen.Visible = true;

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT nombrePallet, color FROM `pallets` " +
                    "WHERE tipoPallet = 'CH' AND cerrado = 0 ORDER BY idPallet";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    List<Pallet> pallets = new List<Pallet>();

                    while (mySqlDataReader.Read())
                    {
                        String nombrePallet = mySqlDataReader["nombrePallet"].ToString();

                        if (nombrePallet != "")
                        {
                            String colorRegistro = "#" + mySqlDataReader["color"].ToString().Substring(2);
                            Color colorcito = ColorTranslator.FromHtml(colorRegistro);

                            Pallet newPallet = new Pallet(nombrePallet, colorcito);
                            pallets.Add(newPallet);
                        }
                    }

                    cmbPalletDestinoCh_noSebAlmacen.DataSource = pallets;
                    cmbPalletDestinoCh_noSebAlmacen.DisplayMember = "nombrePallet";
                    cmbPalletDestinoCh_noSebAlmacen.ValueMember = "colorPallet";

                    cmbPalletDestinoCh_noSebAlmacen.DrawMode = DrawMode.OwnerDrawVariable;
                    cmbPalletDestinoCh_noSebAlmacen.SelectedItem = null;
                }
                mySqlDataReader.Close();

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            else
            {
                cmbPalletDestinoCh_noSebAlmacen.Visible = false;
                lblPalletDestino_noSebAlmacen.Visible = false;
            }
        }

        private void btnConfirmar_noSebAlmacen_Click(object sender, EventArgs e)
        {
            try
            {
                int error = 0;
                String query = "";

                if (cmbConclusionFinal_noSebAlmacen.Text == "")
                {
                    error = 1; goto finConfirmarNoSebAlmacen;
                }
                else if(cmbConclusionFinal_noSebAlmacen.Text == "CHATARRA (CH)" && cmbPalletDestinoCh_noSebAlmacen.Text == "")
                {
                    error = 2; goto finConfirmarNoSebAlmacen;
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String idNoSeb = dgv.Rows[eDgvNoSebAlmacen.RowIndex].Cells["id_noSebAlmacen"].Value.ToString();
                String queryPallet = "";

                if(cmbPalletDestinoCh_noSebAlmacen.Text != "")
                {
                    query = "SELECT idPallet FROM pallets WHERE nombrePallet = '" + cmbPalletDestinoCh_noSebAlmacen.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();
                    String idPallet = "";

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        idPallet = mySqlDataReader["idPallet"].ToString();
                    }
                    mySqlDataReader.Close();

                    queryPallet = ", idPalletCh = '" + idPallet + "'";

                    /*
                     * No se porque hice esto, no se debería de meter el artículo remplazado por la mercancía no seb en el pallet, 
                     * ya que luego aparecerá reflejado dentro del mismo cuándo no existe físicamente
                     * 
                    query = "UPDATE linea_test_productos SET idPallet = (SELECT idPallet FROM pallets WHERE nombrePallet = '" + cmbPalletDestinoCh_noSebAlmacen.Text + "') " +
                        "WHERE idTest_linea = (SELECT idLineaTest FROM mercancia_no_seb WHERE idMercancia = '" + idNoSeb + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                    */

                    Test test = new Test();
                    int numOrden = test.cargaNumOrden(idPallet, "", 0, 0);
                    query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) VALUES " +
                            "('" + idPallet + "', '" + idNoSeb + "', '" + numOrden + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }

                query = "UPDATE mercancia_no_seb SET fechaTratadoAlmacen = '" + DateTime.Now.ToString("yyyy-MM-dd") + "', " +
                    "conclusionFinal = '" + cmbConclusionFinal_noSebAlmacen.Text + "', informacionFinal = '" + rtbInformacionFinal_noSebAlmacen.Text + "', " +
                    "tratado = 'Almacen'" + queryPallet +
                    "WHERE idMercancia = '" + idNoSeb + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                MessageBox.Show("Gestión final guardada con éxito.",
                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                dgv.Rows.RemoveAt(eDgvNoSebAlmacen.RowIndex);
                this.Close();

            finConfirmarNoSebAlmacen:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("No ha seleccionado la conclusión final de la mercancía.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("Ha especificado la opcción de chatarra pero no ha especificado el pallet destino de CH.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al ir a realizar la gestión de la mercancía seleccionada. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void cmbPalletDestinoCh_noSebAlmacen_DrawItem(object sender, DrawItemEventArgs e)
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

        private void cmbPalletDestinoCh_noSebAlmacen_SelectedIndexChanged(object sender, EventArgs e)
        {
            index = cmbPalletDestinoCh_noSebAlmacen.SelectedIndex;
            btnConfirmar_noSebAlmacen.Focus();
        }

        private void cargaDatosFinalesAlmacenNoSeb(int idMercancia)
        {
            try
            { 
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT fechaTratadoAlmacen, conclusionFinal, informacionFinal, nombrePallet " +
                    "FROM mercancia_no_seb " +
                    "INNER JOIN pallets ON mercancia_no_seb.idPalletCh = pallets.idPallet " +
                    "WHERE idMercancia = '" + idMercancia + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    tbFechaTratadoAlmacen_consultarNoSeb.Text = mySqlDataReader["fechaTratadoAlmacen"].ToString().Substring(0, 10);
                    tbConclusionFinal_consultarNoSeb.Text = mySqlDataReader["conclusionFinal"].ToString();
                    rtbInformacionFinal_consultarNoSeb.Text = mySqlDataReader["informacionFinal"].ToString();
                    tbPalletDestino_consultarNoSeb.Text = mySqlDataReader["nombrePallet"].ToString();
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al ir consultar los datos finales de esta mercancia. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        //_______________________________________________________________AÑADIR PALLETS A UN CAMIÓN DE SALIDA______________________________________________________________

        private void cargaDatosInicialesPalletsCamion()
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT cabecera_camion.tipoEnvio, cantidadPallets " +
                    "FROM cabecera_camion " +
                    "INNER JOIN tipos_camiones_salida ON cabecera_camion.tipoEnvio = tipos_camiones_salida.tipoEnvio " +
                    "WHERE idCamion = '" + idCamion + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    tbTipoCamion_palletsCamion.Text = mySqlDataReader["tipoEnvio"].ToString();
                    tbTopePallets_palletsCamion.Text = mySqlDataReader["cantidadPallets"].ToString();
                }
                mySqlDataReader.Close();


                String queryTipoPallet = "";

                switch (tbTipoCamion_palletsCamion.Text)
                {
                    case "CH":
                        queryTipoPallet = " AND tipoPallet = 'CH'";
                        break;
                    case "A":
                        queryTipoPallet = " AND tipoPallet = 'PA'";
                        break;
                    case "B":
                        queryTipoPallet = " AND (tipoPallet = 'PB' OR tipoPallet = 'ST' OR nombrePallet LIKE 'PN FINAL%')";
                        break;
                    case "C":
                        queryTipoPallet = " AND tipoPallet = 'C'";
                        break;
                    case "PPA":
                        queryTipoPallet = " AND (tipoPallet LIKE 'PPA%')";
                        break;
                    case "AB":
                        queryTipoPallet = " AND (tipoPallet = 'PA' OR tipoPallet = 'PB' OR tipoPallet = 'ST' OR nombrePallet LIKE 'PN FINAL%')";
                        break;
                }

                query = "SELECT idPallet, nombrePallet " +
                    "FROM pallets " +
                    "WHERE cerrado = 1 AND (idCamionSalida = '0' OR idCamionSalida = '9999999' OR idCamionSalida = '1') " + queryTipoPallet + " " +
                    "ORDER BY idPallet DESC LIMIT 250";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;

                    while (mySqlDataReader.Read())
                    {
                        index = dgvPalletsCamion.Rows.Add();

                        dgvPalletsCamion.Rows[index].Cells["idPallet_palletsCamion"].Value = mySqlDataReader["idPallet"].ToString();
                        dgvPalletsCamion.Rows[index].Cells["nombrePallet_palletsCamion"].Value = mySqlDataReader["nombrePallet"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al ir consultar los datos finales de esta mercancia. Por favor, contacte con FTP Computers.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void dgvPalletsCamion_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == dgvPalletsCamion.Columns["addPallet_palletsCamion"].Index)
            {
                //Esta variable coge el valor que había antes de cambiarlo, por lo que se hace al revés, si es true, significa que ahora lo ha puesto en false,
                //por lo que restaremos 1. Esto lo hago porque cogiendo el value, me salía siempre True, así que he tenido que cambiar de forma y así me funciona.
                Boolean checkeado = Boolean.Parse(dgvPalletsCamion.Rows[e.RowIndex].Cells["addPallet_palletsCamion"].EditedFormattedValue.ToString());

                if (checkeado)
                {
                    tbPalletSeleccionados_palletsCamion.Text = (int.Parse(tbPalletSeleccionados_palletsCamion.Text) + 1).ToString();
                }
                else
                {
                    tbPalletSeleccionados_palletsCamion.Text = (int.Parse(tbPalletSeleccionados_palletsCamion.Text) - 1).ToString();
                }
            }
        }

        private void btnConfirmar_palletsCamion_Click(object sender, EventArgs e)
        {
            //try
            //{
                DialogResult confirm;

                if((int.Parse(tbPalletsActuales_palletsCamion.Text) + int.Parse(tbPalletSeleccionados_palletsCamion.Text)) > int.Parse(tbTopePallets_palletsCamion.Text))
                {
                    confirm = MessageBox.Show("ADVERTENCIA: Se han añadido más pallets que el total que se puede a este camión de tipo " + 
                        tbTipoCamion_palletsCamion.Text + ". ¿Estás seguro de que deseas añadir dichos pallets, sobrepasando el tope?",
                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                }
                else
                {
                    confirm = MessageBox.Show("¿Estás seguro de que quieres añadir los pallets seleccionados al camión?",
                        "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                }

                if (confirm == DialogResult.Yes)
                {
                    String query = "";

                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    foreach (DataGridViewRow row in dgvPalletsCamion.Rows) 
                    {
                        try
                        {
                            if (row.Cells["addPallet_palletsCamion"].Value.ToString() == "True")
                            {
                                query = "UPDATE pallets SET idCamionSalida = '" + idCamion + "' WHERE idPallet = '" + row.Cells["idPallet_palletsCamion"].Value.ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                        }
                        catch (Exception) { }
                    }

                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                    MessageBox.Show("Pallets añadidos correctamente.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    mostrar_lineas_pallet.cargarPalletsCamionSalida(idCamion);
                    this.Close();
                }/*
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al introducir los pallets seleccionados en el camión. Por favor contacte con FTP Computers.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }*/
        }
    }
}
