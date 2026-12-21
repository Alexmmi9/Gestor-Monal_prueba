using Gestor_Monal.controller;
using Gestor_Monal_prueba.utilities;
using Gestor_Monal_prueba.view;
using MySql.Data.MySqlClient;
using System;
using System.Drawing;
using System.Windows.Forms;

namespace Gestor_Monal.view
{
    public partial class EspecificacionFamilia : Form
    {
        //Variables conexión
        private Connection connection = new Connection();
        private MySqlConnection mySqlConnection = null;
        private MySqlCommand mySqlCommand;
        private MySqlDataReader mySqlDataReader;

        Consultar consultar = new Consultar();

        private int codigoFamilia, numEntrada, idUsuario;
        private String cmmf, referencia, origen, idProducto, query = "";
        private DataGridViewCellEventArgs ePrincipal;
        private DataGridView dgvTest, dgv;
        private Label label, lblTiempo_medio, lblPregunta_testIris;
        private Button btnAccionDerecha_testIris, btnAccionIzquierda_testIris, btnFinalizarTest_testIris;
        private ComboBox cmbRMA_test, cmbRMA_consultarTest, cmb, cmbPallet_testIris;
        private Test test = new Test();
        private TabControl tab_test;
        private Panel pnlTestIris;
        private TextBox tbFamilia_testIris, tbDescripcion_test, tbGenerico;


        public EspecificacionFamilia(int codigoFamilia, String cmmf, String referencia, DataGridViewCellEventArgs ePrincipal, DataGridView dgvTest, String idProducto, Label lblPregunta_testIris, Button btnAccionDerecha_testIris, Button btnAccionIzquierda_testIris, Button btnFinalizarTest_testIris, int idUsuario, ComboBox cmbRMA_test, ComboBox cmbPallet_testIris, Label lblTiempo_medio, TabControl tab_test, Panel pnlTestIris, TextBox tbFamilia_testIris)
        {
            InitializeComponent();

            this.codigoFamilia = codigoFamilia;
            this.cmmf = cmmf;
            this.referencia = referencia;
            this.ePrincipal = ePrincipal;
            this.dgvTest = dgvTest;
            this.idProducto = idProducto;
            this.lblPregunta_testIris= lblPregunta_testIris;
            this.btnAccionDerecha_testIris= btnAccionDerecha_testIris;
            this.btnAccionIzquierda_testIris= btnAccionIzquierda_testIris;
            this.btnFinalizarTest_testIris= btnFinalizarTest_testIris;
            this.idUsuario= idUsuario;
            this.cmbRMA_test= cmbRMA_test;
            this.cmbPallet_testIris= cmbPallet_testIris;
            this.lblTiempo_medio = lblTiempo_medio;
            this.tab_test = tab_test;
            this.pnlTestIris = pnlTestIris;
            this.tbFamilia_testIris = tbFamilia_testIris;

            pnlEspecificacionFamilia.Visible = true;

            this.Text = "Especificación familia";

            cargaCmbFamilias();
        }

        private Button btnCargarRMA_test;
        private Button btnSearchRMAs_testIris;
        private Button btnBuscarNDevolucion_test;
        private Button btnAgrupar_test;
        private Panel pnlHojaEnBlanco_test;
        private TextBox tbProveedor_test;

        public EspecificacionFamilia(ComboBox cmbRMA_test, DataGridView dgvTest, Button btnCargarRMA_test, Button btnSearchRMAs_testIris, Button btnBuscarNDevolucion_test, Button btnAgrupar_test, Panel pnlHojaEnBlanco_test, TextBox tbDescripcion_test, TextBox tbProveedor_test)
        {
            InitializeComponent();

            this.cmbRMA_test = cmbRMA_test;
            this.dgvTest = dgvTest;
            this.btnCargarRMA_test = btnCargarRMA_test;
            this.btnSearchRMAs_testIris = btnSearchRMAs_testIris;
            this.btnBuscarNDevolucion_test = btnBuscarNDevolucion_test;
            this.btnAgrupar_test = btnAgrupar_test;
            this.pnlHojaEnBlanco_test = pnlHojaEnBlanco_test;
            this.tbDescripcion_test = tbDescripcion_test;
            this.tbProveedor_test = tbProveedor_test;

            pnlHojaEnBlanco.Visible = true;

            this.Text = "Hoja en blanco";
        }

        private int nCamion;
        private DataGridView dgvConsultarLote;
        private String whereQueryConsultaRMA;
        private String whereQueryConsultaRMAEntradas;
        public EspecificacionFamilia(int nCamion, DataGridView dgvConsultarLote, String whereQueryConsultaRMA, String whereQueryConsultaRMAEntradas)
        {
            InitializeComponent();

            this.nCamion = nCamion;
            this.dgvConsultarLote = dgvConsultarLote;
            this.whereQueryConsultaRMA = whereQueryConsultaRMA;
            this.whereQueryConsultaRMAEntradas = whereQueryConsultaRMAEntradas;

            pnlEspecificacionTransporte.Visible = true;

            this.Text = "Especificación transporte";

            cargaCamionesMismoNCamion(nCamion);
        }

        public EspecificacionFamilia(ComboBox cmbRMA_consultarTest, int numEntrada, String aux)
        {
            InitializeComponent();

            this.cmbRMA_consultarTest = cmbRMA_consultarTest;
            this.numEntrada = numEntrada;

            pnlAsignarRMA.Visible = true;
            
            this.Text = "Asignación RMA";
        }

        public EspecificacionFamilia(ComboBox cmbRMA_test, int idUsuario)
        {
            InitializeComponent();

            this.cmbRMA_test = cmbRMA_test;
            this.idUsuario = idUsuario;

            if (cmbRMA_test.Name == "cmbGestion_consultarGestionAdicional")
            {
                pnlControlGestion.Visible = true;
                this.Text = "Control gestiones adicionales";
                consultar.cargaComboBoxGestion(cmbEliminarGestion_controlGestion);
            }
            else
            {
                pnlGestionAdicional.Visible = true;
                this.Text = "Gestiones adicionales";
                consultar.cargaComboBoxGestion(cmbGestion_gestionAdicional);
            }
        }

        public EspecificacionFamilia(TextBox tbPalletLimpieza, int idUsuario)
        {
            InitializeComponent();

            this.tbGenerico = tbPalletLimpieza;
            this.idUsuario = idUsuario;

            pnlGestionAdicional.Visible = true;
            this.Text = "Gestiones adicionales - Limpieza";
            consultar.cargaComboBoxGestion(cmbGestion_gestionAdicional);
        }

        //Tipo será = 3 cuándo se trate de Excel facturación y será = X cuándo sea listado descatalogados en RMAs abonados (No existe ya este informe)
        public EspecificacionFamilia(int tipo)
        {
            InitializeComponent();

            this.tipo = tipo;

            switch (tipo)
            {
                case 3:
                    pnlFacturarMes.Visible = true;
                    this.Text = "Facturar mes";
                    break;
                case 99999:
                    pnlFacturarMes.Visible = true;
                    this.Text = "Descatalogados en RMAs abonados";
                    break;
            }
            
        }

        public EspecificacionFamilia(Label lblFechas)
        {
            InitializeComponent();

            this.label = lblFechas;

            pnlFiltroInventario.Visible = true;
        }

        
        public EspecificacionFamilia(DataGridView dgv)
        {
            InitializeComponent();

            this.dgv = dgv;

            if (dgv.Name == "dgvInsertCamion")
            {
                pnlAsignarRMACamion.Visible = true;

                this.Text = "Asignar RMA's a un camión";

                cargaComboBoxTransporte(cmbEmpresaTransporte_asignarRMACamion);
            }
            else
            {
                pnlModificaFechaEntregaCamion.Visible = true;

                this.Text = "Modificar fecha entrega camión.";
            }
        }
        private int tipo;
        public EspecificacionFamilia(ComboBox cmbNumCamion_validar, DataGridView dgv_validar, int tipo)
        {
            InitializeComponent();

            this.dgv = dgv_validar;
            this.cmb = cmbNumCamion_validar;

            pnlAsignarHojaRuta.Visible = true;
            
            //Asignar mismos datos a los RMA's contenidos en una hoja de ruta.
            if (tipo == 1)
            {
                lblIdentificador_hojaRuta.Visible = true;
                cmbIdentificador_hojaRuta.Visible = true;
                this.Text = "Asignar hoja de ruta";
                cargaHojasDeRuta(cmbNumCamion_validar.Text);
            }
            //Asignar mismos datos a los RMA's seleccionados en el DataGrodView de validar.
            else if(tipo == 2)
            {
                lblIdentificador_hojaRuta.Visible = false;
                cmbIdentificador_hojaRuta.Visible = false;
                this.Text = "Asignar misma información RMA's seleccionados";
            }

            this.tipo = tipo;
        }

        public EspecificacionFamilia(DataGridView dgvConsultarTest, ComboBox cmbRMA_consultarTest, int idUsuario, int numEntrada)
        {
            InitializeComponent();

            this.dgv = dgvConsultarTest;
            this.cmb = cmbRMA_consultarTest;
            this.idUsuario = idUsuario;
            this.numEntrada = numEntrada;

            pnlCambiarRMA.Visible = true;
           
            this.Text = "Cambiar a otro RMA";
        }

        public EspecificacionFamilia(DataGridView dgv, ComboBox cmbRMA, String palletRoturas, Label lblNumTests, int idUsuario, int numEntrada)
        {
            InitializeComponent();

            this.dgv = dgv;
            this.cmb = cmbRMA;
            this.label = lblNumTests;
            this.idUsuario = idUsuario;
            this.pallet = palletRoturas;
            this.numEntrada = numEntrada;

            if(dgv.Name == "dgvRoturas")
            {
                btnRemplazar_eliminarLinea.Visible = false;
                btnAnular_eliminarLinea.Location = new Point(130, 103);
            }
            else
            {
                btnRemplazar_eliminarLinea.Visible = true;
                btnAnular_eliminarLinea.Location = new Point(236, 103);
            }

            pnlEliminarLinea.Visible = true;
            
            this.Text = "Especificar eliminación";
        }

        public EspecificacionFamilia(DataGridView dgv, int aux)
        {
            InitializeComponent();

            this.dgv = dgv;

            pnlCambiarPallet.Visible = true;

            this.Text = "Cambiar artículo de pallet";
            cargaCmbPallets();
        }

        String idParcel;
        AgregarIncidencia_validar agregarIncidenciaValidar;
        private int numEntradas;
        public EspecificacionFamilia(String idParcel, AgregarIncidencia_validar agregarIncidenciaValidar, int tipo, int numEntradas, Label lblRespuesta_insertarRMAs)
        {
            InitializeComponent();

            this.idParcel = idParcel;
            this.agregarIncidenciaValidar = agregarIncidenciaValidar;
            this.tipo = tipo;
            this.numEntradas = numEntradas;
            this.lblRespuesta_insertarRMAs = lblRespuesta_insertarRMAs;

            pnlValidarParcel.Visible = true;
            
            if(lblRespuesta_insertarRMAs != null)
            {
                this.lblRespuesta_insertarRMAs.Text = "CANCELADO";
            }
            
            this.Text = "Especificar fecha entrada correcta";
        }

        public EspecificacionFamilia(String idPallet, String nombrePallet, int idUsuario)
        {
            InitializeComponent();

            this.idProducto = idPallet; //Así no creo más variables
            this.idUsuario = idUsuario;
            this.pallet = nombrePallet;

            pnlValidarParcel.Visible = true;

            lblInfo_validarParcel.Text = "Especifique la fecha de salida del pallet:";

            this.Text = "Especificar Fecha salida pallet";

            tipo = 4;
        }

        public EspecificacionFamilia(String rma)
        {
            InitializeComponent();

            pnlSegundasEntradas.Visible = true;

            this.Text = "Consulta segundas entradas";

            tbRMA_segundasEntradas.Text = rma;
            calculaSegundasEntradas();
        }

        private String pallet;
        private String rma;
        public EspecificacionFamilia(String referencia, String pallet, String rma, DataGridView dgvAcer, DataGridViewCellEventArgs e)
        {
            InitializeComponent();

            this.referencia = referencia;
            this.pallet = pallet;
            this.rma = rma;
            this.dgv = dgvAcer;
            this.ePrincipal = e;

            pnlEspecificarPalletAcer.Visible = true;

            this.Text = "Especificar pallet para descontar unidades ACER";

            cargaPalletsAcer();
        }

        public EspecificacionFamilia(DataGridView dgv_consultarPallet, String aux)
        {
            InitializeComponent();

            pnlOpcionImprimirPallet.Visible = true;

            this.Text = "Especificar opción impresion contenido pallet";

            this.dgv = dgv_consultarPallet;
        }

        public EspecificacionFamilia(ComboBox cmbNumCamion_validar, DataGridView dgv_validar, int idUsuario, String aux)
        {
            InitializeComponent();

            pnlTraspasarRMAsNuevoCamion.Visible = true;

            this.Text = "Traspasar los RMA's restantes a un nuevo camión.";

            this.cmb = cmbNumCamion_validar;
            this.dgv = dgv_validar;
            this.idUsuario = idUsuario;

            cargaCmbTransporteTraspasarRMAs();
        }

        public EspecificacionFamilia(DataGridView dgvConsultarTest, String idProducto, int idUsuario)
        {
            InitializeComponent();

            pnlMarcarNoAbonar.Visible = true;

            this.Text = "Especificación motivo no abono mercancía.";

            this.dgv = dgvConsultarTest;
            this.idProducto = idProducto;
            this.idUsuario = idUsuario;
        }

        private Label lblRespuesta_insertarRMAs;

        public EspecificacionFamilia(String rma, Label lblRespuesta_insertarRMAs)
        {
            InitializeComponent();

            this.lblRespuesta_insertarRMAs = lblRespuesta_insertarRMAs;
            this.rma = rma;
            
            pnlAvisoImport.Visible = true;

            this.Text = "AVISO: RMA YA INSERTADO EN LA BASE DE DATOS";

            lblInicioTexto_avisoImport.Text = "El RMA importado con el export " + rma;
        }

        public EspecificacionFamilia(DataGridView dgv, String fechaMailSolicitando, String fechaMailSolucion)
        {
            InitializeComponent();

            this.dgv = dgv;

            if(fechaMailSolicitando != "mal" && fechaMailSolicitando != "")
            {
                dtpEmailSolicitando_datosPortugal.Value = DateTime.Parse(fechaMailSolicitando);
                dtpEmailSolicitando_datosPortugal.Font = new Font(dtpEmailSolicitando_datosPortugal.Font, FontStyle.Bold);
            }
            else
            {
                dtpEmailSolicitando_datosPortugal.Text = null;
            }

            if (fechaMailSolucion != "mal" && fechaMailSolucion != "")
            {
                dtpEmailSolucion_datosPortugal.Value = DateTime.Parse(fechaMailSolucion);
                dtpEmailSolucion_datosPortugal.Font = new Font(dtpEmailSolucion_datosPortugal.Font, FontStyle.Bold);
            }
            else
            {
                dtpEmailSolucion_datosPortugal.Text = null;
            }

            pnlDatosPortugal.Visible = true;

            this.Text = "Especificación datos adicionales Portugal";
        }


        private ComboBox cmbTipo;
        private ComboBox cmbProcedencia;
        private ComboBox cmbEstado;

        public EspecificacionFamilia(DataGridView dgv, ComboBox cmbTipo, ComboBox cmbProcedencia, ComboBox cmbEstado)
        {
            InitializeComponent();

            this.dgv = dgv;
            this.cmbTipo = cmbTipo;
            this.cmbProcedencia = cmbProcedencia;
            this.cmbEstado = cmbEstado;

            pnlChMovManual.Visible = true;

            this.Text = "Especificar movimiento CH manual";
        }

        private String bultos;
        private String datosEntrega;

        public EspecificacionFamilia(String rma, Label lblRespuesta_insertarRMAs, String bultos, String datosEntrega, int idUsuario)
        {
            InitializeComponent();

            this.lblRespuesta_insertarRMAs = lblRespuesta_insertarRMAs;
            this.rma = rma;
            this.bultos = bultos;
            this.datosEntrega = datosEntrega;
            this.idUsuario = idUsuario;

            pnlRevisarBultos.Visible = true;

            this.Text = "AVISO: CONFIRMACIÓN DE BULTOS";

            try
            {
                lblConfirmarRMA_revisarBultos.Text = "Vas a confirmar el RMA: " + rma;
                lblDatosEntrada_revisarBultos.Text = "con entrada número " + datosEntrega.Split(' ')[2] + " y fecha " + datosEntrega.Split(' ')[0];
            }
            catch (Exception)
            {
                MessageBox.Show("Este RMA tiene más de una entrada.\n\nPor favor, antes de confirmar selecciona la entrada que estás confirmando.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                this.Close();
            }

            tbBultos_revisarBultos.Text = bultos;
            lblRespuesta_insertarRMAs.Text = "0";

            btnCancelar_revisarBultos.Focus();
        }

        public EspecificacionFamilia(DataGridView dgv, int idUsuario, String origen)
        {
            InitializeComponent();

            this.dgv = dgv;
            this.idUsuario = idUsuario;
            this.origen = origen;

            pnlAsignarAcerCamion.Visible = true;

            this.Text = "Asignación de " + origen + " a un camión";

            cargaComboBoxTransporte(cmbTransporte_acerCamion);
        }

        public EspecificacionFamilia(DataGridView dgv, DataGridViewCellEventArgs ePrincipal, int idUsuario)
        {
            InitializeComponent();


            this.dgv = dgv;
            this.ePrincipal = ePrincipal;
            this.idUsuario = idUsuario;

            pnlDatosPallet.Visible = true;

            this.Text = "Datos salida pallet";

            cargaInfoPallet(dgv.Rows[ePrincipal.RowIndex].Cells["id_consultarPallet"].Value.ToString());
        }

        private String usuario;

        public EspecificacionFamilia(int tipo, int idUser, String user)
        {
            InitializeComponent();

            this.tipo = tipo;
            this.idUsuario = idUser;
            this.usuario = user;
  
            cargarusuarios();
            pnlInformeProduccion.Visible = true;
            this.Text = "Producción";
        }
        

        private void cargaCmbFamilias()
        {
            cmbFamilias.Items.Clear();

            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String query = "SELECT idFamilia, nombreFamilia FROM familias " +
                "INNER JOIN gseb_monal_familias ON familias.idFamilia = gseb_monal_familias.familiaMonal " +
                "WHERE familiaGseb = '" + codigoFamilia + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbFamilias.Items.Add(mySqlDataReader["idFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString());
                }
                
            }
            mySqlDataReader.Close();

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }

        private void btnConfirmar_Click(object sender, EventArgs e)
        {
            if(cmbFamilias.Text != "")
            {
                String[] datosFamilia = cmbFamilias.Text.Split('.');
                codigoFamilia = int.Parse(datosFamilia[0]);

                dgvTest.Rows[ePrincipal.RowIndex].Cells["familia_test"].Value = cmbFamilias.Text;

                DialogResult confirmar = MessageBox.Show("¿Deseas guardar como predeterminada esta familia para est cmmf y referencia?\n" +
                    "-No se podrá modificar esto en un futuro-",
                                   "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

                if (confirmar == DialogResult.Yes)
                {
                    if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                    String query = "UPDATE ref_cmmf_fam SET familiaCorrecta = 1, codigoFamilia = '" + codigoFamilia + "' " +
                        "WHERE cmmf = '" + cmmf + "' AND referenciaProducto = '" + referencia + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
                }

                test.realizarTest(ePrincipal, int.Parse(datosFamilia[0]), dgvTest, idProducto, lblPregunta_testIris, btnAccionDerecha_testIris, btnAccionIzquierda_testIris, btnFinalizarTest_testIris, idUsuario, cmbRMA_test, cmbPallet_testIris, lblTiempo_medio, tab_test, pnlTestIris, tbFamilia_testIris, 0, cmmf, null);

                this.Close();
            }
            else
            {
                MessageBox.Show("Es necesario especificar una familia para continuar",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            
        }

        //____________________________________HOJA EN BLANCO_________________________________________

        private void btnConfirmar_hojaEnBlanco_Click(object sender, EventArgs e)
        {
            confirmarHojaEnBlanco();
        }

        private void tbIdentificador_hojaEnBlanco_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                confirmarHojaEnBlanco();
            }
        }

        private void confirmarHojaEnBlanco()
        {
            dgvTest.Rows.Clear();

            cmbRMA_test.Text = "HB-" + tbIdentificador_hojaEnBlanco.Text;
            cmbRMA_test.Enabled = false;
            btnCargarRMA_test.Enabled = false;
            btnSearchRMAs_testIris.Enabled = false;
            btnBuscarNDevolucion_test.Enabled = false;
            btnAgrupar_test.Enabled = false;
            pnlHojaEnBlanco_test.BackColor = Color.LightCoral;
            tbDescripcion_test.Text = "";
            tbProveedor_test.Text = "";


            dgvTest.AllowUserToAddRows = true;
            dgvTest.Columns["cmmf_test"].ReadOnly = false;
            dgvTest.Columns["refProducto_test"].ReadOnly = false;
            dgvTest.Enabled = true;

            this.Close();
        }

        //___________________________________________ESPECIFICACIÓN TRANSPORTE________________________________________________________

        private void cargaCamionesMismoNCamion(int nCamion)
        {
            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String camion = "";

            String query = "SELECT idCamion, NCamion, nombreEmpresa FROM cabecera_camion " +
                "INNER JOIN transporte ON cabecera_camion.idTransporte = transporte.idTransporte " +
                "WHERE NCamion = '" + nCamion + "' AND fechaEntrega LIKE '%" + DateTime.Today.ToString("yyyy") + "%'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    camion = mySqlDataReader["NCamion"].ToString() + "-" + mySqlDataReader["nombreEmpresa"].ToString();
                    cmbTransporte_especificarTransporte.Items.Add(camion);
                }
            }
            mySqlDataReader.Close();

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }

        private void btnConfirmar_especificarTransporte_Click(object sender, EventArgs e)
        {
            String nombreEmpresa = cmbTransporte_especificarTransporte.Text.Split('-')[1];
            int idTransporte = 0;

            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String query = "SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + nombreEmpresa + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                
                idTransporte = int.Parse(mySqlDataReader["idTransporte"].ToString());                
            }
            mySqlDataReader.Close();

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }

            String year = DateTime.Today.ToString("yyyy");

            whereQueryConsultaRMA += " AND linea_camion.idCamion = (SELECT idCamion FROM cabecera_camion " +
                "WHERE cabecera_camion.NCamion = '" + nCamion + "' AND idTransporte = '" + idTransporte + "' " +
                "AND fechaEntrega LIKE '%" + year + "%')";
            String innerQuery = "INNER JOIN linea_camion on cabeceras_rma.rma = linea_camion.rma";

            if (whereQueryConsultaRMAEntradas.Contains("entradas.fecha"))
            {
                whereQueryConsultaRMAEntradas += " AND entradas.numCamion = '" + nCamion + ". " + nombreEmpresa + "'";
            }
            else
            {
                whereQueryConsultaRMAEntradas += " AND entradas.numCamion = '" + nCamion + ". " + nombreEmpresa + "' AND entradas.fecha LIKE '%" + year + "%'";
            }

            consultar.cargaLotes(whereQueryConsultaRMA, whereQueryConsultaRMAEntradas, innerQuery, dgvConsultarLote);

            this.Close();
        }

        //_________________________________________________ASIGNACIÓN RMA_________________________________________________________________
        private void btnConfirmar_asignarRMA_Click(object sender, EventArgs e)
        {
            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String query = "SELECT rma, estado FROM cabeceras_rma WHERE rma = '" + tbRMA_asignarRMA.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                String estado = mySqlDataReader["estado"].ToString();
                mySqlDataReader.Close();

                DialogResult confirm = MessageBox.Show("El RMA introducido ya existe, ¿estás seguro que deseas eliminar completamente el RMA actual, " +
                    "" + cmbRMA_consultarTest.Text + " y toda su información pasarsela al RMA introducido " + tbRMA_asignarRMA.Text + "?",
                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if (confirm == DialogResult.Yes)
                {
                    if(estado == "En proceso")
                    {
                        actualizaDatosCabeceraNuevoRma(cmbRMA_consultarTest.Text, tbRMA_asignarRMA.Text);

                        query = "DELETE FROM linea_camion WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                    else
                    {
                        query = "UPDATE linea_camion SET rma = '" + tbRMA_asignarRMA.Text + "' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "UPDATE pallet_lote SET rma = '" + tbRMA_asignarRMA.Text + "' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();
                    }

                    query = "UPDATE lineas_rma SET rma = '" + tbRMA_asignarRMA.Text + "' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "UPDATE linea_test_productos SET rma = '" + tbRMA_asignarRMA.Text + "' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "DELETE FROM cabeceras_rma WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                        "('" + idUsuario + "', 'Traspasada toda la información del RMA " + cmbRMA_consultarTest.Text + " al RMA existente " +
                        tbRMA_asignarRMA.Text + ". Además eliminado completamente el anterior.', " +
                        "'" + DateTime.Now + "', 'Oficina')";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();
                }
            }
            else
            {
                mySqlDataReader.Close();

                DialogResult confirm = MessageBox.Show("¿Estás seguro que deseas asignarle el RMA: " + tbRMA_asignarRMA.Text + " " +
                    "al identificador temporal: " + cmbRMA_consultarTest.Text + "?",
                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if(confirm == DialogResult.Yes)
                {
                    //Cambiamos el rma en todas las tablas pertinentes al RMA final
                    query = "UPDATE cabeceras_rma SET rma = '" + tbRMA_asignarRMA.Text + "' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "UPDATE lineas_rma SET rma = '" + tbRMA_asignarRMA.Text + "' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "UPDATE linea_test_productos SET rma = '" + tbRMA_asignarRMA.Text + "' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "UPDATE pallet_lote SET rma = '" + tbRMA_asignarRMA.Text + "' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "UPDATE linea_camion SET rma = '" + tbRMA_asignarRMA.Text + "' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUsuario + "', 'Cambiado completamente el RMA: " + cmbRMA_consultarTest.Text + " por el RMA: " + tbRMA_asignarRMA.Text + ".', " +
                            "'" + DateTime.Now + "', 'Oficina')";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();
                }                
            }

            MessageBox.Show("RMA cambiado correctamente.",
                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            cmbRMA_consultarTest.Text = tbRMA_asignarRMA.Text;

            this.Close();

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }

        private void actualizaDatosCabeceraNuevoRma(String rmaAntiguo, String rmaNuevo)
        {
            String query = "";

            if (numEntrada != 1)
            {
                query = "SELECT numEntrada, fecha, numCamion, informacion, fechaTest FROM entradas WHERE rma = '" + rmaAntiguo + "' AND numEntrada = '" + numEntrada + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                String fecha = "", numCamion = "", informacion = "", fechaTest = "", agencia = "";

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    try
                    {
                        fecha = mySqlDataReader["fecha"].ToString().Substring(0, 10);
                        fecha = fecha.Split('/')[2] + "-" + fecha.Split('/')[1] + "-" + fecha.Split('/')[0];
                    }
                    catch (Exception) { }
                    
                    numCamion = mySqlDataReader["numCamion"].ToString();
                    informacion = mySqlDataReader["informacion"].ToString();
                    fechaTest = mySqlDataReader["fechaTest"].ToString();
                }
                mySqlDataReader.Close();

                query = "UPDATE cabeceras_rma SET estado = 'Cerrado', numEntradas = '1', fechaEntrega = '" + fecha + "', fechaTest = '" + fechaTest + "' WHERE rma = '" + rmaNuevo + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                if (numCamion != "Agencia")
                {
                    query = "INSERT INTO linea_camion (idCamion, rma, numBultos, numEntrada) VALUES " +
                    "((SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + numCamion.Split('.')[0] + "' " +
                    "AND cabecera_camion.idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + numCamion.Split('.')[1].Substring(1) + "') " +
                    "AND cabecera_camion.fechaEntrega LIKE '" + DateTime.Now.ToString("yyyy") + "%'), " +
                    "'" + rmaNuevo + "', '1', '1')";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    agencia = "No";
                }
                else
                {
                    agencia = "Si";
                }

                query = "INSERT INTO pallet_lote (rma, idPallet, numero_pallet, bultos, Test, agencia) VALUES " +
                    "('" + rmaNuevo + "', '0', '" + informacion.Split(':')[0] + "', '" + informacion.Split(':')[1].Substring(1) + "', '1', '" + agencia + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();
            }
            else
            {
                mySqlDataReader.Close();

                query = "SELECT fechaEntrega, fechaTest FROM cabeceras_rma WHERE rma = '" + rmaAntiguo + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                String fechaEntrega = "", fechaTest = "";

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    try
                    {
                        fechaEntrega = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                        fechaEntrega = fechaEntrega.Split('/')[2] + "-" + fechaEntrega.Split('/')[1] + "-" + fechaEntrega.Split('/')[0];
                        fechaTest = mySqlDataReader["fechaTest"].ToString();
                        fechaTest = fechaTest.Replace("//", "/");
                    }
                    catch (Exception) { }
                }
                mySqlDataReader.Close();

                query = "UPDATE cabeceras_rma SET estado = 'Cerrado', numEntradas = '1', fechaEntrega = '" + fechaEntrega + "', fechaTest = '" + fechaTest + "' WHERE rma = '" + rmaNuevo + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                query = "SELECT idCamion FROM linea_camion WHERE rma = '" + rmaAntiguo + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlDataReader = mySqlCommand.ExecuteReader(); ;

                int idCamion = 0;

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    try
                    {
                        idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                    }
                    catch (Exception) { }
                }
                mySqlDataReader.Close();

                query = "INSERT INTO linea_camion (idCamion, rma, numBultos, numEntrada) VALUES " +
                    "('" + idCamion + "', '" + rmaNuevo + "', '1', '1')";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                query = "SELECT idPallet, numero_pallet, bultos, Test, agencia FROM pallet_lote WHERE rma = '" + rmaAntiguo + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlDataReader = mySqlCommand.ExecuteReader(); ;

                String idPallet = "", numeroPallet = "", bultos = "", test = "", agencia = "";

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    try
                    {
                        idPallet = mySqlDataReader["idPallet"].ToString();
                        numeroPallet = mySqlDataReader["numero_pallet"].ToString();
                        bultos = mySqlDataReader["bultos"].ToString();
                        test = mySqlDataReader["Test"].ToString();
                        agencia = mySqlDataReader["agencia"].ToString();
                    }
                    catch (Exception) { }
                }
                mySqlDataReader.Close();

                query = "INSERT INTO pallet_lote (rma, idPallet, numero_pallet, bultos, Test, agencia) VALUES " +
                    "('" + rmaNuevo + "', '" + idPallet + "', '" + numeroPallet + "', '" + bultos + "', '" + test + "', '" + agencia + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();
            }

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                "('" + idUsuario + "', 'Traspasados los datos de la cabecera automáticamente del RMA: " + rmaAntiguo + " al RMA nuevo: " + rmaNuevo + " para conservar datos de entrada y camión', " +
                "'" + DateTime.Now + "', 'Oficina')";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlCommand.ExecuteNonQuery();
        }

        //________________________________________________________FACTURAR MES____________________________________________________________________________
        private void btnConfirmar_facturarMes_Click(object sender, EventArgs e) 
        {
            String fechaDesde = "", fechaHasta = "", campo = "";

            if (cbFechaAbono_facturarMes.Checked == true)
            {
                fechaDesde = dtpDesde_facturarMes.Text;
                fechaHasta = dtpHasta_facturarMes.Text;

                campo = "fechaAbono";
            }
            else if (cbFechaEntrega_facturarMes.Checked == true)
            {
                fechaDesde = dtpDesdeFechaEntrega_facturarMes.Text;
                fechaHasta = dtpHastaFechaEntrega_facturarMes.Text;

                campo = "fechaEntrega";
            }

            GeneraExcel generaExcel = new GeneraExcel();

            switch (tipo)
            {
                case 3:
                    generaExcel.genera_excelFacturacion(fechaDesde, fechaHasta, pnlFacturarMes, this, campo);
                    break;
                case 13:
                    generaExcel.generaExcelDescatalogadosAbonados(fechaDesde, fechaHasta, pnlFacturarMes, this, campo);
                    break;
            }
        }

        //___________________________________________________ASIGNAR RMA'S A UN CAMIÓN____________________________________________________________________________

        private void cargaComboBoxTransporte(ComboBox cmb)
        {
            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String query = "SELECT nombreEmpresa FROM transporte";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmb.Items.Add(mySqlDataReader["nombreEmpresa"].ToString());
                }
            }

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }

        private void btnConfirmar_asignarRMACamion_Click(object sender, EventArgs e)
        {
            try
            {
                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                String query = "SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + tbNCamion_asignarRMACamion.Text + "' " +
                    "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbEmpresaTransporte_asignarRMACamion.Text + "') " +
                    "AND fechaEntrega LIKE '%" + DateTime.Now.ToString("yyyy") + "%'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (!mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Close();

                    MessageBox.Show("Has introducido un número de camión no asociado a ningún camión.",
                                       "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    mySqlDataReader.Read();
                    int idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());

                    mySqlDataReader.Close();

                    foreach(DataGridViewRow row in dgv.Rows)
                    {
                        try
                        {
                            if(row.Cells["insertar_llegada"].Value.ToString() == "True")
                            {
                                String rma = row.Cells["insertar_RMA"].Value.ToString();

                                query = "SELECT rma FROM linea_camion WHERE rma = '" + rma + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Close();

                                    query = "UPDATE cabeceras_rma SET estado = 'En camino' WHERE rma = '" + rma + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "UPDATE linea_camion SET idCamion = '" + idCamion + "' WHERE rma = '" + rma + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                else
                                {
                                    mySqlDataReader.Close();
                                    int numBultos = int.Parse(row.Cells["numBultos_insertarCamion"].Value.ToString());

                                    query = "INSERT INTO linea_camion (idCamion, rma, numBultos) " +
                                        "VALUES('" + idCamion + "', '" + rma + "'," + numBultos + " )";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "UPDATE cabeceras_rma SET estado = 'En camino' WHERE rma = '" + rma + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                        "('" + idUsuario + "', 'Añadido el RMA: " + rma + " a posteriorir desde oficina al camión ya creado: " + 
                                        tbNCamion_asignarRMACamion.Text+ ". " + cmbEmpresaTransporte_asignarRMACamion.Text + "', '" + DateTime.Now + "', 'Oficina')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                            }
                        }
                        catch (NullReferenceException){}
                    }

                    MessageBox.Show("Líneas agregadas al camión con número: " + tbNCamion_asignarRMACamion.Text + " correctamente.",
                                       "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    foreach(DataGridViewRow row in dgv.Rows)
                    {
                        try
                        {
                            if (row.Cells["insertar_llegada"].Value.ToString() == "True")
                            {
                                dgv.Rows.RemoveAt(row.Index);
                            }
                        }
                        catch (NullReferenceException) { }
                    }

                    this.Close();
                }

                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al asignar los RMA's seleccionados al camión especificado. Contacte con FTP Computers.",
                                       "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        //______________________________________________MODIFICAR FECHA ENTREGA CAMIÓN_________________________________________________________________

        private void btnConfirmar_modificarFechaEntregaCamion_Click(object sender, EventArgs e)
        {
            int error = 0;

            try
            {
                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                String query = "UPDATE cabecera_camion SET fechaEntrega = '" + dtpFechaEntrega_modificarFechaEntregaCamion.Text + "' " +
                    "WHERE idCamion = '" + dgv.SelectedRows[0].Cells["idCamion_consultarCamion"].Value.ToString() + "'";
                MySqlCommand mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                query = "UPDATE cabeceras_rma " +
                    "INNER JOIN linea_camion ON cabeceras_rma.rma = linea_camion.rma " +
                    "SET fechaEntrega = '" + dtpFechaEntrega_modificarFechaEntregaCamion.Text + "' " +
                    "WHERE linea_camion.idCamion = '" + dgv.SelectedRows[0].Cells["idCamion_consultarCamion"].Value.ToString() + "' AND linea_camion.numEntrada = 1";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                dgv.SelectedRows[0].Cells["fechaEntrega_consultarCamion"].Value = dtpFechaEntrega_modificarFechaEntregaCamion.Text;

                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
            catch (Exception)
            {
                error = 3; goto finModificarCamion;
            }

            finModificarCamion:
            switch (error)
            {
                case 3:
                    MessageBox.Show("Ha ocurrido un error inesperado al modificar la fecha de entrega de un camión. Contace con FTP Computers.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 0:
                    MessageBox.Show("Fecha de entrada del camión modificada correctamente.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    this.Close();
                    break;
            }
        }

        //__________________________________________________GESTIONES ADICIONALES___________________________________________________________________

        private String idGestionDatos = "";
        private DateTime horaInicio = DateTime.Now;

        private void btnGuardarGestion_gestionAdicional_Click(object sender, EventArgs e)
        {
            if(cmbGestion_gestionAdicional.Text == "")
            {
                MessageBox.Show("Es necesario especificar la gestión adicional.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                String campana = "No";

                if(cbCampana_gestionAdicional.Checked == true)
                {
                    campana = "Si";
                }

                if (this.Text.Contains("Limpieza"))
                {
                    String palletLimpieza = "NO ENCONTRADO";

                    query = "SELECT nombrePallet FROM pallets WHERE idPallet = '" + tbGenerico.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        palletLimpieza = mySqlDataReader["nombrePallet"].ToString();
                    }
                    mySqlDataReader.Close();

                    query = "INSERT INTO gestion_adicional_datos (gestion, especificacion, rma, palletLimpieza, idUsuario, campana, fechaRegistro) VALUES " +
                    "('" + cmbGestion_gestionAdicional.Text + "', '" + tbEspecificacion_gestionAdicional.Text + "', '" + tbGenerico.Text + "', '" + palletLimpieza + "', '" + idUsuario + "', '" + campana + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "')";
                }
                else
                {
                    query = "INSERT INTO gestion_adicional_datos (gestion, especificacion, rma, palletLimpieza, idUsuario, campana, fechaRegistro) VALUES " +
                    "('" + cmbGestion_gestionAdicional.Text + "', '" + tbEspecificacion_gestionAdicional.Text + "', '" + cmbRMA_test.Text + "', '', '" + idUsuario + "', '" + campana + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "')";
                }
                
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                query = "SELECT idGestionDatos FROM gestion_adicional_datos ORDER BY idGestionDatos DESC LIMIT 1";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    idGestionDatos = mySqlDataReader["idGestionDatos"].ToString();
                }
                mySqlDataReader.Close();

                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }

                MessageBox.Show("Gestión adicional insertada con éxito.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                btnTiempos_gestionAdicional.BackColor = Color.FromArgb(121, 168, 163);
                btnTiempos_gestionAdicional.Enabled = true;
            }
        }

        private void btnGuardar_controlGestion_Click(object sender, EventArgs e)
        {
            if (tbNuevaGestion_controlGestion.Text == "")
            {
                MessageBox.Show("Es necesario especificar el nombre de la nueva gestión adicional.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                String query = "INSERT INTO gestion_adicional (gestion, tipoGestion) VALUES ('" + tbNuevaGestion_controlGestion.Text + "', 'Gestion adicional')";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }

                MessageBox.Show("Nueva gestión adicional añadida con éxito.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                tbNuevaGestion_controlGestion.Text = "";
                consultar.cargaComboBoxGestion(cmbEliminarGestion_controlGestion);
            }
        }

        private void btnEliminar_controlGestion_Click(object sender, EventArgs e)
        {
            if (cmbEliminarGestion_controlGestion.Text == "")
            {
                MessageBox.Show("Es necesario especificar la gestión adicional que desea eliminar.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {

                DialogResult confirm = MessageBox.Show("¿Estás seguro que deseas eliminar la gestión adicional seleccionada?",
                                "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if(confirm == DialogResult.Yes)
                {
                    if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                    String query = "DELETE FROM gestion_adicional WHERE gestion = '" + cmbEliminarGestion_controlGestion.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }

                    MessageBox.Show("Gestión adicional eliminada con éxito.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    consultar.cargaComboBoxGestion(cmbEliminarGestion_controlGestion);
                }
            }
        }

        private void EspecificacionFamilia_FormClosed(object sender, FormClosedEventArgs e)
        {
            if(pnlControlGestion.Visible == true)
            {
                consultar.cargaComboBoxGestion(cmbRMA_test);
            }
        }

        private void btnTiempos_gestionAdicional_Click(object sender, EventArgs e)
        {
            if(idGestionDatos != "")
            {
                lblAvisoDesbloqueo_gestionAdicional.Visible = false;
                lblAvisoContando_gestionAdicional.Visible = true;

                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                if (btnTiempos_gestionAdicional.Text == "Comenzar")
                {
                    query = "UPDATE gestion_adicional_datos SET horaInicio = '" + DateTime.Now.ToString("HH:mm:ss") + "' " +
                        "WHERE idGestionDatos = '" + idGestionDatos + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    horaInicio = DateTime.Now;
                    btnTiempos_gestionAdicional.Text = "Finalizar";
                }
                else
                {
                    TimeSpan tiempoTotal = DateTime.Now - horaInicio;
                    query = "UPDATE gestion_adicional_datos SET horaFinal = '" + DateTime.Now.ToString("HH:mm:ss") + "', " +
                        "tiempoTotal = '" + tiempoTotal + "' " +
                        "WHERE idGestionDatos = '" + idGestionDatos + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    this.Close();
                }

                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
            else
            {
                MessageBox.Show("No has guardado ninguna gestión adicional.\n\nPor favor, primero guarde la gestión.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        //______________________________________________________ASIGNAR HOJA DE RUTA________________________________________________________________

        private String idCamionAux = "";

        private void cargaHojasDeRuta(String camion)
        {
            int idCamion = 0;

            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String query = "SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + camion.Split('-')[1] + "' " +
                "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + camion.Split('-')[0] + "') AND fechaEntrega LIKE '%" + DateTime.Now.ToString("yyyy") + "%'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                
                idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                idCamionAux = mySqlDataReader["idCamion"].ToString();

            }
            mySqlDataReader.Close();

            query = "SELECT identificador FROM hoja_ruta_especiales WHERE identificador NOT LIKE 'WO%' AND (idCamion = 0 OR idCamion = '" + idCamion + "')  GROUP BY identificador";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbIdentificador_hojaRuta.Items.Add(mySqlDataReader["identificador"].ToString());
                }
            }
            mySqlDataReader.Close();

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }

        private void btnConfirmar_hojaRuta_Click(object sender, EventArgs e)
        {
            if(tipo == 1)
            {
                if (cmbIdentificador_hojaRuta.Text == "")
                {
                    MessageBox.Show("Es necesario especificar el identificador de la hoja de ruta.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                    String query = "SELECT rma FROM hoja_ruta_especiales WHERE identificador = '" + cmbIdentificador_hojaRuta.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        String rma = "";
                        foreach (DataGridViewRow row in dgv.Rows)
                        {
                            row.Selected = false;
                        }

                        while (mySqlDataReader.Read())
                        {
                            rma = mySqlDataReader["rma"].ToString();

                            foreach (DataGridViewRow row in dgv.Rows)
                            {
                                if (row.Cells["validar_rma"].Value.ToString() == rma)
                                {
                                    row.Cells["validar_numPallet"].Value = tbNumPallet_hojaRuta.Text;
                                    row.Cells["validar_bultos"].Value = tbNumBultos_hojaRuta.Text;
                                    row.Cells["validar_confirmar"].Value = true;

                                    DataGridViewRow newRow = row;
                                    dgv.Rows.RemoveAt(row.Index);
                                    dgv.Rows.Insert(0, newRow);
                                    newRow.Selected = true;
                                }
                            }
                        }
                    }
                    mySqlDataReader.Close();

                    query = "UPDATE hoja_ruta_especiales SET idCamion = '" + idCamionAux + "' WHERE identificador = '" + cmbIdentificador_hojaRuta.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
                    this.Close();
                }
            }
            else if(tipo == 2)
            {

                foreach (DataGridViewRow row in dgv.SelectedRows)
                {
                    row.Cells["validar_numPallet"].Value = tbNumPallet_hojaRuta.Text;
                    row.Cells["validar_bultos"].Value = tbNumBultos_hojaRuta.Text;
                    row.Cells["validar_confirmar"].Value = true;

                    DataGridViewRow newRow = row;
                    dgv.Rows.RemoveAt(row.Index);
                    dgv.Rows.Insert(0, newRow);
                    newRow.Selected = true;
                }
                
                this.Close();
            }
        }

        //________________________________________________________ELIMINAR LÍNEA____________________________________________________________________
        
        private void btnRemplazar_eliminarLinea_Click(object sender, EventArgs e)
        {
            int error = 0;
            String terminacion = "vo";
            if(dgv.Name == "dgvTest")
            {
                terminacion = "test";
            }

            foreach (DataGridViewRow row in dgv.SelectedRows)
            {
                if (row.Cells["cmmf_" + terminacion].Style.BackColor == Color.FromArgb(255, 210, 180, 222))
                {
                    MessageBox.Show("No se puede remplazar una línea ya remplazada o sobrante.\n\nEn el caso de tratarse de una línea remplazada: Eliminala primero y remplaza el \"CMMF padre\"." +
                        "\n\nDe tratarse de una línea sobrante elimina la línea sobrante y remplaza por un CMMF que venía de inicio en el RMA.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    error = 1;
                }
            }

            if(error == 0)
            {
                error = test.deleteLineaTest(dgv, cmb, "", label, idUsuario, numEntrada);
                this.Close();

                if (error == 0)
                {
                    InsertLineaTest insertLineaTest = new InsertLineaTest(dgv, label, idUsuario, cmb.Text);
                    insertLineaTest.Show();
                }
            }     
        }

        private void btnAnular_eliminarLinea_Click(object sender, EventArgs e)
        {
            if(dgv.Name == "dgvRoturas")
            {
                test.deleteLineaTest(dgv, cmb, pallet, label, idUsuario, numEntrada);
                this.Close();
            }
            else
            {
                test.deleteLineaTest(dgv, cmb, "", label, idUsuario, numEntrada);
                this.Close();
            }
        }

        //__________________________________________________________________________CAMBIAR ARTÍCULO A OTRO RMA___________________________________________________________________________________________
       
        private void btnConfirmar_cambiarRMA_Click(object sender, EventArgs e)
        {
            //try
            //{
                int error = 0;
                String estado = "";

                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                String query = "SELECT rma, estado FROM cabeceras_rma WHERE rma = '" + tbRMA_cambiarRMA.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    estado = mySqlDataReader["estado"].ToString();
                    mySqlDataReader.Close();

                    MessageBox.Show("Estado: " + estado);

                    if (estado == "En proceso")
                    {
                        MessageBox.Show(cmb.Name + ": " + cmb.Text + ", tbRMA_cambiarRMA.Text: " + tbRMA_cambiarRMA.Text);
                        actualizaDatosCabeceraNuevoRma(cmb.Text, tbRMA_cambiarRMA.Text);
                    }
                    
                    foreach (DataGridViewRow row in dgv.SelectedRows)
                    {
                        query = "UPDATE linea_test_productos SET rma = '" + tbRMA_cambiarRMA.Text + "' WHERE idTest_linea = '" + row.Cells["id_consultarTest"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "UPDATE lineas_rma SET rma = '" + tbRMA_cambiarRMA.Text + "' WHERE idLineas_rma = '" + row.Cells["id_consultarTest"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                "('" + idUsuario + "', 'Cambiado el artículo con id: " + row.Cells["id_consultarTest"].Value.ToString() + ", " +
                                "CMMF: " + row.Cells["cmmf_consultarTest"].Value.ToString() + ", " +
                                "referencia: " + row.Cells["referencia_consultarTest"].Value.ToString() + " perteneciente al RMA: " + cmb.Text + ", al nuevo " +
                                "RMA: " + tbRMA_cambiarRMA.Text + "', '" + DateTime.Now + "', 'Oficina')";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();

                        dgv.Rows.RemoveAt(row.Index);
                    }
                }
                else
                {
                    mySqlDataReader.Close();
                    error = 1;
                }

                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }

                fin:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("El RMA introducido no existe, revisa que lo has escrito correctamente.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 0:
                        MessageBox.Show("Artículo cambiado de RMA correctamente.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        this.Close();
                        break;
                }
            /*}
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cambiar el artículo seleccionado a otro RMA. Por favor, contacte con FTP Computers.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }*/
        }

        //__________________________________________________________________________CAMBIAR ARTÍCULO A OTRO PALLET___________________________________________________________________________________________

        private void cargaCmbPallets()
        {
            String tipoPallet = "";

            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String query = "SELECT tipoPallet FROM pallets " +
                "INNER JOIN linea_test_productos ON pallets.idPallet = linea_test_productos.idPallet " +
                "WHERE linea_test_productos.idTest_linea = '" + dgv.SelectedRows[0].Cells["id_consultarTest"].Value.ToString() + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                
                    tipoPallet = mySqlDataReader["tipoPallet"].ToString();
                
            }
            mySqlDataReader.Close();

            query = "SELECT nombrePallet FROM pallets WHERE tipoPallet = '" + tipoPallet + "' AND cerrado = 0 ORDER BY idPallet DESC LIMIT 50";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbPallets_cambiarPallet.Items.Add(mySqlDataReader["nombrePallet"].ToString());
                }
            }

            mySqlDataReader.Close();
            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }

        private void btnConfirmar_cambiarPallet_Click(object sender, EventArgs e)
        {
            int error = 0;
            String idPallet = "", query = "";

            if(cmbPallets_cambiarPallet.Text == "")
            {
                error = 1; goto finConfirmarCambiarPallet;
            }

            DialogResult confirm = MessageBox.Show("¿Estás segura de que deseas cambiar los artículos seleccionados a este pallet?.",
                                   "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if(confirm != DialogResult.Yes)
            {
                error = -1; goto finConfirmarCambiarPallet;
            }

            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            query = "SELECT idPallet FROM pallets WHERE nombrePallet = '" + cmbPallets_cambiarPallet.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                idPallet = mySqlDataReader["idPallet"].ToString();

            }
            mySqlDataReader.Close();

            foreach (DataGridViewRow row in dgv.SelectedRows)
            {
                query = "UPDATE linea_test_productos SET idPallet = '" + idPallet + "' " +
                "WHERE idTest_linea = '" + row.Cells["id_consultarTest"].Value.ToString() + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                row.Cells["palletDestino_consultarTest"].Value = cmbPallets_cambiarPallet.Text;
            }

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            
            finConfirmarCambiarPallet:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha seleccionado ningún pallet, por favor, seleccione uno.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 0:
                    MessageBox.Show("Artículos cambiados de pallet correctamente.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    this.Close();
                    break;
            }
        }

        //__________________________________________________________________________ESPECIFICAR FECHA ENTRADA CORRECTA PARCEL / AGENCIA___________________________________________________________________________________________

        private void btnConfirmar_validarParcel_Click(object sender, EventArgs e)
        {
            //Tipo = 1; PARCEL
            //Tipo = 2; AGENCIA

            String query = "";

            if(tipo == 1)
            {
                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                query = "UPDATE cabecera_parcel SET llegada = 'Si', fechaEntrada = '" + dtpFechaEntrada_validarParcel.Text + "' " +
                "WHERE idParcel = '" + idParcel + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }

                MessageBox.Show("Mercancía parcel validada con éxito.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                agregarIncidenciaValidar.Close();
                this.Close();
            }
            else if(tipo == 2)
            {
                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                if(numEntradas != 0)
                {
                    numEntradas = numEntradas++;
                    query = "INSERT INTO entradas (rma, numEntrada, fecha, numCamion, informacion) " +
                        "VALUES('" + idParcel + "', '" + (numEntradas + 1) + "', '" + dtpFechaEntrada_validarParcel.Text + "', '', '')";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "UPDATE cabeceras_rma SET numEntradas = '" + (numEntradas + 1) + "', estado = 'En camino' " +
                        "WHERE rma = '" + idParcel + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();
                }
                else
                {
                    if (idParcel.StartsWith("HB"))
                    {
                        query = "INSERT INTO cabeceras_rma (`nDevolucion`, `rma`, `idCliente`, `estado`, `creadoEl`, `fechaEntrega`, `udTotalesAlbaran`, numEntradas) " +
                                    "VALUES ('" + idParcel + "', '" + idParcel + "', '0', 'En camino', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '" + dtpFechaEntrada_validarParcel.Text + "', '" + 0 + "', '1')";
                    }
                    else
                    {
                        query = "UPDATE cabeceras_rma SET fechaEntrega = '" + dtpFechaEntrada_validarParcel.Text + "', numEntradas = '" + (numEntradas + 1) + "', estado = 'En camino' " +
                            "WHERE rma = '" + idParcel + "'";
                    }
                    
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();
                }

                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
                lblRespuesta_insertarRMAs.Text = "INSERTADO";
                this.Close();
            }
            else if (tipo == 3)
            {
                lblRespuesta_insertarRMAs.Text = dtpFechaEntrada_validarParcel.Text;
                this.Close();
            }
            else if (tipo == 4)
            {
                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                //Actualizamos a 0 porque al poner 0, luego al sacar el inventario no saldrá dicho pallet porque no enlazará con el INNER JOIN de camiones, porque no existe un camión con id 0, es la forma de "quitarlo" del almacén
                query = "UPDATE pallets SET idCamionSalida = 0, fechaSalidaAsociacion = '" + dtpFechaEntrada_validarParcel.Text + "' WHERE idPallet = '" + idProducto + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUsuario + "', 'Marcada la salida del pallet con id: " + idProducto + " y nombre: " + pallet + " con fecha: " + dtpFechaEntrada_validarParcel.Text + ". " +
                    "Con la opción de salida pallets asociación en consultar pallet', '" + DateTime.Now + "', 'Oficina')";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }

                MessageBox.Show("Marcada la salida del pallet del almacén correctamente",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.Close();
            }
        }

        //__________________________________________________________________________ESPECIFICAR FECHA ENTRADA CORRECTA PARCEL___________________________________________________________________________________________

        private void calculaSegundasEntradas()
        {
            int index = 0;
            String agencia = "";

            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String query = "SELECT cabeceras_rma.fechaEntrega, pallet_lote.agencia, pallet_lote.numero_pallet, pallet_lote.bultos " +
                "FROM cabeceras_rma " +
                "INNER JOIN pallet_lote ON cabeceras_rma.rma = pallet_lote.rma " +
                "WHERE cabeceras_rma.rma = '" + tbRMA_segundasEntradas.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            
            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                index = dgvSegundasEntradas.Rows.Add();
               
                dgvSegundasEntradas.Rows[index].Cells["numEntrada_segundasEntradas"].Value = 1;
                dgvSegundasEntradas.Rows[index].Cells["fecha_segundasEntradas"].Value = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                dgvSegundasEntradas.Rows[index].Cells["descripcion_segundasEntradas"].Value = mySqlDataReader["numero_pallet"].ToString() + ": " + mySqlDataReader["bultos"].ToString();
                agencia = mySqlDataReader["agencia"].ToString();

                if (agencia == "Si")
                {
                    dgvSegundasEntradas.Rows[index].Cells["camion_segundasEntradas"].Value = "Agencia";
                }
            }
            mySqlDataReader.Close();

            if(agencia == "No")
            {
                query = "SELECT cabecera_camion.NCamion, transporte.nombreEmpresa " +
                    "FROM cabecera_camion " +
                    "INNER JOIN linea_camion ON cabecera_camion.idCamion = linea_camion.idCamion " +
                    "INNER JOIN transporte ON cabecera_camion.idTransporte = transporte.idTransporte " +
                    "WHERE linea_camion.rma = '" + tbRMA_segundasEntradas.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    dgvSegundasEntradas.Rows[index].Cells["camion_segundasEntradas"].Value = mySqlDataReader["NCamion"].ToString() + ". " + mySqlDataReader["nombreEmpresa"].ToString();
                }
                mySqlDataReader.Close();
            }

            query = "SELECT numEntrada, fecha, numCamion, informacion FROM entradas WHERE rma = '" + tbRMA_segundasEntradas.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    index = dgvSegundasEntradas.Rows.Add();

                    dgvSegundasEntradas.Rows[index].Cells["numEntrada_segundasEntradas"].Value = mySqlDataReader["numEntrada"].ToString();
                    dgvSegundasEntradas.Rows[index].Cells["fecha_segundasEntradas"].Value = mySqlDataReader["fecha"].ToString().Substring(0, 10);
                    dgvSegundasEntradas.Rows[index].Cells["camion_segundasEntradas"].Value = mySqlDataReader["numCamion"].ToString();
                    dgvSegundasEntradas.Rows[index].Cells["descripcion_segundasEntradas"].Value = mySqlDataReader["informacion"].ToString();
                }
            }
            mySqlDataReader.Close();

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }

        //______________________________________________________________ESPECIFICACION PALLET ACER__________________________________________________________________________________

        private void cargaPalletsAcer()
        {
            dgvEspecificarPalletAcer.Rows.Clear();

            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String query = "SELECT pallets.idPallet, pallets.nombrePallet FROM pallets " +
                "INNER JOIN lineas_acer ON pallets.idPallet = lineas_acer.palletDestino " +
                "WHERE lineas_acer.referencia = '" + referencia + "' AND lineas_acer.rma = '" + rma + "' " +
                "AND lineas_acer.pallet = '" + pallet + "' GROUP BY palletDestino";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                int index = 0;

                while (mySqlDataReader.Read())
                {
                    index = dgvEspecificarPalletAcer.Rows.Add();

                    dgvEspecificarPalletAcer.Rows[index].Cells["idPallet_especificarPalletAcer"].Value = mySqlDataReader["idPallet"].ToString();
                    dgvEspecificarPalletAcer.Rows[index].Cells["nombrePallet_especificarPalletAcer"].Value = mySqlDataReader["nombrePallet"].ToString();
                }
            }
            mySqlDataReader.Close();

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }

        private void dgvEspecificarPalletAcer_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            String idLineasAcer = "";

            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            //Buscaremos primero si de la referencia que va a elimiar lineas hay una 
            //insertada de más, es decir, que la habían añadido sobrepasando las unidades
            //establecidas que iban a llegar, de ser así eliminaremos esa primero completamente
            String query = "SELECT idLineas_rma " +
                "FROM lineas_rma " +
                "INNER JOIN lineas_acer ON lineas_rma.idLineas_rma = lineas_acer.idLineasAcer " +
                "WHERE lineas_rma.referencia = '" + referencia + "' AND lineas_rma.rma = '" + rma + "' " +
                "AND lineas_acer.pallet = '" + pallet + "' AND lineas_acer.palletDestino = '" + dgvEspecificarPalletAcer.Rows[e.RowIndex].Cells["idPallet_especificarPalletAcer"].Value.ToString() + "' " +
                "AND llegada = 'Insertada' LIMIT 1";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                idLineasAcer = mySqlDataReader["idLineas_rma"].ToString();
                mySqlDataReader.Close();

                query = "DELETE FROM lineas_rma " +
                   "WHERE idLineas_rma = '" + idLineasAcer + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                query = "DELETE FROM lineas_acer " +
                   "WHERE idLineasAcer = '" + idLineasAcer + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + idLineasAcer + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                dgv.Rows[ePrincipal.RowIndex].Cells["unidades_acer"].Value = (int.Parse(dgv.Rows[ePrincipal.RowIndex].Cells["unidades_acer"].Value.ToString()) - 1);
            }
            else
            {
                mySqlDataReader.Close();

                //Comprobaré cuantas unidades hay dentro de ese pallet, por si solo hay una, en vez de restarle uno
                //eliminar directamente la línea.
                query = "SELECT idLineasAcer FROM lineas_acer " +
                "WHERE referencia = '" + referencia + "' AND rma = '" + rma + "' " +
                    "AND pallet = '" + pallet + "' AND lineas_acer.palletDestino = '" + dgvEspecificarPalletAcer.Rows[e.RowIndex].Cells["idPallet_especificarPalletAcer"].Value.ToString() + "' " +
                    "AND unidadesPunteadas = '1' LIMIT 1";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    idLineasAcer = mySqlDataReader["idLineasAcer"].ToString();
                    mySqlDataReader.Close();

                    query = "UPDATE lineas_acer SET unidadesPunteadas = 0 AND palletDestino = 0 " +
                        "WHERE idLineasAcer = '" + idLineasAcer + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + idLineasAcer + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();
                }
                else
                {
                    mySqlDataReader.Close();
                }
            }

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }

            this.Close();
        }


        //_______________________________________________________ESPECIFICAR OPCIÓN TIPO DE IMPRESIÓN CONTENIDO DE UN PALLET__________________________________________________________________________________
        private void btnAgrupado_opcionImprimirPallet_Click(object sender, EventArgs e)
        {
            this.Cursor = Cursors.WaitCursor;
            GeneraExcel generaExcel = new GeneraExcel();
            generaExcel.genera_excelInfoPallet(dgv, 1);
            this.Cursor = Cursors.Default;
            this.Close();
        }

        private void btnDesagrupado_opcionImprimirPallet_Click(object sender, EventArgs e)
        {
            this.Cursor = Cursors.WaitCursor;
            GeneraExcel generaExcel = new GeneraExcel();
            generaExcel.genera_excelInfoPallet(dgv, 2);
            this.Cursor = Cursors.Default;
            this.Close();
        }


        //_______________________________________________________TRASPASAR RMA'S RESTANTES A NUEVO CAMIÓN SELECCIONADO__________________________________________________________________________________


        private void cargaCmbTransporteTraspasarRMAs()
        {
            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String query = "SELECT nombreEmpresa FROM transporte";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbEmpresa_traspasarRMAs.Items.Add(mySqlDataReader["nombreEmpresa"].ToString());
                }
            }

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }

        private void btnConfirmar_traspasarRMAs_Click(object sender, EventArgs e)
        {
            try
            {
                String query = "";

                        if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                query = "SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + tbNCamion_traspasarRMAs.Text + "' " +
                    "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbEmpresa_traspasarRMAs.Text + "') " +
                    "AND fechaEntrega LIKE '%" + DateTime.Today.ToString("yyyy") + "%'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (!mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Close();

                    MessageBox.Show("Has introducido un número de camión que no está asociado a ningún camión.",
                                       "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    mySqlDataReader.Close();

                    DialogResult confirm = MessageBox.Show("Vas a traspasar todos los RMA's pendientes de tratar de este camión al camión especificado.\n\n¿Estás seguro?",
                        "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                    if (confirm == DialogResult.Yes)
                    {
                        foreach (DataGridViewRow row in dgv.Rows)
                        {
                            query = "UPDATE linea_camion SET idCamion = (SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + tbNCamion_traspasarRMAs.Text + "' " +
                                "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbEmpresa_traspasarRMAs.Text + "') " +
                                "AND fechaEntrega LIKE '%" + DateTime.Today.ToString("yyyy") + "%') WHERE rma = '" + row.Cells["validar_rma"].Value.ToString() + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConnection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUsuario + "', 'Traspasado el RMA " + row.Cells["validar_rma"].Value.ToString() + " del camión " + cmb.Text +" al " +
                            "camión " + tbNCamion_traspasarRMAs.Text + "-" + cmbEmpresa_traspasarRMAs.Text + "', " +
                            "'" + DateTime.Now + "', 'Validar')";
                            mySqlCommand = new MySqlCommand(query, mySqlConnection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                    }
                }

                MessageBox.Show("RMA's traspados correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                this.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al traspasar todos los RMA's restantes al camión siguiente.\n\nError: " + ex,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }

        private void cbFechaAbono_facturarMes_CheckedChanged(object sender, EventArgs e)
        {
            if(cbFechaAbono_facturarMes.Checked == true)
            {
                cbFechaEntrega_facturarMes.Checked = false;
                dtpDesdeFechaEntrega_facturarMes.Enabled = false;
                dtpHastaFechaEntrega_facturarMes.Enabled = false;

                dtpDesde_facturarMes.Enabled = true;
                dtpHasta_facturarMes.Enabled = true;
            }
            else
            {
                cbFechaEntrega_facturarMes.Checked = true;
                dtpDesdeFechaEntrega_facturarMes.Enabled = true;
                dtpHastaFechaEntrega_facturarMes.Enabled = true;

                dtpDesde_facturarMes.Enabled = false;
                dtpHasta_facturarMes.Enabled = false;

            }
        }

        private void cbFechaEntrega_facturarMes_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaEntrega_facturarMes.Checked == true)
            {
                cbFechaAbono_facturarMes.Checked = false;
                dtpDesde_facturarMes.Enabled = false;
                dtpHasta_facturarMes.Enabled = false;

                dtpDesdeFechaEntrega_facturarMes.Enabled = true;
                dtpHastaFechaEntrega_facturarMes.Enabled = true;
            }
            else
            {
                cbFechaAbono_facturarMes.Checked = true;
                dtpDesde_facturarMes.Enabled = true;
                dtpHasta_facturarMes.Enabled = true;

                dtpDesdeFechaEntrega_facturarMes.Enabled = false;
                dtpHastaFechaEntrega_facturarMes.Enabled = false;
            }
        }

        //________________________________________________________ESPECIFICIACION NO ABONO DE MERCANCÍA___________________________________________________________
        private void btnConfirmar_marcarNoAbonar_Click(object sender, EventArgs e)
        {
            if(tbMotivo_marcarNoAbonar.Text != "")
            {
                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                String query = "UPDATE lineas_rma SET noAbono = '" + tbMotivo_marcarNoAbonar.Text.ToUpper() + "' WHERE idLineas_rma = '" + idProducto + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUsuario + "', 'Marcada la mercancía con id: " + idProducto + " con el motivo: " + tbMotivo_marcarNoAbonar.Text.ToUpper() + " para no abonarla.', " +
                    "'" + DateTime.Now + "', 'Oficina')";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                dgv.SelectedRows[0].Cells["cmmf_consultarTest"].Style.BackColor = Color.Violet;
                dgv.SelectedRows[0].Cells["cmmf_consultarTest"].Style.SelectionBackColor = Color.Violet;

                MessageBox.Show("Mercancía marcada como NO ABONAR correctamente con el motivo: " + tbMotivo_marcarNoAbonar.Text.ToUpper(),
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                this.Close();

                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
            else
            {
                MessageBox.Show("No se ha especificado ningún motivo por el cual la mercancía seleccionada no se abona",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        //________________________________________________________AVISO RMA YA INSERTADO_____________________________________________________________________________
        private void btnInsertar_avisoImport_Click(object sender, EventArgs e)
        {
            lblRespuesta_insertarRMAs.Text = "1";
            this.Close();
        }

        private void btnSaltar_avisoImport_Click(object sender, EventArgs e)
        {
            lblRespuesta_insertarRMAs.Text = "2";
            this.Close();
        }

        private void btnCancelar_avisoImport_Click(object sender, EventArgs e)
        {
            lblRespuesta_insertarRMAs.Text = "3";
            this.Close();
        }

        //______________________________________________________________________AÑADIR DATOS PORTUGAL____________________________________________________________________

        private void btnConfirmar_datosPortugal_Click(object sender, EventArgs e)
        {
            String query = "";

            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            foreach (DataGridViewRow row in dgv.SelectedRows)
            {
                query = "UPDATE cabeceras_rma SET fechaMailSolicitando = '" + dtpEmailSolicitando_datosPortugal.Text + "', " +
                    "fechaMailSolucion = '" + dtpEmailSolucion_datosPortugal.Text + "' " +
                    "WHERE rma = '" + row.Cells["consultar_rma"].Value.ToString() + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();
            }

            MessageBox.Show("Datos de Porugal actualizados con éxito.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }


        //___________________________________________________________ESPECIFICAR MOVIMIENTO CH MANUAL___________________________________________________________________

        private int unidadesTratadas;

        private void btnConfirmar_movChManual_Click(object sender, EventArgs e)
        {
            String query = "", idPallet = "";
            int totalUnidadesCH = 0;
            Boolean showMessage = true;

            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            foreach (DataGridViewRow row in dgv.SelectedRows)
            {
                if(dgv.Name == "dgvLineasPallet")
                {
                    query = "UPDATE lineas_rma SET movChManual = '" + tbMovimiento_movCHManual.Text + "', " +
                        "fechaMovChManual = '" + dtpFechaMovimiento_movChManual.Text + "' " +
                        "WHERE idLineas_rma = '" + row.Cells["id_lineasPallet"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlCommand.ExecuteNonQuery();

                    row.Cells["movChManual_lineasPallet"].Value = tbMovimiento_movCHManual.Text;
                    row.Cells["fechaMovChManual_lineasPallet"].Value = dtpFechaMovimiento_movChManual.Text;
                }
                else
                {
                    totalUnidadesCH = int.Parse(row.Cells["unidadesChManual_cabecerasPallet"].Value.ToString());
                    unidadesTratadas = int.Parse(row.Cells["unidadesTratadas_cabecerasPallet"].Value.ToString());
                    idPallet = row.Cells["idPallet_cabecerasPallet"].Value.ToString();

                    if (cmbTipo.Text != "Todos" && cmbTipo.Text != "")
                    {
                        updateMovChMasivo(idPallet, cmbTipo.Text, cmbProcedencia.Text, cmbEstado.Text);
                    }
                    else
                    {
                        updateMovChMasivo(idPallet, "Test", cmbProcedencia.Text, cmbEstado.Text);
                        updateMovChMasivo(idPallet, "Market Place", cmbProcedencia.Text, cmbEstado.Text);
                        updateMovChMasivo(idPallet, "Parcel", cmbProcedencia.Text, cmbEstado.Text);
                        updateMovChMasivo(idPallet, "Acer", cmbProcedencia.Text, cmbEstado.Text);
                        updateMovChMasivo(idPallet, "Roturas", cmbProcedencia.Text, cmbEstado.Text);
                    }

                    row.Cells["unidadesTratadas_cabecerasPallet"].Value = unidadesTratadas;

                    if(unidadesTratadas == totalUnidadesCH)
                    {
                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(174, 255, 174);
                            cell.Style.SelectionBackColor = Color.FromArgb(136, 255, 136);
                            cell.Style.SelectionForeColor = Color.Black;
                        }
                    }
                    else if(unidadesTratadas > 0)
                    {
                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 240, 134);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 236, 102);
                            cell.Style.SelectionForeColor = Color.Black;
                        }
                    }
                    else
                    {
                        showMessage = false;
                        MessageBox.Show("No se ha encontrado ningún artículo al cual asignarle el movimiento de CH.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }

            if (showMessage)
            {
                MessageBox.Show("Movimiento de CH Manual asignado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }

            this.Close();
        }

        private void updateMovChMasivo(String idPallet, String tipo, String procedencia, String estado)
        {
            String query = "", whereQuery = "";

            if(estado == "Pendientes")
            {
                whereQuery = " AND lineas_rma.movChManual = ''";
            }
            else if(estado == "Tratado")
            {
                whereQuery = " AND lineas_rma.movChManual != ''";
            }

            switch (tipo)
            {
                case "Test":
                case "Market Place":

                    String likeOrNot = "LIKE", queryWhereProcedencia = "", queryInnerProcedencia = "";
                    int idProcedencia = 0;

                    if(tipo == "Test")
                    {
                        likeOrNot = "NOT LIKE";

                        if(procedencia == "España")
                        {
                            idProcedencia = 1;
                        }
                        else if(procedencia == "Portugal")
                        {
                            idProcedencia = 2;
                        }

                        if(idProcedencia != 0)
                        {
                            queryWhereProcedencia = " AND cabecera_camion.idTransporte = '" + idProcedencia + "'";
                            queryInnerProcedencia = " INNER JOIN linea_camion ON lineas_rma.rma = linea_camion.rma INNER JOIN cabecera_camion ON linea_camion.idCamion = cabecera_camion.idCamion";
                        }
                    }

                    query = "UPDATE lineas_rma INNER JOIN linea_test_productos ON lineas_rma.idLineas_rma = linea_test_productos.idTest_linea " +
                        "INNER JOIN cabeceras_rma ON linea_test_productos.rma = cabeceras_rma.rma " + queryInnerProcedencia + " " +
                        "SET lineas_rma.movChManual = '" + tbMovimiento_movCHManual.Text + "', lineas_rma.fechaMovChManual = '" + dtpFechaMovimiento_movChManual.Text + "' " +
                        "WHERE linea_test_productos.idPallet = '" + idPallet + "' AND (linea_test_productos.codigoIris = '' OR linea_test_productos.codigoIris = 'No') " +
                        "AND lineas_rma.rma " + likeOrNot + " 'MKPAM%' AND moPed != '82J' AND moPed != '840' AND moPed != '82K' AND moPed != '82I'" + queryWhereProcedencia + whereQuery;
                    break;
                case "Parcel":
                    query = "UPDATE lineas_rma INNER JOIN mercancia_parcel ON lineas_rma.idLineas_rma = mercancia_parcel.idProducto " +
                        "SET lineas_rma.movChManual = '" + tbMovimiento_movCHManual.Text + "', lineas_rma.fechaMovChManual = '" + dtpFechaMovimiento_movChManual.Text + "' " +
                        "WHERE mercancia_parcel.idPallet = '" + idPallet + "'" + whereQuery;
                    break;
                case "Acer":
                    query = "UPDATE lineas_rma INNER JOIN lineas_acer ON lineas_rma.idLineas_rma = lineas_acer.idLineasAcer " +
                         "SET lineas_rma.movChManual = '" + tbMovimiento_movCHManual.Text + "', lineas_rma.fechaMovChManual = '" + dtpFechaMovimiento_movChManual.Text + "' " +
                         "WHERE lineas_acer.palletDestino = '" + idPallet + "'" + whereQuery;
                    break;
                case "Roturas":
                    query = "UPDATE lineas_rma INNER JOIN lineas_roturas ON lineas_rma.idLineas_rma = lineas_roturas.idLineasRoturas " +
                         "SET lineas_rma.movChManual = '" + tbMovimiento_movCHManual.Text + "', lineas_rma.fechaMovChManual = '" + dtpFechaMovimiento_movChManual.Text + "' " +
                         "WHERE lineas_roturas.palletDestino = '" + idPallet + "'" + whereQuery;
                    break;
            }

            if (query != "")
            {
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                unidadesTratadas += mySqlCommand.ExecuteNonQuery();
            }
        }

        //________________________________________________________________________________VALIDAR BULTOS INTRODUCIDOS POR ALMACÉN_______________________________________________________________

        private void btnConfirmar_revisarBultos_Click(object sender, EventArgs e)
        {
            confirmaBultos();
        }

        private void btnCancelar_revisarBultos_Click(object sender, EventArgs e)
        {
            lblRespuesta_insertarRMAs.Text = "0";
            this.Close();
        }

        private void confirmaBultos()
        {
            String query = "";

            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            if (tbBultos_revisarBultos.Text != bultos)
            {
                if (datosEntrega.Contains(" "))
                {
                    if (datosEntrega.Split(' ')[2] == "1")
                    {
                        if (datosEntrega.Contains(" "))
                        {
                            query = "UPDATE pallet_lote SET numero_pallet = '" + tbBultos_revisarBultos.Text.Split(' ')[0] + "', " +
                                "bultos = '" + tbBultos_revisarBultos.Text.Replace((tbBultos_revisarBultos.Text.Split(' ')[0] + " "), "") + "' WHERE rma = '" + rma + "'";
                        }
                        else
                        {
                            query = "UPDATE pallet_lote SET bultos = '" + tbBultos_revisarBultos.Text + "' " +
                                "WHERE rma = '" + rma + "'";
                        }

                    }
                    else
                    {
                        query = "UPDATE entradas SET informacion = '" + tbBultos_revisarBultos.Text + "' WHERE rma = '" + rma + "' AND numEntrada = '" + datosEntrega.Split(' ')[2] + "'";
                    }
                }

                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUsuario + "', 'Cambiados la especificación de los bultos para el RMA: " + rma + ", con datos de entrada: " + datosEntrega + " " +
                    "por los siguientes: " + tbBultos_revisarBultos.Text + "', '" + DateTime.Now + "', 'Test')";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                lblRespuesta_insertarRMAs.Text = "1";


            }
            else
            {
                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUsuario + "', 'Confirmados como correctos los bultos para el RMA: " + rma + ", con datos de entrada: " + datosEntrega + "', '" + DateTime.Now + "', 'Test')";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlCommand.ExecuteNonQuery();

                lblRespuesta_insertarRMAs.Text = "1";
            }

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }

            this.Close();
        }

        private void tbBultos_revisarBultos_KeyDown(object sender, KeyEventArgs e)
        {
            if ((int)e.KeyCode == (int)Keys.Enter)
            {
                confirmaBultos();
            }
        }

        //____________________________________________________________________ASIGNAR ACER/ATTENTO/WORTEN o ROTURAS A UN CAMIÓN____________________________________________________________________
        private void btnConfirmar_acerCamion_Click(object sender, EventArgs e)
        {
            try
            {
                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                String query = "SELECT idCamion, fechaEntrega FROM cabecera_camion WHERE NCamion = '" + tbNumCamion_acerCamion.Text + "' " +
                    "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbTransporte_acerCamion.Text + "') " +
                    "AND fechaEntrega LIKE '%" + DateTime.Now.ToString("yyyy") + "%'";
                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (!mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Close();

                    MessageBox.Show("Has introducido un número de camión no asociado a ningún camión.",
                                       "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    mySqlDataReader.Read();
                    int idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                    String fechaEntrega = "";

                    try
                    {
                        fechaEntrega = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                        fechaEntrega = fechaEntrega.Split('/')[2] + "-" + fechaEntrega.Split('/')[1] + "-" + fechaEntrega.Split('/')[0];
                    }
                    catch (Exception) { }

                    mySqlDataReader.Close();

                    if (origen == "Roturas")
                    {
                        asignarCamionRoturas(idCamion, fechaEntrega);
                    }
                    else
                    {
                        asignarCamionAcer(idCamion, fechaEntrega);
                    }
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al asignar " + origen + " al camión especificado. Contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }

        private void asignarCamionAcer(int idCamion, String fechaEntrega)
        {
            String query = "UPDATE cabeceras_acer SET fechaEntrega = '" + fechaEntrega + "', idCamion = '" + idCamion + "' " +
                "WHERE rma = '" + dgv.SelectedRows[0].Cells["rma_consultarAcer"].Value.ToString() + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlCommand.ExecuteNonQuery();

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                "('" + idUsuario + "', 'Añadido el Acer/Attento/Worten: " + dgv.SelectedRows[0].Cells["rma_consultarAcer"].Value.ToString() + " " +
                "al camión: " + tbNumCamion_acerCamion.Text + ". " + cmbTransporte_acerCamion.Text + "', '" + DateTime.Now + "', 'Oficina')";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlCommand.ExecuteNonQuery();

            dgv.SelectedRows[0].Cells["fechaEntrega_consultarAcer"].Value = fechaEntrega.Split('-')[2] + "/" + fechaEntrega.Split('-')[1] + "/" + fechaEntrega.Split('-')[0];

            MessageBox.Show("Acer/Attento/Worten añadido al camión correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            this.Close();
        }

        private void asignarCamionRoturas(int idCamion, String fechaEntrega)
        {
            String query = "UPDATE cabeceras_roturas SET fechaEntrada = '" + fechaEntrega + "', idCamion = '" + idCamion + "' " +
                "WHERE rma = '" + dgv.SelectedRows[0].Cells["rma_cabecerasRoturas"].Value.ToString() + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlCommand.ExecuteNonQuery();

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                "('" + idUsuario + "', 'Añadida la Roturas: " + dgv.SelectedRows[0].Cells["rma_cabecerasRoturas"].Value.ToString() + " " +
                "al camión: " + tbNumCamion_acerCamion.Text + ". " + cmbTransporte_acerCamion.Text + "', '" + DateTime.Now + "', 'Oficina')";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlCommand.ExecuteNonQuery();

            dgv.SelectedRows[0].Cells["fechaEntrada_cabecerasRoturas"].Value = fechaEntrega.Split('-')[2] + "/" + fechaEntrega.Split('-')[1] + "/" + fechaEntrega.Split('-')[0];

            MessageBox.Show("Roturas añadida al camión correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            this.Close();
        }

        //__________________________________________________________FILTROS INFORME INVENTARIO___________________________________________________________________________________

        private void btnConfirmar_filtroInventario_Click(object sender, EventArgs e)
        {
            label.Text = dtpFecha_filtroInventario.Text;

            this.Close();
        }

        //_________________________________________________________________ DATOS SALIDA PALLET ____________________________________________________________________________

        private void cargaInfoPallet(String idPallet)
        {
            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String query = "SELECT idCamionSalida, agenciaRecogida, fechaSalida FROM pallets WHERE idPallet = '" + idPallet + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                int idCamionSalida = int.Parse(mySqlDataReader["idCamionSalida"].ToString());

                if(mySqlDataReader["fechaSalida"].ToString() == "")
                {
                    mySqlDataReader.Close();

                    query = "SELECT nombreCamion, fechaSalida FROM cabecera_camion WHERE idCamion = '" + idCamionSalida + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        tbAgenciaCamion_datosPallet.Text = mySqlDataReader["nombreCamion"].ToString();

                        try
                        {
                            dtpFechaSalida_datosPallet.Value = DateTime.Parse(mySqlDataReader["fechaSalida"].ToString());
                        }
                        catch (Exception) { }

                        btnConfirmar_datosPallet.Visible = false;
                        tbAgenciaCamion_datosPallet.Enabled = false;
                        dtpFechaSalida_datosPallet.Enabled = false;
                    }
                    mySqlDataReader.Close();
                }
                else
                {
                    tbAgenciaCamion_datosPallet.Text = mySqlDataReader["agenciaRecogida"].ToString();

                    try
                    {
                        dtpFechaSalida_datosPallet.Value = DateTime.Parse(mySqlDataReader["fechaSalida"].ToString());
                    }
                    catch (Exception) { }

                    mySqlDataReader.Close();
                }
            }

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }

        private void btnConfirmar_datosPallet_Click(object sender, EventArgs e)
        {
            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            String query = "UPDATE pallets SET agenciaRecogida = '" + tbAgenciaCamion_datosPallet.Text + "', fechaSalida = '" + dtpFechaSalida_datosPallet.Text + "' " +
                "WHERE idPallet = '" + dgv.Rows[ePrincipal.RowIndex].Cells["id_consultarPallet"].Value.ToString() + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlCommand.ExecuteNonQuery();

            dgv.Rows[ePrincipal.RowIndex].Cells["camionSalida_consultarPallet"].Value = tbAgenciaCamion_datosPallet.Text;
            dgv.Rows[ePrincipal.RowIndex].Cells["fechaSalida_consultarPallet"].Value = dtpFechaSalida_datosPallet.Text;

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }

            this.Close();
        }

        //_________________________________________________________________INFORME PRODUCCIÓN_____________________________________________________________________

        private void cargarusuarios()
        {
            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

            cmbUsuarios_informeProduccion.Items.Add("Todos");

            String query = "SELECT idUser, username FROM usuarios"; //Mi usuario de pruebas
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbUsuarios_informeProduccion.Items.Add(mySqlDataReader["idUser"].ToString() + ". " + mySqlDataReader["username"].ToString());
                }
            }

            if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
        }

        private void btnConfirmar_informeProduccion_Click(object sender, EventArgs e)
        {
            GeneraExcel generaExcel = new GeneraExcel();

            String idUser = "", user = "";

            try
            {
                idUser = cmbUsuarios_informeProduccion.Text.Split('.')[0];
                user = cmbUsuarios_informeProduccion.Text.Split('.')[1].Substring(1);

                generaExcel.generaExcelProduccion(dtpFecha_informeProduccion.Value.ToString("dd/MM/yyyy"), dtpFecha_informeProduccion.Value.ToString("yyyy-MM-dd"), this, idUser, user);
            }
            catch (IndexOutOfRangeException)
            {
                idUser = "-1";
                user = "Todos";

                generaExcel.generaExcelProduccion(dtpFecha_informeProduccion.Value.ToString("dd/MM/yyyy"), dtpFecha_informeProduccion.Value.ToString("yyyy-MM-dd"), this, idUser, user);
            }
        }
    }
}
