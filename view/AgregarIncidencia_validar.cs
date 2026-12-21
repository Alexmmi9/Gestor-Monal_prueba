using Gestor_Monal.controller;
using Gestor_Monal.view;
using MySql.Data.MySqlClient;
using System;
using System.Drawing;
using System.Windows.Forms;

namespace Gestor_Monal_prueba.view
{
    public partial class AgregarIncidencia_validar : Form
    {
        //Variables de conexion.
        private MySqlConnection mySqlConection = null, mySqlConection2 = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand, mySqlCommand2;
        private MySqlDataReader mySqlDataReader;
        private int nCamion;
        private int idUsuario;
        private String query;
        ComboBox cmbNumCamion_validar;
        DataGridView dgv_validar;
        Label lbl_fecha_llegada, lbl_empresa_transporte;

        //Método que se encarga de recoger los parámetros necesarios de la interfaz principal y lanza el método de cargar aek DataGridView
        public AgregarIncidencia_validar(int nCamion, ComboBox cmbNumCamion_validar, DataGridView dgv_validar, Label lbl_fecha_llegada, Label lbl_empresa_transporte, int idUsuario, Label lblRespuesta_insertarRMAs)
        {
            this.nCamion = nCamion;
            this.idUsuario = idUsuario;
            this.cmbNumCamion_validar = cmbNumCamion_validar;
            this.dgv_validar = dgv_validar;
            this.lbl_fecha_llegada = lbl_fecha_llegada;
            this.lbl_empresa_transporte = lbl_empresa_transporte;
            this.lblRespuesta_insertarRMAs = lblRespuesta_insertarRMAs;

            InitializeComponent();

            pnlIncidencia_incidenciaValidar.Visible = true;
            pnlParcel_incidenciaValidar.Visible = false;
            pnlFiltrosSEB.Visible = false;
            pnlFiltrosCampana.Visible = false;
            pnlFiltrosParcel.Visible = false;

            if (nCamion == 0)
            {
                cargaTransporte();
                tbNumCamion_incidenciaValidar.Visible = true;
                cmbTransporte_incidenciaValidar.Visible = true;
            }
            else
            {
                tbNumCamion_incidenciaValidar.Visible = false;
                cmbTransporte_incidenciaValidar.Visible = false;
            }

            rellenarDGV("", dgv_incidencia_validar);

            this.Text = "Agregar incidencia validar";
        }

        private Label lblRespuesta_insertarRMAs;
        public AgregarIncidencia_validar(DataGridView dgv_validar, Label lblRespuesta_insertarRMAs, int idUsuario)
        {
            InitializeComponent();

            this.dgv_validar = dgv_validar;
            this.nCamion = -1;
            this.lblRespuesta_insertarRMAs = lblRespuesta_insertarRMAs;
            this.idUsuario = idUsuario;

            pnlIncidencia_incidenciaValidar.Visible = false;
            pnlParcel_incidenciaValidar.Visible = true;
            pnlFiltrosSEB.Visible = false;
            pnlFiltrosCampana.Visible = false;
            pnlFiltrosParcel.Visible = false;

            rellenarDGV("", dgvAgencia);

            this.Text = "Agencia";
        }

        private int idInforme;
        public AgregarIncidencia_validar(int idInforme)
        {
            InitializeComponent();

            this.idInforme = idInforme;

            pnlIncidencia_incidenciaValidar.Visible = false;
            pnlParcel_incidenciaValidar.Visible = false;
            pnlFiltrosSEB.Visible = true;
            pnlFiltrosParcel.Visible = false;

            if (idInforme == 6)
            {
                pnlFiltrosSEB.Visible = false;
                pnlFiltrosCampana.Visible = true;
            }
            else if(idInforme == 5 || idInforme == 8)
            {
                cbFechaAbono_filtrosSEB.Visible = false;
                lblIncioFechaAbono_filtros.Visible = false;
                lblFinFechaAbono_filtros.Visible = false;
                dtpInicio_filtrosSEB.Visible = false;
                dtpFin_filtrosSEB.Visible = false;

                cbFechaAbono_filtrosSEB.Checked = false;
                cbFechaEntrada_filtrosSEB.Checked = true;
            }
            else
            {
                cbFechaAbono_filtrosSEB.Visible = true;
                lblIncioFechaAbono_filtros.Visible = true;
                lblFinFechaAbono_filtros.Visible = true;
                dtpInicio_filtrosSEB.Visible = true;
                dtpFin_filtrosSEB.Visible = true;

                cbFechaAbono_filtrosSEB.Checked = true;
                cbFechaEntrada_filtrosSEB.Checked = false;
            }

            this.Text = "Especificación de filtros";
        }


        public AgregarIncidencia_validar()
        {
            InitializeComponent();

            pnlIncidencia_incidenciaValidar.Visible = false;
            pnlParcel_incidenciaValidar.Visible = false;
            pnlFiltrosSEB.Visible = false;
            pnlFiltrosCampana.Visible = false;
            pnlFiltrosParcel.Visible = true;

            this.Text = "Agencia";
        }


        private void cargaTransporte()
        {
            cmbTransporte_incidenciaValidar.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            query = "SELECT nombreEmpresa FROM transporte";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbTransporte_incidenciaValidar.Items.Add(mySqlDataReader["nombreEmpresa"].ToString());
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        //Método que rellena el DataGridView de la pestaña de incidencias en validar con todos los RMAs pendientes por llegar.
        private void rellenarDGV(String whereQuery, DataGridView dgv)
        {
            dgv.Rows.Clear();

            if(nCamion != 0 || whereQuery != "")
            {
                try
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    query = "SELECT nDevolucion, rma, clientes.nombre, udTotalesAlbaran " +
                                    "FROM cabeceras_rma " +
                                    "INNER JOIN clientes " +
                                    "ON cabeceras_rma.idCliente = clientes.idCliente " +
                                    "WHERE rma != '' " + whereQuery + " " +
                                    "LIMIT 200";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        int index = 0;
                        while (mySqlDataReader.Read())
                        {
                            String nDevolucion = mySqlDataReader["nDevolucion"].ToString();
                            String rma = mySqlDataReader["rma"].ToString();
                            String nombre = mySqlDataReader["nombre"].ToString();
                            String udTotalesAlbaran = mySqlDataReader["udTotalesAlbaran"].ToString();

                            //Se crean las lineas dinamicamente.
                            index = dgv.Rows.Add();

                            if(dgv.Name == "dgv_incidencia_validar")
                            {
                                dgv.Rows[index].Cells["numPedido_incidenciaValidar"].Value = nDevolucion;
                                dgv.Rows[index].Cells["rma_incidenciaValidar"].Value = rma;
                                dgv.Rows[index].Cells["cliente_incidenciaValidar"].Value = nombre;
                                dgv.Rows[index].Cells["udTotalesAlbaran_incidenciaValidar"].Value = udTotalesAlbaran;
                            }
                            else
                            {
                                dgv.Rows[index].Cells["identificador_agencia"].Value = rma;
                                dgv.Rows[index].Cells["numDevolucion_agencia"].Value = nDevolucion;
                                dgv.Rows[index].Cells["cliente_agencia"].Value = nombre;
                                dgv.Rows[index].Cells["udTotales_agencia"].Value = udTotalesAlbaran;

                                nCamion = 0;
                            }

                            
                        }
                    }
                    mySqlDataReader.Close();
                }
                catch (Exception)
                {
                    MessageBox.Show("Ha ocurrido un error al consultar los RMA. Por favor, contacte con FTP Computers",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                }
            }

            int numeroTotal = dgv.Rows.Count;

            dgv.Rows[numeroTotal - 1].Cells[0].ReadOnly = false;
            dgv.Rows[numeroTotal - 1].Cells[1].ReadOnly = false;
            dgv.Rows[numeroTotal - 1].Cells[2].ReadOnly = false;
            dgv.Rows[numeroTotal - 1].Cells[3].ReadOnly = false;
        }

        private void btnBuscar_incidenciaValidar_Click(object sender, EventArgs e)
        {
            rellenarDGV("AND rma LIKE '%" + tbRMA_incidenciaValidar.Text + "%'", dgv_incidencia_validar);
        }

        private void btnBuscarNDevolucion_incidenciaValidar_Click(object sender, EventArgs e)
        {
            rellenarDGV("AND nDevolucion LIKE '%" + tbNDevolucion_incidenciaValidar.Text + "%'", dgv_incidencia_validar);
        }

        //Metodo que al hacer un doble click sobre un pedido se le asigne al camion que se estaba validando y cierra el panel de incidencia.
        private void dgv_incidencia_validar_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int error = 0, hojaBlanca = 0;
                String fechaEntregaCamion = "";

                if (e.ColumnIndex == dgv_incidencia_validar.Columns["cliente_incidenciaValidar"].Index)
                {
                    SearchRMA searchRMA = new SearchRMA(dgv_incidencia_validar, e);
                    searchRMA.Show();

                    error = -1;
                }
                else
                {
                    String rma = "", query = "";

                    DialogResult confirm = DialogResult.No;

                    //Comprobamos si ha seleccionado una fila con RMA
                    try
                    {
                        rma = dgv_incidencia_validar.Rows[e.RowIndex].Cells["rma_incidenciaValidar"].Value.ToString();
                    }
                    catch (NullReferenceException)
                    {
                        //En el caso de que no haya rma en la fila se salta el proceso y va al final del método
                        error = 1; goto fin_agregarIncidencia;
                    }

                    try
                    {
                        String cliente = dgv_incidencia_validar.Rows[e.RowIndex].Cells["cliente_incidenciaValidar"].Value.ToString();
                        if (cliente.ToUpper().Contains("AMAZON") || cliente.ToUpper().Contains("PC COMPONENTES"))
                        {
                            error = 5; goto fin_agregarIncidencia;
                        }
                    }
                    catch (NullReferenceException) { }

                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                    if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                    if (tbNumCamion_incidenciaValidar.Text != "" && cmbTransporte_incidenciaValidar.Text != "")
                    {
                        query = "SELECT idCamion, fechaEntrega FROM cabecera_camion WHERE NCamion = '" + tbNumCamion_incidenciaValidar.Text + "' AND " +
                            "idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbTransporte_incidenciaValidar.Text + "') AND " +
                            "fechaEntrega LIKE '%" + DateTime.Now.ToString("yyyy") + "%'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            nCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                            fechaEntregaCamion = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                            mySqlDataReader.Close();

                            confirm = MessageBox.Show("¿Estás seguro de que deseas añadir el RMA: " + rma + " " +
                                "al camión " + tbNumCamion_incidenciaValidar.Text + " - " +
                                 cmbTransporte_incidenciaValidar.Text + "?",
                                   "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                            if (confirm != DialogResult.Yes)
                            {
                                error = -1; goto fin_agregarIncidencia;
                            }
                        }
                        else
                        {
                            query = "SELECT idCamion, fechaEntrega FROM cabecera_camion WHERE NCamion = '" + tbNumCamion_incidenciaValidar.Text + "' AND " +
                            "idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbTransporte_incidenciaValidar.Text + "') AND " +
                            "fechaEntrega LIKE '%" + DateTime.Now.AddYears(-1).ToString("yyyy") + "%'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                nCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                                fechaEntregaCamion = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                                mySqlDataReader.Close();

                                confirm = MessageBox.Show("¿Estás seguro de que deseas añadir el RMA: " + rma + " " +
                                    "al camión " + tbNumCamion_incidenciaValidar.Text + " - " +
                                     cmbTransporte_incidenciaValidar.Text + "?",
                                       "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                                if (confirm != DialogResult.Yes)
                                {
                                    error = -1; goto fin_agregarIncidencia;
                                }
                            }
                            else
                            {
                                mySqlDataReader.Close();
                                error = 3; goto fin_agregarIncidencia;
                            }
                        }
                    }
                    else if(cmbNumCamion_validar.Text != "")
                    {
                        query = "SELECT idCamion, fechaEntrega FROM cabecera_camion WHERE NCamion = '" + cmbNumCamion_validar.Text.Split('-')[1] + "' AND " +
                            "idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbNumCamion_validar.Text.Split('-')[0] + "') AND " +
                            "fechaEntrega LIKE '%" + DateTime.Now.ToString("yyyy") + "%'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            nCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                            fechaEntregaCamion = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                            mySqlDataReader.Close();

                            confirm = MessageBox.Show("¿Estás seguro de que deseas añadir el RMA: " + rma + " " +
                                "al camión " + cmbNumCamion_validar.Text + "?",
                                   "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                            if (confirm != DialogResult.Yes)
                            {
                                error = -1; goto fin_agregarIncidencia;
                            }
                        }
                        else
                        {
                            query = "SELECT idCamion, fechaEntrega FROM cabecera_camion WHERE NCamion = '" + cmbNumCamion_validar.Text.Split('-')[1] + "' AND " +
                                "idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbNumCamion_validar.Text.Split('-')[0] + "') AND " +
                                "fechaEntrega LIKE '%" + DateTime.Now.AddYears(-1).ToString("yyyy") + "%'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                nCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                                fechaEntregaCamion = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                                mySqlDataReader.Close();

                                confirm = MessageBox.Show("¿Estás seguro de que deseas añadir el RMA: " + rma + " " +
                                    "al camión " + cmbNumCamion_validar.Text + "?",
                                       "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                                if (confirm != DialogResult.Yes)
                                {
                                    error = -1; goto fin_agregarIncidencia;
                                }
                            }
                            else
                            {
                                mySqlDataReader.Close();
                                error = 3; goto fin_agregarIncidencia;
                            }
                        }
                    }
                    else if (tbNumCamion_incidenciaValidar.Text == "" && cmbTransporte_incidenciaValidar.Text == "") { }
                    else
                    {
                        error = 2; goto fin_agregarIncidencia;
                    }

                    //Comprobamos si el numPedido existe en la BBDD, lo que significa que estaba pendiente de llegar pero no establecido que llegaría hoy
                    query = "SELECT rma, estado, udTotalesPedido, udTotalesAlbaran, numEntradas FROM cabeceras_rma WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        String rmaSql = mySqlDataReader["rma"].ToString();
                        String estado = mySqlDataReader["estado"].ToString();
                        int numEntradas = int.Parse(mySqlDataReader["numEntradas"].ToString());

                        DialogResult confirma = DialogResult.No;

                        if (numEntradas != 0)
                        {
                            String vez = " veces";
                            if (numEntradas == 1)
                            {
                                vez = " vez";
                            }

                            confirma = MessageBox.Show("Este RMA ya ha sido validado " + numEntradas + vez + ". ¿Deseas marcar una nueva entrada?",
                                   "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                        }
                        else if (estado == "En camino")
                        {
                            confirma = MessageBox.Show("El RMA " + rma + " ya está asignado a la hoja de ruta de un camión. ¿Deseas asignarlo por segunda vez?",
                                   "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                        }
                        else
                        {
                            confirma = DialogResult.Yes;
                        }

                        if (confirma == DialogResult.Yes)
                        {
                            //Si no tiene seleccionado ningún camión significa que llega por agencia
                            if (nCamion == 0)
                            {
                                int udTotalesPedido = int.Parse(mySqlDataReader["udTotalesPedido"].ToString());
                                int udTotalesAlbaran = int.Parse(mySqlDataReader["udTotalesAlbaran"].ToString());

                                int udIntroducidas = 0;

                                try
                                {
                                    udIntroducidas = int.Parse(dgv_incidencia_validar.Rows[e.RowIndex].Cells["udTotalesAlbaran_incidenciaValidar"].Value.ToString());
                                }
                                catch (NullReferenceException) { }

                                udTotalesPedido += udIntroducidas;
                                udTotalesAlbaran += udIntroducidas;

                                DialogResult confirmar = MessageBox.Show("Vas a validar la mercancía con identificador: " +
                                rma + " y fecha de entrada el día de hoy, " + DateTime.Today.ToString("yyyy-MM-dd") + "." + "\n¿Deseas validarlo con esta fecha?", 
                                "Confirmar", MessageBoxButtons.YesNoCancel);

                                if (confirmar == DialogResult.Yes)
                                {
                                    if(numEntradas != 0)
                                    {
                                        query = "INSERT INTO entradas (rma, numEntrada, fecha, numCamion, informacion) " +
                                        "VALUES('" + rma + "', '" + (numEntradas + 1) + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '', '')";
                                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                        mySqlCommand2.ExecuteNonQuery();

                                        query = "UPDATE cabeceras_rma SET udTotalesPedido = '" + udTotalesPedido + "', " +
                                            "udTotalesAlbaran = '" + udTotalesAlbaran + "', numEntradas = '" + (numEntradas + 1) + "' WHERE rma = '" + rmaSql + "'";
                                    }
                                    else
                                    {
                                        query = "UPDATE cabeceras_rma SET udTotalesPedido = '" + udTotalesPedido + "', " +
                                            "udTotalesAlbaran = '" + udTotalesAlbaran + "', fechaEntrega = '" + DateTime.Today.ToString("yyyy-MM-dd") + "', numEntradas = '" + (numEntradas + 1) + "' WHERE rma = '" + rmaSql + "'";
                                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                        mySqlCommand2.ExecuteNonQuery();
                                    }
                                }
                                else if (confirmar == DialogResult.No)
                                {
                                    EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(rma, this, 2, numEntradas, lblRespuesta_insertarRMAs);
                                    especificacionFamilia.ShowDialog();

                                    if(lblRespuesta_insertarRMAs.Text == "CANCELADO")
                                    {
                                        error = -1; goto fin_agregarIncidencia;
                                    }
                                }
                                else
                                {
                                    error = -1; goto fin_agregarIncidencia;
                                }

                                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                    "VALUES ('" + idUsuario + "', 'Asignado el RMA: " + rmaSql + ", como que llega por Agencia.', '" + DateTime.Now + "', 'Almacen')";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand2.ExecuteNonQuery();
                            }
                            else
                            {
                                if (confirm == DialogResult.Yes)
                                {
                                    cmbNumCamion_validar.DropDownStyle = ComboBoxStyle.DropDown;

                                    if(cmbTransporte_incidenciaValidar.Text != "")
                                    {
                                        cmbNumCamion_validar.Text = cmbTransporte_incidenciaValidar.Text + "-" + tbNumCamion_incidenciaValidar.Text;
                                    }
                                    
                                    cmbNumCamion_validar.Enabled = false;
                                }

                                try
                                {
                                    fechaEntregaCamion = fechaEntregaCamion.Split('/')[2] + "-" + fechaEntregaCamion.Split('/')[1] + "-" + fechaEntregaCamion.Split('/')[0];
                                }
                                catch (Exception) { }

                                if (numEntradas == 0)
                                {
                                    query = "UPDATE cabeceras_rma SET estado = 'En camino', fechaEntrega = '" + fechaEntregaCamion + "', numEntradas = '" + (numEntradas + 1) + "' WHERE rma = '" + rmaSql + "'";
                                }
                                else
                                {
                                    query = "INSERT INTO entradas (rma, numEntrada, fecha, numCamion, informacion) " +
                                        "VALUES('" + rma + "', '" + (numEntradas + 1) + "', '" + fechaEntregaCamion + "', '', '')";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);

                                    mySqlCommand2.ExecuteNonQuery();
                                    query = "UPDATE cabeceras_rma SET estado = 'En camino', numEntradas = '" + (numEntradas + 1) + "' WHERE rma = '" + rmaSql + "'";
                                }
                                
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand2.ExecuteNonQuery();

                                query = "INSERT INTO `linea_camion` (idCamion, rma, numBultos, numEntrada) " +
                                    "VALUES ('" + nCamion + "', '" + rmaSql + "', '1', '" + (numEntradas + 1) + "')";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand2.ExecuteNonQuery();
                                
                                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                    "VALUES ('" + idUsuario + "', 'Asignado el RMA: " + rmaSql + " al camión: " + cmbNumCamion_validar.Text + " ";

                                if (tbNumCamion_incidenciaValidar.Text != "" && cmbTransporte_incidenciaValidar.Text != "")
                                {
                                    query += "añadiendo el RMA a posteriori.', '" + DateTime.Now + "', 'Almacen')";
                                }
                                else
                                {
                                    query += " como incidencia.', '" + DateTime.Now + "', 'Almacen')";
                                }
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand2.ExecuteNonQuery();
                            }
                        }
                        else
                        {
                            error = -1;
                        }
                    }
                    //En caso contrario significa que es un RMA que no estaba pendiente de llegar
                    else
                    {
                        String nDevolucion = "0", rmaSql = "", cliente = "0";
                        hojaBlanca = 0;
                        int udTotales = 0;

                        //Especificamos que la fecha sea esta para que luego al consultar estos registros no falle por null
                        for (int i = 0; i < 4; i++)
                        {
                            try
                            {
                                switch (dgv_incidencia_validar.Columns[i].Name)
                                {
                                    case "numPedido_incidenciaValidar":
                                        nDevolucion = dgv_incidencia_validar.Rows[e.RowIndex].Cells["numPedido_incidenciaValidar"].Value.ToString();
                                        break;
                                    case "rma_incidenciaValidar":
                                        rmaSql += dgv_incidencia_validar.Rows[e.RowIndex].Cells["rma_incidenciaValidar"].Value.ToString();
                                        rmaSql = "HB-" + rmaSql;
                                        hojaBlanca = 1;
                                        break;
                                    case "cliente_incidenciaValidar":
                                        cliente = dgv_incidencia_validar.Rows[e.RowIndex].Cells["cliente_incidenciaValidar"].Value.ToString();
                                        break;
                                    case "udTotalesAlbaran_incidenciaValidar":
                                        udTotales = int.Parse(dgv_incidencia_validar.Rows[e.RowIndex].Cells["udTotalesAlbaran_incidenciaValidar"].Value.ToString());
                                        break;
                                }
                            }
                            //Controlamos con el try catch simplemente que no falle el programa cuando intenta comprobar que hay dentro de las celdas, por si no
                            //pueden introducir todos los datos
                            catch (NullReferenceException) { }
                        }

                        String fecha = DateTime.Now.ToString("yyyy-MM-dd");

                        if (nCamion == 0)
                        {
                            int idCliente = 0;

                            if (cliente != "")
                            {
                                query = "SELECT idCliente FROM clientes WHERE nombre = '" + cliente + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();
                                    idCliente = int.Parse(mySqlDataReader["idCliente"].ToString());
                                    mySqlDataReader.Close();
                                }
                                else
                                {
                                    mySqlDataReader.Close();

                                    confirm = MessageBox.Show("El cliente introducido no existe.\n\n¿Quieres crearlo?",
                                        "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                                    if(confirm == DialogResult.No)
                                    {
                                        error = 4; goto fin_agregarIncidencia;
                                    }

                                    query = "SELECT idCliente FROM clientes WHERE idCliente LIKE '91%' ORDER BY idCliente DESC LIMIT 1";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlDataReader = mySqlCommand2.ExecuteReader();

                                    if (mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Read();
                                        idCliente = int.Parse(mySqlDataReader["idCliente"].ToString());
                                        mySqlDataReader.Close();
                                    }

                                    idCliente++;

                                    query = "INSERT INTO clientes (idCliente, nombre, idClienteGenerico, nombreGenerico) " +
                                        "VALUES ('" + idCliente + "', '" + cliente + "', '" + idCliente + "', '" + cliente + "')";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();
                                }
                            }

                            DialogResult confirmar = MessageBox.Show("Vas a validar la mercancía con identificador: " +
                                rmaSql + " y fecha de entrada el día de hoy, " + DateTime.Today.ToString("yyyy-MM-dd") + "." + "\n¿Deseas validarlo con esta fecha?",
                                "Confirmar", MessageBoxButtons.YesNoCancel);

                            if (confirmar != DialogResult.Yes)
                            {
                                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(rmaSql, this, 2, 0, lblRespuesta_insertarRMAs);
                                especificacionFamilia.ShowDialog();

                                if (lblRespuesta_insertarRMAs.Text == "CANCELADO")
                                {
                                    error = -1; goto fin_agregarIncidencia;
                                }

                                query = "UPDATE cabeceras_rma SET idCliente = '" + idCliente + "' WHERE rma = '" + rmaSql + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand2.ExecuteNonQuery();
                            }
                            else
                            {
                                query = "INSERT INTO cabeceras_rma (`nDevolucion`, `rma`, `idCliente`, `estado`, `creadoEl`, `fechaEntrega`, `udTotalesAlbaran`, numEntradas) " +
                                    "VALUES ('" + nDevolucion + "', '" + rmaSql + "', '" + idCliente + "', 'En camino', '" + fecha + "', '" + fecha + "', '" + udTotales + "', '1')";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand2.ExecuteNonQuery();
                            }

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                        "VALUES ('" + idUsuario + "', 'Creado un nuevo RMA, y validado: " + rmaSql + ", por Agencia', '" + DateTime.Now + "', 'Almacen')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();
                        }
                        else
                        {
                            cmbNumCamion_validar.DropDownStyle = ComboBoxStyle.DropDown;
                            cmbNumCamion_validar.Enabled = false;

                            if (cmbNumCamion_validar.Text == "")
                            {
                                cmbNumCamion_validar.Text = cmbTransporte_incidenciaValidar.Text + "-" + tbNumCamion_incidenciaValidar.Text;
                            }

                            fechaEntregaCamion = fechaEntregaCamion.Split('/')[2] + "-" + fechaEntregaCamion.Split('/')[1] + "-" + fechaEntregaCamion.Split('/')[0];

                            query = "INSERT INTO cabeceras_rma (`nDevolucion`, `rma`, `idCliente`, `estado`, `estadoBulto`, `creadoEl`, `fechaEntrega`, `udTotalesAlbaran`, numEntradas) " +
                            "VALUES ('" + nDevolucion + "', '" + rmaSql + "', '" + cliente + "', 'En camino', 'Manual', '" + fecha + "', '" + fechaEntregaCamion + "', '" + udTotales + "', '1')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            query = "INSERT INTO `linea_camion`(`idCamion`, `rma`, `numBultos`, numEntrada) " +
                                "VALUES ('" + nCamion + "', '" + rmaSql + "', '1', '1')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                    "VALUES ('" + idUsuario + "', 'Creado un nuevo RMA y validado: " + rmaSql + " y asignado al camion: " + cmbNumCamion_validar.Text + "', '" + DateTime.Now + "', 'Almacen')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();
                        }
                    }

                    mySqlDataReader.Close();
                }
                

                fin_agregarIncidencia:
                switch (error)
                {
                    case 0:

                        String[] dataCells = new String[4];
                        int cont = 0;

                        //Guardamos el contenido de todas las celdas de la línea en un array, comprobando que si está vacía no
                        //salte la excepción NullReference.
                        foreach (DataGridViewCell cell in dgv_incidencia_validar.Rows[e.RowIndex].Cells)
                        {
                            try
                            {
                                dataCells[cont] = cell.Value.ToString();
                                cont++;
                            }
                            catch (NullReferenceException)
                            {
                                dataCells[cont] = "";
                                cont++;
                            }
                        }

                        int index = dgv_validar.Rows.Add();

                        dgv_validar.Rows[index].Cells["validar_numPedido"].Value = dataCells[1];

                        if(hojaBlanca == 1)
                        {
                            dgv_validar.Rows[index].Cells["validar_rma"].Value = "HB-" + dataCells[0];
                        }
                        else
                        {
                            dgv_validar.Rows[index].Cells["validar_rma"].Value = dataCells[0];
                        }
                        
                        dgv_validar.Rows[index].Cells["validar_nombre"].Value = dataCells[2];
                        dgv_validar.Rows[index].Cells["validar_udTotalesAlbaran"].Value = dataCells[3];

                        dgv_validar.Rows[index].Cells["validar_estado"].Style.BackColor = Color.FromArgb(255, 200, 230, 201);

                        this.Close();
                        break;

                    case 1:
                        MessageBox.Show("Debe introducir mínimo un número de pedido, si ya lo introducido cambie de celda y intentelo de nuevo.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("Si va a especificar el camión al cual añadir el RMA, rellene los dos campos.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 3:
                        MessageBox.Show("El camión introducido no existe, asegúrese de que lo ha escrito correctamente.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 4:
                        MessageBox.Show("El cliente introducido no existe, por favor, haga click en la celda de cliente para buscar un cliente correcto.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 5:
                        MessageBox.Show("Se está intentando validar un RMA de Amazon o PC Componentes en la opción de incidencia, por favor para realizar este proceso hazlo desde el botón de Agencia.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al insertar la incidencia. Por favor, contacte con FTP Computers.\n\nError: " + ex.Message,
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }

        private void btnConfirmar_filtrosSEB_Click(object sender, EventArgs e)
        {
            String whereQuery = "", whereQueryParcel = "", whereQueryAcer = "", whereQueryRoturas = "";
            String whereQueryRefCMMF = "", whereQueryRefCMMFParcel = "", whereQueryRefCMMFAcer = "", whereQueryRefCMMFRoturas = "";
            String innerQuery = "", innerQueryParcel = "", innerQueryAcer = "", innerQueryRoturas = "";
            String rangoFechas = "";
            String orderQuery = "";

            if(cbFechaAbono_filtrosSEB.Checked == true)
            {
                whereQuery += " AND (cabeceras_rma.fechaAbono >= '" + dtpInicio_filtrosSEB.Text + "' AND cabeceras_rma.fechaAbono <= '" + dtpFin_filtrosSEB.Text + "')";
                whereQueryParcel += " AND (cabecera_parcel.fechaAbono >= '" + dtpInicio_filtrosSEB.Text + "' AND cabecera_parcel.fechaAbono <= '" + dtpFin_filtrosSEB.Text + "')";
                whereQueryAcer += " AND (cabeceras_acer.fechaEntrega >= '" + dtpFechaEntradaInicio_filtrosSEB.Text + "' AND cabeceras_acer.fechaEntrega <= '" + dtpFechaEntradaFin_filtrosSEB.Text + "')";
                whereQueryRoturas += " AND (cabeceras_roturas.fechaEntrada >= '" + dtpFechaEntradaInicio_filtrosSEB.Text + "' AND cabeceras_roturas.fechaEntrada <= '" + dtpFechaEntradaFin_filtrosSEB.Text + "')";
                rangoFechas = "desde " + dtpInicio_filtrosSEB.Text + " al " + dtpFin_filtrosSEB.Text;
                orderQuery = " ORDER BY cabeceras_rma.fechaAbono ASC";
            }
            else if(cbFechaEntrada_filtrosSEB.Checked == true)
            {
                if(idInforme == 8)
                {
                    whereQuery += " AND (cabecera_camion.fechaEntrega >= '" + dtpFechaEntradaInicio_filtrosSEB.Text + "' AND cabecera_camion.fechaEntrega <= '" + dtpFechaEntradaFin_filtrosSEB.Text + "')";
                }
                else
                {
                    whereQuery += " AND (cabeceras_rma.fechaEntrega >= '" + dtpFechaEntradaInicio_filtrosSEB.Text + "' AND cabeceras_rma.fechaEntrega <= '" + dtpFechaEntradaFin_filtrosSEB.Text + "')";
                    whereQueryParcel += " AND (cabecera_parcel.fechaEntrada >= '" + dtpFechaEntradaInicio_filtrosSEB.Text + "' AND cabecera_parcel.fechaEntrada <= '" + dtpFechaEntradaFin_filtrosSEB.Text + "')";
                    whereQueryAcer += " AND (cabeceras_acer.fechaEntrega >= '" + dtpFechaEntradaInicio_filtrosSEB.Text + "' AND cabeceras_acer.fechaEntrega <= '" + dtpFechaEntradaFin_filtrosSEB.Text + "')";
                    whereQueryRoturas += " AND (cabeceras_roturas.fechaEntrada >= '" + dtpFechaEntradaInicio_filtrosSEB.Text + "' AND cabeceras_roturas.fechaEntrada <= '" + dtpFechaEntradaFin_filtrosSEB.Text + "')";
                    rangoFechas = "desde " + dtpFechaEntradaInicio_filtrosSEB.Text + " al " + dtpFechaEntradaFin_filtrosSEB.Text;
                    orderQuery = " ORDER BY cabeceras_rma.fechaEntrega ASC";
                }
            }

            if(tbReferencia_filtrosSEB.Text != "" && idInforme != 8)
            {
                whereQueryRefCMMF += " AND linea_test_productos.referenciaProductoTest LIKE '%" + tbReferencia_filtrosSEB.Text + "%'";
                whereQueryRefCMMFParcel += " AND mercancia_parcel.referencia LIKE '%" + tbReferencia_filtrosSEB.Text + "%'";
                whereQueryRefCMMFAcer += " AND lineas_acer.referencia LIKE '%" + tbReferencia_filtrosSEB.Text + "%'";
                whereQueryRefCMMFRoturas += " AND lineas_roturas.referencia LIKE '%" + tbReferencia_filtrosSEB.Text + "%'";
                innerQuery = " INNER JOIN linea_test_productos ON cabeceras_rma.rma = linea_test_productos.rma";
                innerQueryParcel = " INNER JOIN mercancia_parcel ON cabecera_parcel.numSitelicon = mercancia_parcel.rma";
                innerQueryAcer = " INNER JOIN lineas_acer ON cabeceras_acer.rma = lineas_acer.rma";
                innerQueryRoturas = " INNER JOIN lineas_roturas ON cabeceras_roturas.rma = lineas_roturas.rma";
            }

            if (tbCMMF_filtrosSEB.Text != "" && idInforme != 8)
            {
                whereQueryRefCMMF += " AND linea_test_productos.CMMF LIKE '%" + tbCMMF_filtrosSEB.Text + "%'";
                whereQueryRefCMMFParcel += " AND mercancia_parcel.cmmf LIKE '%" + tbCMMF_filtrosSEB.Text + "%'";
                whereQueryRefCMMFRoturas += " AND lineas_roturas.cmmf LIKE '%" + tbCMMF_filtrosSEB.Text + "%'";
                innerQuery = " INNER JOIN linea_test_productos ON cabeceras_rma.rma = linea_test_productos.rma";
                innerQueryParcel = " INNER JOIN mercancia_parcel ON cabecera_parcel.numSitelicon = mercancia_parcel.rma";
                innerQueryRoturas = " INNER JOIN lineas_roturas ON cabeceras_roturas.rma = lineas_roturas.rma";
            }

            if (tbMoPed_filtrosSEB.Text != "" && idInforme != 8)
            {
                whereQuery += " AND cabeceras_rma.moPed = '" + tbMoPed_filtrosSEB.Text + "'";
            }

            if(idInforme == 5)
            {
                whereQueryRefCMMF = " AND (linea_test_productos.conclusion = 'CH3' OR linea_test_productos.conclusion = 'CH') AND " +
                    "(linea_test_productos.codigoIris = '' OR linea_test_productos.codigoIris = 'No')";
            }
            else if(idInforme == 7)
            {
                whereQueryRefCMMF += " AND linea_test_productos.conclusion = 'B'";
            }

            GeneraExcel generaExcel = new GeneraExcel();

            this.Cursor = Cursors.WaitCursor;
            switch (idInforme)
            {
                case 1:
                case 2:
                    generaExcel.generaExcelSEB(whereQuery, whereQueryRefCMMF, innerQuery, whereQueryParcel, whereQueryRefCMMFParcel, innerQueryParcel,
                        whereQueryAcer, whereQueryRefCMMFAcer, innerQueryAcer, whereQueryRoturas, whereQueryRefCMMFRoturas, innerQueryRoturas);
                    break;
                case 4:
                    generaExcel.generaExcelRelacionRMA_CMMF_Ref(tbCMMF_filtrosSEB.Text, tbReferencia_filtrosSEB.Text, rangoFechas, whereQuery, whereQueryRefCMMF, orderQuery);
                    break;
                case 5:
                    generaExcel.generaExcelMovimientosCH_varios(rangoFechas, whereQuery, whereQueryRefCMMF);
                    break;
                case 7:
                    generaExcel.generaExcelPB(rangoFechas, whereQuery, orderQuery, whereQueryRefCMMF);
                    break;
                case 8:
                    generaExcel.generaExcelPortugal(whereQuery);
                    break;
                case 9:
                    generaExcel.generaExcelMarketPlace(whereQuery, orderQuery);
                    break;
            }
            this.Cursor = Cursors.Default;
        }

        //------------------------------------------------------------------PARCEL--------------------------------------------------------------------------

        public void cargaDgvParcel_incidenciaValidar(String whereQuery)
        {
            dgvParcel_incidenciaValidar.Rows.Clear();

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT idParcel, albaran, numSitelicon FROM cabecera_parcel WHERE llegada = 'No' " + whereQuery;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {
                        String idParcel = mySqlDataReader["idParcel"].ToString();
                        String albaran = mySqlDataReader["albaran"].ToString();
                        String numSitelicon = mySqlDataReader["numSitelicon"].ToString();

                        //Se crean las lineas dinamicamente.
                        index = dgvParcel_incidenciaValidar.Rows.Add();

                        dgvParcel_incidenciaValidar.Rows[index].Cells["id_parcel_incidenciaValidar"].Value = idParcel;
                        dgvParcel_incidenciaValidar.Rows[index].Cells["albaran_parcel_incidenciaValidar"].Value = albaran;
                        dgvParcel_incidenciaValidar.Rows[index].Cells["numSitelicon_parcel_incidenciaValidar"].Value = numSitelicon;
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al consultar los datos de Parcel. Por favor, contacte con FTP Computers.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void btnBuscarParcel_incidenciaValidar_Click(object sender, EventArgs e)
        {
            if(tbNumSitelicon_incidenciaValidar.Text == "")
            {
                buscarParcel(0);
            }
            else
            {
                buscarParcel(1);
            }
        }

        private void tbNumSitelicon_incidenciaValidar_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                if (tbNumSitelicon_incidenciaValidar.Text == "")
                {
                    buscarParcel(0);
                }
                else
                {
                    buscarParcel(1);
                }
            }
        }

        private void btnBuscarNombreClienteParcel_incidenciaValidar_Click(object sender, EventArgs e)
        {
            if (tbNombreCliente_incidenciaValidar.Text == "")
            {
                buscarParcel(0);
            }
            else
            {
                buscarParcel(2);
            }
        }

        private void cbFechaAbono_filtrosSEB_CheckedChanged(object sender, EventArgs e)
        {
            if(cbFechaAbono_filtrosSEB.Checked == true)
            {
                cbFechaEntrada_filtrosSEB.Checked = false;

                cbFechaAbono_filtrosSEB.Enabled = false;
                cbFechaEntrada_filtrosSEB.Enabled = true;

                dtpInicio_filtrosSEB.Enabled = true;
                dtpFin_filtrosSEB.Enabled = true;
                dtpFechaEntradaInicio_filtrosSEB.Enabled = false;
                dtpFechaEntradaFin_filtrosSEB.Enabled = false;
            }
        }

        private void cbFechaEntrada_filtrosSEB_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaEntrada_filtrosSEB.Checked == true)
            {
                cbFechaAbono_filtrosSEB.Checked = false;

                cbFechaAbono_filtrosSEB.Enabled = true;
                cbFechaEntrada_filtrosSEB.Enabled = false;

                dtpInicio_filtrosSEB.Enabled = false;
                dtpFin_filtrosSEB.Enabled = false;
                dtpFechaEntradaInicio_filtrosSEB.Enabled = true;
                dtpFechaEntradaFin_filtrosSEB.Enabled = true;
            }
        }

        private void btnConfirmar_filtrosCampana_Click(object sender, EventArgs e)
        {
            String whereQuery = "";
            String rangoFechas = "";
            String orderQuery = "";

            this.Cursor = Cursors.WaitCursor;

            if (cbFechaAbono_filtrosCampana.Checked == true)
            {
                whereQuery += " AND (cabeceras_rma.fechaAbono >= '" + dtpInicioFechaAbono_filtrosCampana.Text + "' AND fechaAbono <= '" + dtpFinFechaAbono_filtrosCampana.Text + "')";
                rangoFechas = "desde " + dtpInicioFechaAbono_filtrosCampana.Text + " al " + dtpFinFechaAbono_filtrosCampana.Text;
                orderQuery = " ORDER BY cabeceras_rma.fechaAbono ASC";
            }
            else if (cbFechaEntrada_filtrosCampana.Checked == true)
            {
                whereQuery += " AND (cabeceras_rma.fechaEntrega >= '" + dtpInicioFechaEntrada_filtrosCampana.Text + "' AND fechaEntrega <= '" + dtpFinFechaEntrada_filtrosCampana.Text + "')";
                rangoFechas = "desde " + dtpInicioFechaEntrada_filtrosCampana.Text + " al " + dtpFinFechaEntrada_filtrosCampana.Text;
                orderQuery = " ORDER BY cabeceras_rma.fechaEntrega ASC";
            }

            if(tbObservaciones_filtrosCampana.Text != "")
            {
                whereQuery += " AND cabeceras_rma.observaciones LIKE '%" + tbObservaciones_filtrosCampana.Text + "%'";
            }

            if(dgvClientes_filtrosCampana.RowCount > 1)
            {
                whereQuery += " AND (";

                foreach (DataGridViewRow row in dgvClientes_filtrosCampana.Rows)
                {
                    try
                    {
                        if (row.Cells["tipo_filtrosCampana"].Value.ToString() == "1")
                        {
                            if (row.Index != 0)
                            {
                                whereQuery += " OR ";
                            }
                            whereQuery += "clientes.idCliente = '" + row.Cells["idCliente_filtrosCampana"].Value.ToString() + "'";
                        }
                        else
                        {
                            if (row.Index != 0)
                            {
                                whereQuery += " OR ";
                            }
                            whereQuery += "clientes.idClienteGenerico = '" + row.Cells["idCliente_filtrosCampana"].Value.ToString() + "'";
                        }
                    }
                    catch (NullReferenceException) { }
                }

                whereQuery += ")";
            }

            if(tbMoPed_filtrosCampana.Text != "")
            {
                String[] motivosPedido = tbMoPed_filtrosCampana.Text.Split(',');

                whereQuery += " AND (";

                for(int i = 0; i < motivosPedido.Length; i++)
                {
                    if(i != 0)
                    {
                        whereQuery += " OR ";
                    }
                    whereQuery += "cabeceras_rma.moPed = '" + motivosPedido[i].Trim() + "'";
                }
                whereQuery += ")";
            }

            GeneraExcel generaExcel = new GeneraExcel();
            generaExcel.generaExcelCampana(rangoFechas, whereQuery, orderQuery);

            this.Cursor = Cursors.Default;

            this.Close();
        }

        private void cbFechaAbono_filtrosCampana_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaAbono_filtrosCampana.Checked == true)
            {
                cbFechaEntrada_filtrosCampana.Checked = false;

                cbFechaAbono_filtrosCampana.Enabled = false;
                cbFechaEntrada_filtrosCampana.Enabled = true;

                dtpInicioFechaAbono_filtrosCampana.Enabled = true;
                dtpFinFechaAbono_filtrosCampana.Enabled = true;
                dtpInicioFechaEntrada_filtrosCampana.Enabled = false;
                dtpFinFechaEntrada_filtrosCampana.Enabled = false;
            }
        }

        private void cbFechaEntrada_filtrosCampana_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaEntrada_filtrosCampana.Checked == true)
            {
                cbFechaAbono_filtrosCampana.Checked = false;

                cbFechaEntrada_filtrosCampana.Enabled = false;
                cbFechaAbono_filtrosCampana.Enabled = true;

                dtpInicioFechaAbono_filtrosCampana.Enabled = false;
                dtpFinFechaAbono_filtrosCampana.Enabled = false;
                dtpInicioFechaEntrada_filtrosCampana.Enabled = true;
                dtpFinFechaEntrada_filtrosCampana.Enabled = true;
            }
        }

        private void btnBuscarCliente_filtrosCampana_Click(object sender, EventArgs e)
        {
            pnlBuscarClienteExtendido.Visible = true;
            pnlFiltrosCampana.Visible = false;
        }

        private void btnBuscar_buscarClienteExtendido_Click(object sender, EventArgs e)
        {
            try
            {
                dgvBuscarClienteExtendido.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String whereQuery = "nombre LIKE '%" + tbCliente_buscarClienteExtendido.Text + "%' OR nombreGenerico LIKE '%" + tbCliente_buscarClienteExtendido.Text + "%'";
                if (tbIdCliente_buscarClienteExtendido.Text != "")
                {
                    whereQuery = "idCliente = '" + tbIdCliente_buscarClienteExtendido.Text + "' OR idClienteGenerico = '" + tbIdCliente_buscarClienteExtendido.Text + "'";
                }

                query = "SELECT idCliente, nombre, idClienteGenerico, nombreGenerico FROM clientes " +
                    "WHERE " + whereQuery;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index;

                    while (mySqlDataReader.Read())
                    {
                        index = dgvBuscarClienteExtendido.Rows.Add();
                        dgvBuscarClienteExtendido.Rows[index].Cells["idClienteEspecifico_buscarClienteExtendido"].Value = mySqlDataReader["idCliente"].ToString();
                        dgvBuscarClienteExtendido.Rows[index].Cells["nombreCliente_buscarClienteExtendido"].Value = mySqlDataReader["nombre"].ToString();
                        dgvBuscarClienteExtendido.Rows[index].Cells["idClienteGeneral_buscarClienteExtendido"].Value = mySqlDataReader["idClienteGenerico"].ToString();
                        dgvBuscarClienteExtendido.Rows[index].Cells["nombreClienteGeneral_buscarClienteExtendido"].Value = mySqlDataReader["nombreGenerico"].ToString();
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al buscar los clientes.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void cbEspecifico_buscarClienteEspecifico_CheckedChanged(object sender, EventArgs e)
        {
            if(cbEspecifico_buscarClienteEspecifico.Checked == true)
            {
                cbGeneral_buscarClientesEspecifico.Checked = false;
            }
            else
            {
                cbGeneral_buscarClientesEspecifico.Checked = true;
            }
        }

        private void cbGeneral_buscarClientesEspecifico_CheckedChanged(object sender, EventArgs e)
        {
            if (cbGeneral_buscarClientesEspecifico.Checked == true)
            {
                cbEspecifico_buscarClienteEspecifico.Checked = false;
            }
            else
            {
                cbEspecifico_buscarClienteEspecifico.Checked = true;
            }
        }

        private void dgvBuscarClienteExtendido_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            int error = 0;

            if(cbEspecifico_buscarClienteEspecifico.Checked == false && cbGeneral_buscarClientesEspecifico.Checked == false)
            {
                error = 1; goto finCellDoubleClick;
            }

            String formato = "general";
            if(cbEspecifico_buscarClienteEspecifico.Checked == true)
            {
                formato = "específico";
            }

            DialogResult confirm = MessageBox.Show("Se va a agregar el cliente cogiendo el id " + formato +", ¿está seguro de que desea añadir ese id en concreto?.",
                                "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if(confirm == DialogResult.Yes)
            {
                int index = dgvClientes_filtrosCampana.Rows.Add();

                if (formato == "específico")
                {
                    dgvClientes_filtrosCampana.Rows[index].Cells["idCliente_filtrosCampana"].Value = dgvBuscarClienteExtendido.Rows[e.RowIndex].Cells["idClienteEspecifico_buscarClienteExtendido"].Value.ToString();
                    dgvClientes_filtrosCampana.Rows[index].Cells["nombreCliente_filtrosCampana"].Value = dgvBuscarClienteExtendido.Rows[e.RowIndex].Cells["nombreCliente_buscarClienteExtendido"].Value.ToString();
                    dgvClientes_filtrosCampana.Rows[index].Cells["tipo_filtrosCampana"].Value = 1;
                }
                else
                {
                    dgvClientes_filtrosCampana.Rows[index].Cells["idCliente_filtrosCampana"].Value = dgvBuscarClienteExtendido.Rows[e.RowIndex].Cells["idClienteGeneral_buscarClienteExtendido"].Value.ToString();
                    dgvClientes_filtrosCampana.Rows[index].Cells["nombreCliente_filtrosCampana"].Value = dgvBuscarClienteExtendido.Rows[e.RowIndex].Cells["nombreClienteGeneral_buscarClienteExtendido"].Value.ToString();
                    dgvClientes_filtrosCampana.Rows[index].Cells["tipo_filtrosCampana"].Value = 2;
                }

                pnlBuscarClienteExtendido.Visible = false;
                pnlFiltrosCampana.Visible = true;
            }

            finCellDoubleClick:
            if(error == 1)
            {
                MessageBox.Show("No se ha seleccionado nigún tipo de id.\n\nPor favor, especifique si quiere coger el id específico o el general.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void pnlAtras_buscarClienteExtendido_Click(object sender, EventArgs e)
        {
            pnlBuscarClienteExtendido.Visible = false;
            pnlFiltrosCampana.Visible = true;
        }

        private void dgvClientes_filtrosCampana_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.ColumnIndex == dgvClientes_filtrosCampana.Columns["idCliente_filtrosCampana"].Index)
                {
                    try
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        query = "SELECT nombre FROM clientes " +
                            "WHERE idCliente = '" + dgvClientes_filtrosCampana.Rows[e.RowIndex].Cells["idCliente_filtrosCampana"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            dgvClientes_filtrosCampana.Rows[e.RowIndex].Cells["nombreCliente_filtrosCampana"].Value = mySqlDataReader["nombre"].ToString();
                            dgvClientes_filtrosCampana.Rows[e.RowIndex].Cells["tipo_filtrosCampana"].Value = 1;
                        }
                        else
                        {
                            MessageBox.Show("El id introducido no corresponde con ningún cliente.\n\nPor favor, revise que esté bien introducido.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                        mySqlDataReader.Close();
                    }
                    catch (Exception)
                    {
                        MessageBox.Show("Ha ocurrido un error al cargar el nombre del cliente.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    finally
                    {
                        if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                    }
                }
            }
            catch (NullReferenceException) { }
        }

        private void btnParcel_incidenciaValidar_Click(object sender, EventArgs e)
        {
            SearchRMA searchRMA = new SearchRMA(idUsuario);
            searchRMA.Show();
        }

        private void tbNombreCliente_incidenciaValidar_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                if (tbNombreCliente_incidenciaValidar.Text == "")
                {
                    buscarParcel(0);
                }
                else
                {
                    buscarParcel(2);
                }
            }
        }

        private void dgvAgencia_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int error = 0, hojaBlanca = 0, numEntradas = 0;
                
                String rma = "", query = "";

                DialogResult confirm = DialogResult.No;

                //Comprobamos si ha seleccionado una fila con RMA
                try
                {
                    rma = dgvAgencia.Rows[e.RowIndex].Cells["identificador_agencia"].Value.ToString();
                }
                catch (NullReferenceException)
                {
                    //En el caso de que no haya rma en la fila se salta el proceso y va al final del método
                    error = 1; goto fin_agregarIncidencia;
                }

                if(rma == "AMZN" || rma == "MKPAM")
                {
                    error = -1; goto fin_agregarIncidencia;
                }

                if(cmbAgencia_agencia.Text == "Amazon" && !rma.StartsWith("AMZN"))
                {
                    error = 5; goto fin_agregarIncidencia;
                }
                else if(cmbAgencia_agencia.Text == "Market Place" && !rma.StartsWith("MKPAM") && !rma.StartsWith("HOJ") && !rma.StartsWith("HOJMS"))
                {
                    error = 6; goto fin_agregarIncidencia;
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                query = "SELECT numEntradas FROM cabeceras_rma WHERE rma = '" + rma + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    numEntradas = int.Parse(mySqlDataReader["numEntradas"].ToString());
                }
                mySqlDataReader.Close();

                //Comprobamos si el numPedido existe en la BBDD, lo que significa que estaba pendiente de llegar pero no establecido que llegaría hoy
                query = "SELECT rma, estado, udTotalesPedido, udTotalesAlbaran, numEntradas FROM cabeceras_rma WHERE rma = '" + rma + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    String rmaSql = mySqlDataReader["rma"].ToString();
                    String estado = mySqlDataReader["estado"].ToString();
                    numEntradas = int.Parse(mySqlDataReader["numEntradas"].ToString());

                    DialogResult confirma = DialogResult.No;

                    if (numEntradas != 0)
                    {
                        String vez = " veces";
                        if (numEntradas == 1)
                        {
                            vez = " vez";
                        }

                        confirma = MessageBox.Show("Este RMA ya ha sido validado " + numEntradas + vez + ". ¿Deseas marcar una nueva entrada?",
                                "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    }
                    else if (estado == "En camino")
                    {
                        confirma = MessageBox.Show("El RMA " + rma + " ya está asignado a la hoja de ruta de un camión. ¿Deseas asignarlo por segunda vez?",
                                "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    }
                    else
                    {
                        confirma = DialogResult.Yes;
                    }

                    if (confirma == DialogResult.Yes)
                    {
                        DialogResult confirmar = MessageBox.Show("Vas a validar la mercancía con identificador: " +
                               rma + " y fecha de entrada el día de hoy, " +
                               DateTime.Today.ToString("yyyy-MM-dd") + "." + "\n¿Deseas validarlo con esta fecha?", "Confirmar", MessageBoxButtons.YesNoCancel);

                        if (confirmar == DialogResult.Yes)
                        {
                            if (numEntradas != 0)
                            {
                                query = "INSERT INTO entradas (rma, numEntrada, fecha, numCamion, informacion) " +
                                    "VALUES('" + rma + "', '" + (numEntradas + 1) + "', '" + DateTime.Today.ToString("yyyy-MM-dd") + "', '', '')";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand2.ExecuteNonQuery();

                                query = "UPDATE cabeceras_rma SET numEntradas = '" + (numEntradas + 1) + "' " +
                                   "WHERE rma = '" + rma + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand2.ExecuteNonQuery();
                            }
                            else
                            {
                                query = "UPDATE cabeceras_rma SET fechaEntrega = '" + DateTime.Today.ToString("yyyy-MM-dd") + "', numEntradas = '" + (numEntradas + 1) + "' " +
                                    "WHERE rma = '" + rma + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand2.ExecuteNonQuery();
                            }
                        }
                        else if (confirmar == DialogResult.No)
                        {
                            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(rma, this, 2, numEntradas, lblRespuesta_insertarRMAs);
                            especificacionFamilia.ShowDialog();

                            if (lblRespuesta_insertarRMAs.Text == "CANCELADO")
                            {
                                error = -1; goto fin_agregarIncidencia;
                            }
                        }
                        else
                        {
                            error = -1; goto fin_agregarIncidencia;
                        }

                        //Si no tiene seleccionado ningún camión significa que llega por agencia
                        if (nCamion == 0)
                        {
                            int udTotalesPedido = int.Parse(mySqlDataReader["udTotalesPedido"].ToString());
                            int udTotalesAlbaran = int.Parse(mySqlDataReader["udTotalesAlbaran"].ToString());

                            int udIntroducidas = 0;

                            try
                            {
                                udIntroducidas = int.Parse(dgvAgencia.Rows[e.RowIndex].Cells["udTotales_agencia"].Value.ToString());
                            }
                            catch (NullReferenceException) { }

                            udTotalesPedido += udIntroducidas;
                            udTotalesAlbaran += udIntroducidas;

                            String agencia = "", cliente = "";

                            cliente = dgvAgencia.Rows[e.RowIndex].Cells["cliente_agencia"].Value.ToString();

                            if (cliente.ToUpper().Contains("AMAZON"))
                            {
                                agencia = "Amazon";
                            }
                            else if (cliente.ToUpper().Contains("PC COMPONENTES"))
                            {
                                agencia = "Pc Componentes";
                            }
                            else if(cliente.ToUpper().Contains("MARKET PLACE"))
                            {
                                agencia = "Market Place";
                            }

                            query = "UPDATE cabeceras_rma SET udTotalesPedido = '" + udTotalesPedido + "', " +
                                "udTotalesAlbaran = '" + udTotalesAlbaran + "', estado = 'Agencia', agencia = '" + agencia + "' WHERE rma = '" + rmaSql + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();
                            
                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                "VALUES ('" + idUsuario + "', 'Asignado el RMA: " + rmaSql + ", como que llega por la agencia: " + agencia + ".', '" + DateTime.Now + "', 'Almacen')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();
                        }
                        else
                        {
                            if (confirm == DialogResult.Yes)
                            {
                                cmbNumCamion_validar.DropDownStyle = ComboBoxStyle.DropDown;
                                cmbNumCamion_validar.Text = cmbTransporte_incidenciaValidar.Text + "-" + tbNumCamion_incidenciaValidar.Text;
                                cmbNumCamion_validar.Enabled = false;
                            }

                            query = "UPDATE cabeceras_rma SET estado = 'En camino' WHERE rma = '" + rmaSql + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            query = "INSERT INTO `linea_camion` (idCamion, rma, numBultos, numEntrada) " +
                                "VALUES ('" + nCamion + "', '" + rmaSql + "', '1', '" + (numEntradas + 1) + "')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                "VALUES ('" + idUsuario + "', 'Asignado el RMA: " + rmaSql + " al camión: " + cmbNumCamion_validar.Text + " ";

                            if (tbNumCamion_incidenciaValidar.Text != "" && cmbTransporte_incidenciaValidar.Text != "")
                            {
                                query += "añadiendo el RMA a posteriori.', '" + DateTime.Now + "', 'Almacen')";
                            }
                            else
                            {
                                query += " como incidencia.', '" + DateTime.Now + "', 'Almacen')";
                            }
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();
                        }
                    }
                    else
                    {
                        error = -1;
                    }
                }
                //En caso contrario significa que es un RMA que no estaba pendiente de llegar
                else
                {
                    DialogResult confirmar = MessageBox.Show("Vas a validar la mercancía con identificador: " +
                               rma + " y fecha de entrada el día de hoy, " +
                               DateTime.Today.ToString("yyyy-MM-dd") + "." + "\n¿Deseas validarlo con esta fecha?", "Confirmar", MessageBoxButtons.YesNoCancel);

                    if (confirmar == DialogResult.Yes || confirmar == DialogResult.No)
                    {
                        String fecha = DateTime.Now.ToString("yyyy-MM-dd");

                        if (confirmar == DialogResult.No)
                        {
                            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(rma, this, 3, numEntradas, lblRespuesta_insertarRMAs);
                            especificacionFamilia.ShowDialog();

                            if (lblRespuesta_insertarRMAs.Text == "CANCELADO")
                            {
                                error = -1; goto fin_agregarIncidencia;
                            }

                            fecha = lblRespuesta_insertarRMAs.Text;
                        }

                        String nDevolucion = "0", rmaSql = "", cliente = "0";
                        hojaBlanca = 0;
                        int udTotales = 0;

                        //Especificamos que la fecha sea esta para que luego al consultar estos registros no falle por null
                        for (int i = 0; i < 4; i++)
                        {
                            try
                            {
                                switch (dgvAgencia.Columns[i].Name)
                                {
                                    case "numDevolucion_agencia":
                                        nDevolucion = dgvAgencia.Rows[e.RowIndex].Cells["numDevolucion_agencia"].Value.ToString();
                                        break;
                                    case "identificador_agencia":
                                        rmaSql += dgvAgencia.Rows[e.RowIndex].Cells["identificador_agencia"].Value.ToString();
                                        if (nCamion != 0)
                                        {
                                            rmaSql = "HB-" + rmaSql;
                                            hojaBlanca = 1;
                                        }
                                        break;
                                    case "cliente_agencia":
                                        cliente = dgvAgencia.Rows[e.RowIndex].Cells["cliente_agencia"].Value.ToString();
                                        break;
                                    case "udTotales_agencia":
                                        udTotales = int.Parse(dgvAgencia.Rows[e.RowIndex].Cells["udTotales_agencia"].Value.ToString());
                                        break;
                                }
                            }
                            //Controlamos con el try catch simplemente que no falle el programa cuando intenta comprobar que hay dentro de las celdas, por si no
                            //pueden introducir todos los datos
                            catch (NullReferenceException) { }
                        }

                        if (nCamion == 0)
                        {
                            int idCliente = 0;

                            if (cliente != "")
                            {
                                query = "SELECT idCliente FROM clientes WHERE nombre = '" + cliente + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();
                                    idCliente = int.Parse(mySqlDataReader["idCliente"].ToString());
                                    mySqlDataReader.Close();
                                }
                                else
                                {
                                    mySqlDataReader.Close();

                                    confirm = MessageBox.Show("El cliente introducido no existe.\n\n¿Quieres crearlo?",
                                        "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                                    if (confirm == DialogResult.No)
                                    {
                                        error = 4; goto fin_agregarIncidencia;
                                    }

                                    query = "SELECT idCliente FROM clientes WHERE idCliente LIKE '91%' ORDER BY idCliente DESC LIMIT 1";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlDataReader = mySqlCommand2.ExecuteReader();

                                    if (mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Read();
                                        idCliente = int.Parse(mySqlDataReader["idCliente"].ToString());
                                        mySqlDataReader.Close();
                                    }

                                    idCliente++;

                                    query = "INSERT INTO clientes (idCliente, nombre, idClienteGenerico, nombreGenerico) " +
                                        "VALUES ('" + idCliente + "', '" + cliente + "', '" + idCliente + "', '" + cliente + "')";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();
                                }
                            }

                            query = "INSERT INTO cabeceras_rma (`nDevolucion`, `rma`, `idCliente`, `estado`, `estadoBulto`, `creadoEl`, `fechaEntrega`, `udTotalesAlbaran`, agencia, numEntradas) " +
                            "VALUES ('" + nDevolucion + "', '" + rmaSql + "', '" + idCliente + "', 'En camino', 'Agencia', '" + fecha + "', '" + fecha + "', '" + udTotales + "', '" + cmbAgencia_agencia.Text + "', '1')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                    "VALUES ('" + idUsuario + "', 'Creado un nuevo RMA, y validado: " + rmaSql + ", por Agencia', '" + DateTime.Now + "', 'Almacen')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();
                        }
                        else
                        {
                            cmbNumCamion_validar.DropDownStyle = ComboBoxStyle.DropDown;
                            cmbNumCamion_validar.Text = cmbTransporte_incidenciaValidar.Text + "-" + tbNumCamion_incidenciaValidar.Text;
                            cmbNumCamion_validar.Enabled = false;

                            query = "INSERT INTO cabeceras_rma (`nDevolucion`, `rma`, `idCliente`, `estado`, `estadoBulto`, `creadoEl`, `fechaEntrega`, `udTotalesAlbaran`, numEntradas) " +
                            "VALUES ('" + nDevolucion + "', '" + rmaSql + "', '" + cliente + "', 'En camino', 'Manual', '" + fecha + "', '" + fecha + "', '" + udTotales + "', '1')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            query = "INSERT INTO `linea_camion`(`idCamion`, `rma`, `numBultos`) " +
                                "VALUES ('" + nCamion + "', '" + rmaSql + "', '1')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                    "VALUES ('" + idUsuario + "', 'Creado un nuevo RMA y validado: " + rmaSql + " y asignado al camion: " + cmbNumCamion_validar.Text + "', '" + DateTime.Now + "', 'Almacen')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();
                        }
                    }
                    else if (confirmar == DialogResult.No)
                    {
                        EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(rma, this, 2, numEntradas, lblRespuesta_insertarRMAs);
                        especificacionFamilia.ShowDialog();

                        if (lblRespuesta_insertarRMAs.Text == "CANCELADO")
                        {
                            error = -1; goto fin_agregarIncidencia;
                        }
                    }
                    else
                    {
                        error = -1; goto fin_agregarIncidencia;
                    }

                   
                }

                mySqlDataReader.Close();

                if(error != -1)
                {
                   
                }

            fin_agregarIncidencia:
                switch (error)
                {
                    case 0:

                        String[] dataCells = new String[4];
                        int cont = 0;

                        //Guardamos el contenido de todas las celdas de la línea en un array, comprobando que si está vacía no
                        //salte la excepción NullReference.
                        foreach (DataGridViewCell cell in dgvAgencia.Rows[e.RowIndex].Cells)
                        {
                            try
                            {
                                dataCells[cont] = cell.Value.ToString();
                                cont++;
                            }
                            catch (NullReferenceException)
                            {
                                dataCells[cont] = "";
                                cont++;
                            }
                        }

                        int index = dgv_validar.Rows.Add();

                        dgv_validar.Rows[index].Cells["validar_numPedido"].Value = dataCells[1];

                        if (hojaBlanca == 1)
                        {
                            dgv_validar.Rows[index].Cells["validar_rma"].Value = "HB-" + dataCells[0];
                        }
                        else
                        {
                            dgv_validar.Rows[index].Cells["validar_rma"].Value = dataCells[0];
                        }

                        dgv_validar.Rows[index].Cells["validar_nombre"].Value = dataCells[2];
                        dgv_validar.Rows[index].Cells["validar_udTotalesAlbaran"].Value = dataCells[3];

                        dgv_validar.Rows[index].Cells["validar_estado"].Style.BackColor = Color.FromArgb(255, 200, 230, 201);

                        this.Close();
                        break;

                    case 1:
                        MessageBox.Show("Debe introducir mínimo un número de pedido, si ya lo introducido cambie de celda y intentelo de nuevo.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("Si va a especificar el camión al cual añadir el RMA, rellene los dos campos.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 3:
                        MessageBox.Show("El camión introducido no existe, asegúrese de que lo ha escrito correctamente.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 4:
                        MessageBox.Show("El cliente introducido no existe, por favor, haga click en la celda de cliente para buscar un cliente correcto.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 5:
                        MessageBox.Show("Se ha seleccionado la agencia Amazon pero el identificador no empieza por AMZN.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 6:
                        MessageBox.Show("Se ha seleccionado la agencia Market Place pero el identificador no empieza por MKPAM o por HOJMS.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al insertar la incidencia. Por favor, contacte con FTP Computers.\n\nError: " + ex.Message,
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }

        private void tbpValidarAgencia_SelectedIndexChanged(object sender, EventArgs e)
        {
            if(tbpValidarAgencia.SelectedTab.Text == "Parcel")
            {
                cargaDgvParcel_incidenciaValidar("");
            }
        }

        private void buscarParcel(int tipo)
        {
            //Busca por número de Sitellicon
            if(tipo == 1)
            {
                cargaDgvParcel_incidenciaValidar("AND numSitelicon LIKE '%" + tbNumSitelicon_incidenciaValidar.Text + "%'");
            }
            //Busca por nombre de cliente
            else if(tipo == 2)
            {
                cargaDgvParcel_incidenciaValidar("AND nombreCliente LIKE '%" + tbNombreCliente_incidenciaValidar.Text + "%'");
            }
            //Busca vacío
            else
            {
                cargaDgvParcel_incidenciaValidar("");
            }
        }

        private void dgvParcel_incidenciaValidar_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            String idParcel = dgvParcel_incidenciaValidar.Rows[e.RowIndex].Cells["id_parcel_incidenciaValidar"].Value.ToString();

            DialogResult confirmar = MessageBox.Show("Vas a validar la mercancía con número Sitelicon: " +
            dgvParcel_incidenciaValidar.Rows[e.RowIndex].Cells["numSitelicon_parcel_incidenciaValidar"].Value.ToString() + " y fecha de entrada el día de hoy, " + 
            DateTime.Today.ToString("yyyy-MM-dd") + "." + "\n¿Deseas validarlo con esta fecha?", "Confirmar", MessageBoxButtons.YesNoCancel);

            if (confirmar == DialogResult.Yes)
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "UPDATE cabecera_parcel SET llegada = 'Si', fechaEntrada = '" + DateTime.Today.ToString("yyyy-MM-dd") + "' " +
                "WHERE idParcel = '" + idParcel + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                MessageBox.Show("Mercancía parcel validada con éxito.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.Close();
            }
            else if(confirmar == DialogResult.No)
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(idParcel, this, 1, 0, null);
                especificacionFamilia.Show();
            }
        }

        //______________________________________________________VALIDAR AGENCIA________________________________________________

        private void cmbAgencia_agencia_SelectedIndexChanged(object sender, EventArgs e)
        {
            dgvAgencia.Rows.Clear();
            dgvAgencia.Rows[0].Cells["cliente_agencia"].Value = cmbAgencia_agencia.Text;

            String identificador = "";

            switch (cmbAgencia_agencia.Text)
            {
                case "Amazon":
                    identificador = "AMZN";
                    break;
                case "Market Place":
                    identificador = "MKPAM";
                    break;
                case "PC Componentes":
                    identificador = "";
                    break;
            }

            dgvAgencia.Rows[0].Cells["identificador_agencia"].Value = identificador;
        }

        private void btnBuscar_agencia_Click(object sender, EventArgs e)
        {
            rellenarDGV("AND rma LIKE '%" + tbRMA_agencia.Text + "%'", dgvAgencia);
        }

        //__________________________________________________FILTROS GENERAR EXCEL PARCEL_____________________________________________


        private void cbFechaMail_filtrosParcel_CheckedChanged(object sender, EventArgs e)
        {
            if(cbFechaMail_filtrosParcel.Checked == true)
            {
                cbFechaMail_filtrosParcel.Enabled = false;
                dtpFechaMailInicio_filtrosParcel.Enabled = true;
                dtpFechaMailFin_filtrosParcel.Enabled = true;

                cbFechaEntrada_filtrosParcel.Checked = false;
                cbFechaEntrada_filtrosParcel.Enabled = true;
                dtpFechaEntradaInicio_filtrosParcel.Enabled = false;
                dtpFechaEntradaFin_filtrosParcel.Enabled = false;
            }
        }

        private void cbFechaEntrada_filtrosParcel_CheckedChanged(object sender, EventArgs e)
        {
            if (cbFechaEntrada_filtrosParcel.Checked == true)
            {
                cbFechaMail_filtrosParcel.Enabled = true;
                dtpFechaMailInicio_filtrosParcel.Enabled = false;
                dtpFechaMailFin_filtrosParcel.Enabled = false;

                cbFechaMail_filtrosParcel.Checked = false;
                cbFechaEntrada_filtrosParcel.Enabled = false;
                dtpFechaEntradaInicio_filtrosParcel.Enabled = true;
                dtpFechaEntradaFin_filtrosParcel.Enabled = true;
            }
        }

        private void btnConfirmar_filtrosParcel_Click(object sender, EventArgs e)
        {
            if(tbReferencia_filtrosParcel.Text != "" && cbDocumentada_filtrosParcel.Checked == false && cbRecibida_filtrosParcel.Checked == false)
            {
                MessageBox.Show("Se ha introducido una referencia con la cual filtrar pero no se ha especificado si se quiere filtrar por las referencias " +
                    "documentadas o por las recibidas.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                goto finFiltrosParcel;
            }

            this.Cursor = Cursors.WaitCursor;

            String whereQuery = "", innerQuery = "", orderQuery = "", rangoFechas = "";

            if(cbFechaMail_filtrosParcel.Checked == true)
            {
                whereQuery += " AND (fechaEmail >= '" + dtpFechaMailInicio_filtrosParcel.Text + "' AND fechaEmail <= '" + dtpFechaMailFin_filtrosParcel.Text + "')";
                rangoFechas = "desde " + dtpFechaMailInicio_filtrosParcel.Text + " al " + dtpFechaMailFin_filtrosParcel.Text;
                orderQuery = " ORDER BY fechaEmail ASC";
            }

            if (cbFechaEntrada_filtrosParcel.Checked == true)
            {
                whereQuery += " AND (fechaEntrada >= '" + dtpFechaEntradaInicio_filtrosParcel.Text + "' AND fechaEntrada <= '" + dtpFechaEntradaFin_filtrosParcel.Text + "')";
                rangoFechas = "desde " + dtpFechaEntradaInicio_filtrosParcel.Text + " al " + dtpFechaEntradaFin_filtrosParcel.Text;
                orderQuery = " ORDER BY fechaEntrada ASC";
            }

            if (cbAutorizadoSi_filtrosParcel.Checked == true)
            {
                whereQuery += " AND autorizado = 'S'";
            }

            if (cbAutorizadoNo_filtrosParcel.Checked == true)
            {
                whereQuery += " AND autorizado = 'N'";
            }


            if (cmbEstado_filtrosParcel.Text != "")
            {
                switch (cmbEstado_filtrosParcel.Text)
                {
                    case "Pendientes":
                        whereQuery += " AND (llegada = 'No' AND cerrado = 'No')";
                        break;
                    case "Cerrados":
                        whereQuery += " AND (llegada = 'Si' AND cerrado = 'Si' AND abonado = 'No')";
                        break;
                    case "En almacen":
                        whereQuery += " AND  (llegada = 'Si' AND cerrado = 'No')";
                        break;
                    case "Abonados":
                        whereQuery += " AND  (abonado = 'Si')";
                        break;
                }
            }

            if(tbReferencia_filtrosParcel.Text != "")
            {
                if(cbRecibida_filtrosParcel.Checked == true)
                {
                    whereQuery += " AND mercancia_parcel.referencia = '" + tbReferencia_filtrosParcel.Text + "'";
                    innerQuery = " INNER JOIN mercancia_parcel ON cabecera_parcel.numSitelicon = mercancia_parcel.rma";
                }
                else
                {
                    whereQuery += " AND cabecera_parcel.referencia = '" + tbReferencia_filtrosParcel.Text + "'";
                }
            }

            GeneraExcel generaExcel = new GeneraExcel();
            generaExcel.generaExcelParcel(rangoFechas, whereQuery, innerQuery, orderQuery);

            finFiltrosParcel:
            this.Cursor = Cursors.Default;
        }
    }
}
