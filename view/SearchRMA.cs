using Gestor_Monal.controller;
using Gestor_Monal.model;
using Gestor_Monal_prueba.utilities;
using MySql.Data.MySqlClient;
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace Gestor_Monal.view
{
    public partial class SearchRMA : Form
    {
        private MySqlConnection mySqlConection = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;
        private MySqlDataReader mySqlDataReader;

        private String query, rma;
        private ComboBox cmbRMA_test;
        private DataGridView dgvTest;
        private TextBox tbProveedor_test;
        private TextBox tbMoPed_test;
        private ComboBox cmbFechaEntrega_test;
        private TextBox tbNumCamion_test;
        private TextBox tbDescripcion_test;
        private TextBox tbObservaciones_test;
        private TextBox tbObservacionesOficina_test;
        private Label lblNumTests_test;
        private Label lblNDevolucion_test;


        public SearchRMA(ComboBox cmbRMA_test, DataGridView dgvTest, TextBox tbProveedor_test, TextBox tbMoPed_test, ComboBox cmbFechaEntrega_test, TextBox tbObservaciones_test, TextBox tbNumCamion_test, TextBox tbDescripcion_test, Label lblNumTests_test, String tipo, Label lblNDevolucion_test, TextBox tbObservacionesOficina_test)
        {
            this.cmbRMA_test = cmbRMA_test;
            this.dgvTest = dgvTest;
            this.tbProveedor_test = tbProveedor_test;
            this.tbMoPed_test = tbMoPed_test;
            this.tbNumCamion_test = tbNumCamion_test;
            this.cmbFechaEntrega_test = cmbFechaEntrega_test;
            this.tbDescripcion_test = tbDescripcion_test;
            this.tbObservacionesOficina_test = tbObservacionesOficina_test;
            this.tbObservaciones_test = tbObservaciones_test;
            this.lblNumTests_test = lblNumTests_test;
            this.lblNDevolucion_test = lblNDevolucion_test;

            InitializeComponent();

            if(tipo == "RMA")
            {
                lblIdentificador_busquedaRMA.Text = "RMA:";

                cargaRMAs("");
            }
            else
            {
                lblIdentificador_busquedaRMA.Text = "Hoja ruta:";

                cargaHojasDeRuta("");
            }

            pnlBuscarRMA.Visible = true;
            pnlDestinoParcel.Visible = false;
            pnlParcel.Visible = false;
            pnlBuscarCliente.Visible = false;
        }

        public SearchRMA(int idUsuario)
        {
            InitializeComponent();

            this.idUsuario = idUsuario;

            pnlParcel.Visible = true;
            pnlBuscarRMA.Visible = false;
            pnlDestinoParcel.Visible = false;
            pnlBuscarCliente.Visible = false;
        }

        private DataGridView dgv;
        private ComboBox cmbIdentificador;
        private DataGridViewCellEventArgs eDgv;
        private int idUsuario;

        public SearchRMA(DataGridView dgv, ComboBox cmbIdentificador, DataGridViewCellEventArgs eDgv, int idUsuario, String cmmf)
        {
            this.dgv = dgv;
            this.cmbIdentificador = cmbIdentificador;
            this.eDgv = eDgv;
            this.idUsuario = idUsuario;

            InitializeComponent();
            Test test = new Test();

            String whereQuery = "";

            if (dgv.Name == "dgvApartado")
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String id = dgv.Rows[eDgv.RowIndex].Cells["id_apartado"].Value.ToString();

                //String rma = "";
                String conclusionFinal = "";

                query = "SELECT conclusionFinal FROM linea_test_productos WHERE idTest_linea = '" + id + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    conclusionFinal = mySqlDataReader["conclusionFinal"].ToString();

                    if (conclusionFinal == "PNT")
                    {
                        whereQuery = "AND (tipoPallet LIKE 'PNT' OR tipoPallet LIKE 'PN %' OR tipoPallet LIKE 'CH')";
                    }
                    else
                    {
                        whereQuery = "AND (tipoPallet LIKE '" + conclusionFinal + "%' OR tipoPallet LIKE 'CH')";
                    }

                    mySqlDataReader.Close();
                }
                else
                {
                    mySqlDataReader.Close();

                    query = "SELECT destinoFinal FROM mercancia_parcel WHERE idProducto = '" + id + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        conclusionFinal = mySqlDataReader["destinoFinal"].ToString();

                        if (conclusionFinal == "PNT")
                        {
                            whereQuery = "AND (tipoPallet LIKE 'PNT' OR tipoPallet LIKE 'PN %' OR tipoPallet LIKE 'CH')";
                        }
                        else
                        {
                            whereQuery = "AND (tipoPallet LIKE '" + conclusionFinal + "%' OR tipoPallet LIKE 'CH')";
                        }

                        mySqlDataReader.Close();
                    }
                }

                //whereQuery = "AND tipoPallet LIKE (SELECT conclusionFinal FROM linea_test_productos WHERE idTest_linea = " + id + ")";
            }

            //test.cargaComboBoxTestIris(cmbPalletDestino_destinoParcel, "AND tipoPallet != 'Especial'");
            test.cargaComboBoxTestIris(cmbPalletDestino_destinoParcel, whereQuery, cmmf);

            pnlDestinoParcel.Visible = true;
        }

        public SearchRMA(DataGridView dgv_incidencia_validar, DataGridViewCellEventArgs eDgvValidarIncidencia)
        {
            InitializeComponent();

            pnlBuscarCliente.Visible = true;

            this.dgv = dgv_incidencia_validar;
            this.eDgv = eDgvValidarIncidencia;
        }

        public SearchRMA(int idUsuario, DataGridView dgvTest, String rma, DataGridViewCellEventArgs e)
        {
            InitializeComponent();

            this.idUsuario = idUsuario;
            this.dgvTest = dgvTest;
            this.rma = rma;
            this.eDgv = e;

            cargaWoPortugal();

            pnlWoPortugal.Visible = true;
        }

        private void cargaRMAs(String whereQuery)
        {
            try
            {
                dgvRMAs_busquedaRMA.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String rma = "";
                query = "SELECT rma FROM pallet_lote INNER JOIN pallets ON pallet_lote.idPallet = pallets.idPallet " +
                                "WHERE tipoPallet = 'Pre test' AND Test = 0" + whereQuery + " AND Agencia = 'No' GROUP BY rma";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        rma = mySqlDataReader["rma"].ToString();
                        dgvRMAs_busquedaRMA.Rows.Add(rma);
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar el Data Grid de RMAs. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void cargaHojasDeRuta(String whereQuery)
        {
            try
            {
                dgvRMAs_busquedaRMA.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String hojaRuta = "";
                query = "SELECT identificador FROM hoja_ruta_especiales WHERE tipo != 'Sft-TVP' AND tipo != 'WOPortugal' " + whereQuery +
                    "GROUP BY identificador ORDER BY idRegistro DESC LIMIT 200";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        hojaRuta = mySqlDataReader["identificador"].ToString();
                        dgvRMAs_busquedaRMA.Rows.Add(hojaRuta);
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar el Data Grid de RMAs. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void btnCargarRMA_busquedaRMA_Click(object sender, EventArgs e)
        {
            cargarRMATest(tbRMA_busquedaRMA.Text);
        }

        private void cargarRMATest(String rmaCargar)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if(lblIdentificador_busquedaRMA.Text == "RMA:")
                {
                    query = "SELECT rma FROM cabeceras_rma WHERE rma = '" + rmaCargar + "'";
                }
                else
                {
                    query = "SELECT identificador FROM hoja_ruta_especiales WHERE identificador = '" + rmaCargar + "'";
                }

                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Close();
                    this.Cursor = Cursors.WaitCursor;

                    String rma = rmaCargar;
                    Test test = new Test();

                    if (!cmbRMA_test.Text.StartsWith("V") && !cmbRMA_test.Text.StartsWith("ND"))
                    {
                        test.actualizaDatosTest(dgvTest, cmbRMA_test.Text);
                    }

                    if (lblIdentificador_busquedaRMA.Text == "RMA:")
                    {
                        cmbRMA_test.Text = rma;
                        this.Close();

                        lblNDevolucion_test.Text = "N. Devolución:";

                        test.rellenarDataGridViewTest(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, cmbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "", 0, tbObservacionesOficina_test);
                    }
                    else
                    {
                        cmbRMA_test.Text = rma;
                        this.Close();

                        tbProveedor_test.Text = ""; tbMoPed_test.Text = ""; cmbFechaEntrega_test.Items.Clear(); tbObservaciones_test.Text = ""; tbNumCamion_test.Text = ""; tbDescripcion_test.Text = ""; lblNumTests_test.Text = "0/0";

                        tbDescripcion_test.BackColor = SystemColors.Control;
                        tbNumCamion_test.BackColor = SystemColors.Control;

                        lblNDevolucion_test.Text = "N. Documento:";

                        test.rellenaDgvTest_hojaRutaEspecial(cmbRMA_test, dgvTest, cmbFechaEntrega_test, tbProveedor_test, tbMoPed_test, tbNumCamion_test);
                    }
                }
                else
                {
                    mySqlDataReader.Close();

                    if(lblIdentificador_busquedaRMA.Text == "RMA:")
                    {
                        String whereQuery = " AND rma LIKE '%" + rmaCargar + "%'";
                        cargaRMAs(whereQuery);
                    }
                    else
                    {
                        String whereQuery = " AND identificador LIKE '%" + rmaCargar + "%'";
                        cargaHojasDeRuta(whereQuery);
                    }
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar el RMA",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void dgvRMAs_busquedaRMA_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            cargarRMATest(dgvRMAs_busquedaRMA.Rows[e.RowIndex].Cells["rma_busquedaRMA"].Value.ToString());
            /*
            try
            {
                String rma = dgvRMAs_busquedaRMA.Rows[e.RowIndex].Cells["rma_busquedaRMA"].Value.ToString();
                Test test = new Test();
                test.actualizaDatosTest(dgvTest, cmbRMA_test.Text);
                cmbRMA_test.Text = rma;
                test.rellenarDataGridViewTest(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, tbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "", 0);
                this.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar el RMA seleccionado. Por favor, contacte con FTP Computers",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            */
        }

        private void tbRMA_busquedaRMA_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                /*
                try
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    query = "SELECT rma FROM cabeceras_rma WHERE rma = '" + tbRMA_busquedaRMA.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Close();
                        String rma = tbRMA_busquedaRMA.Text;
                        Test test = new Test();
                        test.actualizaDatosTest(dgvTest, cmbRMA_test.Text);
                        cmbRMA_test.Text = rma;
                        this.Close();
                        test.rellenarDataGridViewTest(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, tbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, "", 0);
                    }
                    else
                    {
                        mySqlDataReader.Close();

                        String whereQuery = " AND rma LIKE '%" + tbRMA_busquedaRMA.Text + "%'";
                        cargaRMAs(whereQuery);
                    }
                }
                catch (Exception)
                {
                    MessageBox.Show("Ha ocurrido un error inesperado al cargar el RMA.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                }
                */

                cargarRMATest(tbRMA_busquedaRMA.Text);
            }
        }

        //___________________________________DESTINO PARCEL_______________________________________
        private void btnConfirmar_destinoParcel_Click(object sender, EventArgs e)
        {
            //Se llama así el comboBox pero puede ser o cmbPalletDestino_destinoParcel o cmbPallet_apartado
            if (cmbPalletDestino_destinoParcel.Text != "")
            {
                Test test = new Test();
                if (dgv.Name == "dgvParcel")
                {
                    test.mandaDestinoParcel(dgv, cmbIdentificador, eDgv, cmbPalletDestino_destinoParcel, cmbConclusionFinal_destinoParcel, idUsuario);
                }
                else
                {
                    test.reintegraApartado(dgv, cmbIdentificador, eDgv, idUsuario, cmbPalletDestino_destinoParcel);
                }

                this.Close();
            }
            else
            {
                MessageBox.Show("Es necesario especificar el pallet destino para confirmar.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }


        //______________________________________________________INSERT PARCEL______________________________________________________
        private void btnConfirmar_parcel_Click(object sender, EventArgs e)
        {
            int error = 0;

            String fechaEmail = "";
            String fechaEntrada = "";

            if(tbNombreCliente_parcel.Text == "")
            {
                error = 1; goto finConfirmarParcel;
            }

            if(lblFecha_parcel.Text == "Fecha email:")
            {
                fechaEmail = dtpEmail_parcel.Text;
            }
            else
            {
                fechaEntrada = dtpEmail_parcel.Text;
            }

            String albaran = tbAlbaran_parcel.Text;
            String referencia = tbReferencia_parcel.Text;
            String nSitelicon = tbSitelicon_parcel.Text;
            String nombreCliente = tbNombreCliente_parcel.Text;
            String autorizado = "", llegada = "";

            if (albaran != "" || referencia != "" || nSitelicon != "")
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if (cbNo_parcel.Checked)
                {
                    autorizado = "N";
                    llegada = "Si";
                }
                else
                {
                    autorizado = "S";
                    llegada = "No";
                }

                query = "SELECT numSitelicon FROM cabecera_parcel WHERE numSitelicon = '" + nSitelicon + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Close();

                    MessageBox.Show("El número de Sitelicon introducido ya existe.\n\nPor favor, antes de crear un envío de Parcel asegúrate de que no se ha creado ya en oficina.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    mySqlDataReader.Close();
                    query = "INSERT INTO cabecera_parcel (fechaEmail, fechaEntrada, albaran,  referencia, numSitelicon, nombreCliente, autorizado, llegada, cerrado, abonado) " +
                    "VALUES ('" + fechaEmail + "', '" + fechaEntrada + "', '" + albaran + "', '" + referencia + "', '" + nSitelicon + "', '" + nombreCliente + "', '" + autorizado + "', '" + llegada + "', 'No', 'No')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                "('" + idUsuario + "', 'Creado el parcel con num Sitelicon: " + nSitelicon + " y nombre cliente: " + nombreCliente + "', '" + DateTime.Now + "', 'Oficina')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    if (cbNo_parcel.Checked)
                    {
                        MessageBox.Show("Parcel introducido y validado con éxito.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show("Parcel introducido con éxito.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }

                    this.Close();
                }
            }
            else
            {
                MessageBox.Show("Es necesario introducir todos los campos.",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            finConfirmarParcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Por favor, que no se te ovlvide escribir el nombre del cliente, es importante.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }


        //______________________________________________________FUNCIONES COLORES______________________________________________________
        private void cmbPalletDestino_destinoParcel_DrawItem(object sender, DrawItemEventArgs e)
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
        private void cmbPalletDestino_destinoParcel_SelectedIndexChanged(object sender, EventArgs e)
        {
            index = cmbPalletDestino_destinoParcel.SelectedIndex;
            btnConfirmar_destinoParcel.Focus();

            if (cmbPalletDestino_destinoParcel.Text.Contains("Especial"))
            {
                lblConclusionFinal_destinoParcel.Visible = true;
                cmbConclusionFinal_destinoParcel.Visible = true;
            }
            else
            {
                lblConclusionFinal_destinoParcel.Visible = false;
                cmbConclusionFinal_destinoParcel.Visible = false;
            }
        }

        //_____________________________________________________________________________BUSCAR CLIENTE____________________________________________________________________________________________

        private void btnBuscar_buscarCliente_Click(object sender, EventArgs e)
        {
            try
            {
                dgvBuscarCliente.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT nombre FROM clientes WHERE nombre LIKE '%" + tbCliente_buscarCliente.Text + "%'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index;

                    while (mySqlDataReader.Read())
                    {
                        index = dgvBuscarCliente.Rows.Add();
                        dgvBuscarCliente.Rows[index].Cells["cliente_buscarCliente"].Value = mySqlDataReader["nombre"].ToString();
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

        private void dgvBuscarCliente_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if(e.RowIndex > 0)
            { 
                dgv.Rows[eDgv.RowIndex].Cells["cliente_incidenciaValidar"].Value = dgvBuscarCliente.Rows[e.RowIndex].Cells["cliente_buscarCliente"].Value.ToString();
                this.Close();
            }
        }

        private void cbSi_parcel_CheckedChanged(object sender, EventArgs e)
        {
            if(cbSi_parcel.Checked == true)
            {
                cbNo_parcel.Checked = false;
                lblFecha_parcel.Text = "Fecha email:";
            }
            else
            {
                cbNo_parcel.Checked = true;
                lblFecha_parcel.Text = "Fecha entrada:";
            }
        }

        private void cbNo_parcel_CheckedChanged(object sender, EventArgs e)
        {
            if (cbNo_parcel.Checked == true)
            {
                cbSi_parcel.Checked = false;
                lblFecha_parcel.Text = "Fecha entrada:";
            }
            else
            {
                cbSi_parcel.Checked = true;
                lblFecha_parcel.Text = "Fecha email:";
            }
        }

        //_________________________________________________________________________WO PORTUGAL_________________________________________________________________________

        private void cargaWoPortugal()
        {
            try
            {
                dgvBuscarCliente.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT identificador, nNumDoc FROM hoja_ruta_especiales WHERE rma = '" + rma + "' AND identificador LIKE 'WO%'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index;

                    while (mySqlDataReader.Read())
                    {
                        index = dgvWoPortugal.Rows.Add();
                        dgvWoPortugal.Rows[index].Cells["wo_woPortugal"].Value = mySqlDataReader["identificador"].ToString();
                        dgvWoPortugal.Rows[index].Cells["referencia_woPortugal"].Value = mySqlDataReader["nNumDoc"].ToString();
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar los WO no asignados.\n\nPor favor, contacte con FTP Computers.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void dgvWoPortugal_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                try
                {
                    if (dgvTest.Rows[eDgv.RowIndex].Cells["woPortugal_test"].Value.ToString() != "")
                    {
                        MessageBox.Show("Esta línea ya contiene un WO, no puedes asignar otro WO.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                catch (NullReferenceException)
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    query = "UPDATE lineas_rma SET woPortugal = '" + dgvWoPortugal.Rows[e.RowIndex].Cells["wo_woPortugal"].Value.ToString() + "' " +
                        "WHERE idLineas_rma = '" + dgvTest.Rows[eDgv.RowIndex].Cells["id_test"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "DELETE FROM hoja_ruta_especiales WHERE identificador = '" + dgvWoPortugal.Rows[e.RowIndex].Cells["wo_woPortugal"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                        "('" + idUsuario + "', 'Asociado el WO: " + dgvWoPortugal.Rows[e.RowIndex].Cells["wo_woPortugal"].Value.ToString() + " al artículo del RMA: " +
                        rma + ", con id: " + dgvTest.Rows[eDgv.RowIndex].Cells["id_test"].Value.ToString() + " y referencia: " + dgvTest.Rows[eDgv.RowIndex].Cells["refProducto_test"].Value.ToString() + "', " +
                        "'" + DateTime.Now + "', 'Test')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    dgvTest.Rows[eDgv.RowIndex].Cells["woPortugal_test"].Value = dgvWoPortugal.Rows[e.RowIndex].Cells["wo_woPortugal"].Value.ToString();

                    MessageBox.Show("WO asociado correctamente.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    this.Close();
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al intentar asociar el WO con la línea del RMA seleccionada.\n\nPor favor, contacte con FTP Computers.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }
    }
}
