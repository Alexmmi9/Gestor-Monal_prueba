using Gestor_Monal.controller;
using Gestor_Monal_prueba.controller;
using Gestor_Monal_prueba.utilities;
using MySql.Data.MySqlClient;
using System;
using System.Drawing;
using System.Windows.Forms;

namespace Gestor_Monal.view
{
    public partial class InsertLineaTest : Form
    {
        private DataGridView dgv;
        private DataGridView dgvTest;
        private Label lblTests;
        private int idUser;
        private String rmaInsertar, pallet;

        //Variables de conexion.
        private MySqlConnection mySqlConection = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;
        private MySqlDataReader mySqlDataReader;

        public InsertLineaTest(DataGridView dgv, Label lblTests, int idUser, String rma)
        {
            this.dgv = dgv;
            this.lblTests = lblTests;
            this.idUser = idUser;
            this.rmaInsertar = rma;
            InitializeComponent();

            pnlInsertarLinea.Visible = true;

            if (dgv.SelectedRows.Count > 0 && !rma.StartsWith("V") && !rma.StartsWith("ND"))
            {
                tbUnidades_addLineaTest.Enabled = false;
            }
            else
            {
                tbUnidades_addLineaTest.Enabled = true;
            }
        }

        private Boolean agrupado;

        public InsertLineaTest(DataGridView dgv, Label lblTests, int idUser, String rma, String pallet, Boolean agrupado)
        {
            this.dgv = dgv;
            this.lblTests = lblTests;
            this.idUser = idUser;
            this.rmaInsertar = rma;
            this.pallet = pallet;
            this.agrupado = agrupado;
            InitializeComponent();

            pnlInsertarLinea.Visible = true;

            if (dgv.SelectedRows.Count > 0 && !rma.StartsWith("V") && !rma.StartsWith("ND"))
            {
                tbUnidades_addLineaTest.Enabled = false;
            }
            else
            {
                tbUnidades_addLineaTest.Enabled = true;
            }
        }

        public InsertLineaTest(DataGridView dgvTest, String fecha, String cliente, String rma, int idUser, int tipo)
        {
            this.dgvTest = dgvTest;
            this.idUser = idUser;
            InitializeComponent();

            pnlMercanciaNoSeb.Visible = true;

            inicializaMercanciaNoSeb(fecha, cliente, rma, tipo);
        }

        private DataGridView dgvConsultarTest;
        public InsertLineaTest(DataGridView dgvConsultarTest)
        {
            InitializeComponent();

            this.dgvConsultarTest = dgvConsultarTest;

            pnlTotalDestinos.Visible = true;

            calcularTotalDestinos();
        }

        public InsertLineaTest(int idUser, int tipo)
        {
            InitializeComponent();

            this.idUser = idUser;

            //Tipo = 1 para añadir referencias al maestro
            //Tipo = 2 para cambiar familias de una referencia
            if(tipo == 1)
            {
                pnlAddReferenciaMaestro.Visible = true;
                cargaFamiliasAdMaestro();
            }
            else
            {
                pnlCambiarFamilia.Visible = true;
                cargaFamilias();
            }
        }

        public InsertLineaTest(DataGridView dgv, int idUsuario)
        {
            InitializeComponent();

            this.idUser = idUsuario;
            this.dgv = dgv;

            tbNumCamion_cambiarNombreCamion.Text = dgv.SelectedRows[0].Cells["nCamion_consultarCamion"].Value.ToString();
            tbNombreCamion_cambiarNombreCamion.Text = dgv.SelectedRows[0].Cells["nombreCamion_consultarCamion"].Value.ToString();

            inicializaTipoEnvio(dgv.SelectedRows[0].Cells["tipoEnvio_consultarCamion"].Value.ToString());

            pnlCambiarNombreCamion.Visible = true;
        }

        private void btnConfirmar_addLineaTest_Click(object sender, EventArgs e)
        {
            int error = 0;
            String rma = "";
            String terminacion = "vo";
            String campoReferencia = "referencia_vo";

            if(dgv.Name == "dgvAcer")
            {
                addLineaAcer(); 
            }
            else 
            {
                if (dgv.Name == "dgvTest")
                {
                    terminacion = "test";
                    campoReferencia = "refProducto_test";
                }

                String[] testsRealizados = lblTests.Text.ToString().Split('/');
                int testTotales = int.Parse(testsRealizados[1]) + 1;

                try
                {
                    if (tbReferencia_addLineaTest.Text == "" || cmbCmmf_addLineaTest.Text == "")
                    {
                        error = 1; goto finConfirmar;
                    }
                    else
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        String query = "SELECT idRef_cmmf FROM ref_cmmf_fam WHERE referenciaProducto = '" + tbReferencia_addLineaTest.Text + "' " +
                            "AND cmmf = '" + cmbCmmf_addLineaTest.Text + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (!mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Close();
                            error = 2; goto finConfirmar;
                        }
                        mySqlDataReader.Close();

                        if (dgv.Name == "dgvRoturas" || dgv.Name == "dgvDtc")
                        {
                            error = -2; goto finConfirmar;
                        }

                        String idLinea = "";
                        String numPedido = "";
                        Boolean delete = true;

                        if ((rmaInsertar.StartsWith("V") || rmaInsertar.StartsWith("ND")) && dgv.Name == "dgvTest")
                        {
                            numPedido = dgv.SelectedRows[0].Cells["cmmf_test"].Value.ToString();
                            rma = dgv.SelectedRows[0].Cells["cmmf_test"].Value.ToString();

                            foreach (DataGridViewRow row in dgv.SelectedRows)
                            {
                                if (row.Cells["cmmf_test"].Value.ToString().StartsWith("1826"))
                                {
                                    delete = false;
                                }
                            }
                        }
                        else
                        {
                            idLinea = dgv.Rows[0].Cells["id_" + terminacion].Value.ToString();

                            //Recogemos el rma al que pertenece la primera línea del dgv, por si acaso han cambiado el rma en el textBox
                            //de arriba de test asegurarnos de que cogemos el rma correcto
                            query = "SELECT NPedido, rma FROM lineas_rma WHERE idLineas_rma = '" + idLinea + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                numPedido = mySqlDataReader["NPedido"].ToString();
                                rma = mySqlDataReader["rma"].ToString();
                            }
                            mySqlDataReader.Close();
                        }

                        if (dgv.SelectedRows.Count > 0 && delete)
                        {
                            int index = 0;
                            Boolean salir = false;
                            foreach (DataGridViewRow row in dgv.SelectedRows)
                            {
                                if (rmaInsertar.StartsWith("V") || rmaInsertar.StartsWith("ND"))
                                {
                                    index = row.Index;
                                    do
                                    {
                                        index--;
                                        if (dgv.Rows[index].Cells["cmmf_test"].Value.ToString().StartsWith("1826"))
                                        {
                                            rma = dgv.Rows[index].Cells["cmmf_test"].Value.ToString();
                                            numPedido = dgv.Rows[index].Cells["cmmf_test"].Value.ToString();
                                            salir = true;
                                        }

                                    } while (!salir);
                                }

                                agregarLinea(numPedido, rma, testTotales, testsRealizados, row.Cells["id_" + terminacion].Value.ToString(), rmaInsertar);

                                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                "('" + idUser + "', 'Remplazada la línea con CMMF:" + row.Cells["cmmf_" + terminacion].Value.ToString() + ", Ref: " + row.Cells[campoReferencia].Value.ToString() + " " +
                                "por el nuevo CMMF: " + cmbCmmf_addLineaTest.Text + " y la nueva Ref: " + tbReferencia_addLineaTest.Text + " en el RMA: " + rma + "', '" + DateTime.Now + "', 'Test')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                        }
                        else
                        {
                            for (int i = 0; i < int.Parse(tbUnidades_addLineaTest.Text); i++)
                            {
                                agregarLinea(numPedido, rma, testTotales, testsRealizados, "", rmaInsertar);
                            }

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                "('" + idUser + "', 'Agregadas " + tbUnidades_addLineaTest.Text + "ud con CMMF: " + cmbCmmf_addLineaTest.Text + " y " +
                                "Ref: " + tbReferencia_addLineaTest.Text + " al RMA: " + rma + "', '" + DateTime.Now + "', 'Test')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                    }

                //Control de errores
                finConfirmar:
                    switch (error)
                    {
                        case 0:
                            this.Dispose();
                            break;

                        case 1:
                            MessageBox.Show("Es necesario introducir todos los campos.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;
                        case 2:
                            MessageBox.Show("No coinciden la referencia y el cmmf especificados, revisa los datos introducidos antes de confirmar.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;
                        case -2:
                            agregarLineaRoturas();
                            break;
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ha ocurrido un error al añadir una nueva línea al test. Por favor, contacte con FTP Computers.\n\nError: " + ex,
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                }
            }
        }

        private void addLineaAcer()
        {
            int error = 0, index = 0;
            String[] testsRealizados = lblTests.Text.ToString().Split('/');
            int testTotales = int.Parse(testsRealizados[1]) + 1;
            String idArticulo = "";

            try
            {
                if (tbReferencia_addLineaTest.Text == "" || cmbCmmf_addLineaTest.Text == "")
                {
                    error = 1; goto finConfirmar;
                }
                else
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    //Comprobamos si existe la relación de referencia con CMMF en la BBDD
                    String query = "SELECT idRef_cmmf FROM ref_cmmf_fam WHERE referenciaProducto = '" + tbReferencia_addLineaTest.Text + "' " +
                        "AND cmmf = '" + cmbCmmf_addLineaTest.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (!mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Close();
                        error = 2; goto finConfirmar;
                    }
                    mySqlDataReader.Close();

                    //Cargamos la descripción del artículo
                    String descripcion = "";

                    query = "SELECT descripcion FROM lineas_rma WHERE CMMF = '" + cmbCmmf_addLineaTest.Text + "' LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        descripcion = mySqlDataReader["descripcion"].ToString();
                    }
                    mySqlDataReader.Close();

                    //Sacamos el id del siguiente artículo correspondiente
                    query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        idArticulo = mySqlDataReader["idLineas_rma"].ToString();
                        Utiles utiles = new Utiles();
                        idArticulo = utiles.calculaUltimoDigitoCodigo(idArticulo);
                    }
                    else
                    {
                        idArticulo = "8410000000016";
                    }
                    mySqlDataReader.Close();
                    
                    query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, referencia, descripcion, udPedido, codFamilia, llegada) VALUES " +
                        "('" + idArticulo + "', '" + rmaInsertar.Split('¿')[0] + "', '" + rmaInsertar.Split('¿')[0] + "', '" + cmbCmmf_addLineaTest.Text + "', '" + tbReferencia_addLineaTest.Text + "', '" + descripcion + "', '1', " +
                        "(SELECT codigoSubFamilia FROM ref_cmmf_fam WHERE cmmf = '" + cmbCmmf_addLineaTest.Text + "' AND referenciaProducto = '" + tbReferencia_addLineaTest.Text + "'), 'Insertada')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "INSERT INTO lineas_acer (idLineasAcer, referencia, unidades, pallet, rma) VALUES " +
                        "('" + idArticulo + "', '" + tbReferencia_addLineaTest.Text + "', '0', '" + rmaInsertar.Split('¿')[1] + "', '" + rmaInsertar.Split('¿')[0] + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                    
                    index = dgv.Rows.Add();

                    dgv.Rows[index].Cells["contador_acer"].Value = (int.Parse(dgv.Rows[(index-1)].Cells["contador_acer"].Value.ToString()) + 1);
                    dgv.Rows[index].Cells["referencia_acer"].Value = tbReferencia_addLineaTest.Text;
                    dgv.Rows[index].Cells["unidades_acer"].Value = "0";
                    dgv.Rows[index].Cells["unidadesPunteadas_acer"].Value = "0";

                    foreach(DataGridViewCell cell in dgv.Rows[index].Cells)
                    {
                        cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                        cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                    }

                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                        "('" + idUser + "', 'Agregada la línea con Ref: " + tbReferencia_addLineaTest.Text + " al " +
                        "RMA de Acer: " + rmaInsertar.Split('¿')[0] + " y pallet: " + rmaInsertar.Split('¿')[1] + "', '" + DateTime.Now + "', 'Test')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                    
                }

            //Control de errores
            finConfirmar:
                switch (error)
                {
                    case 0:
                        this.Dispose();
                        break;

                    case 1:
                        MessageBox.Show("Es necesario introducir todos los campos.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("No coinciden la referencia y el cmmf especificados, revisa los datos introducidos antes de confirmar.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al añadir una nueva línea al test. Por favor, contacte con FTP Computers.\n\nError: " + ex,
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void agregarLinea(String numPedido, String rma, int testTotales, String[] testsRealizados, String idLineaEliminada, String rmaInsertar)
        {
            String terminacion = "vo";
            String campoReferencia = "referencia_vo";
            String campoObservaciones = "observaciones_vo";

            if(dgv.Name == "dgvTest")
            {
                terminacion = "test";
                campoReferencia = "refProducto_test";
                campoObservaciones = "observ_test";
            }

            //Buscamos el último id para calcular su código de barras nuevo
            String query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            String idArticulo = "";

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                idArticulo = mySqlDataReader["idLineas_rma"].ToString();
                Utiles utiles = new Utiles();
                idArticulo = utiles.calculaUltimoDigitoCodigo(idArticulo);
            }
            else
            {
                idArticulo = "8410000000016";
            }
            mySqlDataReader.Close();

            //Sacamos la descripción dado un CMMF para no mostrar siempre INCIDENCIA TEST
            String descripcion = "INCIDENCIA TEST";

            query = "SELECT descripcion FROM lineas_rma WHERE CMMF = '" + cmbCmmf_addLineaTest.Text + "' LIMIT 1";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                descripcion = mySqlDataReader["descripcion"].ToString();
            }
            mySqlDataReader.Close();

            query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, referencia, descripcion, udPedido, codFamilia, llegada) VALUES " +
                "('" + idArticulo + "', '" + numPedido + "', '" + rma + "', '" + cmbCmmf_addLineaTest.Text + "', '" + tbReferencia_addLineaTest.Text + "', '" + descripcion + "', '1', " +
                "(SELECT codigoSubFamilia FROM ref_cmmf_fam WHERE cmmf = '" + cmbCmmf_addLineaTest.Text + "' AND referenciaProducto = '" + tbReferencia_addLineaTest.Text + "'), 'Insertada')";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            query = "UPDATE cabeceras_rma " +
                "SET udTotalesPedido = udTotalesPedido + 1 " +
                "WHERE cabeceras_rma.rma = '" + rma + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            String familiaCompleta = "";

            query = "SELECT codigoFamilia, nombreFamilia FROM ref_cmmf_fam " +
                "INNER JOIN familias ON ref_cmmf_fam.codigoFamilia = familias.idFamilia " +
                "WHERE cmmf = '" + cmbCmmf_addLineaTest.Text + "' AND referenciaProducto = '" + tbReferencia_addLineaTest.Text + "' ";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                familiaCompleta = mySqlDataReader["codigoFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString();
            }
            mySqlDataReader.Close();

            //Insertamos la línea en el dgv
            int index = dgv.Rows.Add();

            dgv.Rows[index].Cells["id_" + terminacion].Value = idArticulo;
            dgv.Rows[index].Cells[campoReferencia].Value = tbReferencia_addLineaTest.Text;
            dgv.Rows[index].Cells["cmmf_" + terminacion].Value = cmbCmmf_addLineaTest.Text;

            if(dgv.Name == "dgvTest")
            {
                dgv.Rows[index].Cells["descripcion_test"].Value = descripcion;
                dgv.Rows[index].Cells["unidadesTotales_test"].Value = "1";
                dgv.Rows[index].Cells["contador_test"].Value = testTotales;
            }

            dgv.Rows[index].Cells["familia_" + terminacion].Value = familiaCompleta;
            dgv.Rows[index].Cells["fechaCompra_" + terminacion].Value = "N";
            dgv.Rows[index].Cells["unidades_" + terminacion].Value = "1";
            
            lblTests.Text = testsRealizados[0] + "/" + testTotales;

            testTotales++;

            foreach (DataGridViewCell cell in dgv.Rows[index].Cells)
            {
                //Si la columna es la del botón de realizar el test pondrá los colores distintos
                if (cell.ColumnIndex == dgv.Columns["test_" + terminacion].Index)
                {
                    cell.Style.BackColor = Color.Red;
                    cell.Style.SelectionBackColor = Color.Salmon;
                }
                else
                {
                    cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                    cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                }
            }

            if (idLineaEliminada != "")
            {
                query = "UPDATE linea_test_productos SET observaciones = '" + idArticulo + "' WHERE idTest_linea = '" + idLineaEliminada + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                int posFilaEliminada = 0;

                for(int j = 0; j < dgv.RowCount; j++)
                {
                    try
                    {
                        if (dgv.Rows[j].Cells["id_" + terminacion].Value.ToString() == idLineaEliminada)
                        {
                            dgv.Rows[j].Cells["palletDestino_" + terminacion].Value = "Eliminado";
                            dgv.Rows[j].Cells[campoObservaciones].Value = idArticulo;
                            break;
                        }
                    }
                    catch (NullReferenceException) {}
                }

                int tope = dgv.RowCount;

                if(dgv.Name == "dgvAmznMkp_vo")
                {
                    tope--;
                }

                for (int j = 0; j < tope; j++)
                {
                    try
                    {
                        if (dgv.Rows[j].Cells["id_" + terminacion].Value.ToString() == idLineaEliminada)
                        {
                            posFilaEliminada = j;
                        }
                    }
                    catch (NullReferenceException) { }

                    try
                    {
                        if (dgv.Rows[j].Cells["id_" + terminacion].Value.ToString() == idArticulo)
                        {
                            DataGridViewRow row = dgv.Rows[j];
                            dgv.Rows.RemoveAt(j);
                            dgv.Rows.Insert(posFilaEliminada + 1, row);
                        }
                    }
                    catch (NullReferenceException) { }   
                }
            }
            else if (rmaInsertar.StartsWith("V") || rmaInsertar.StartsWith("ND"))
            {
                DataGridViewRow row = dgv.Rows[index];
                dgv.Rows.RemoveAt(index);
                dgv.Rows.Insert(dgv.SelectedRows[0].Index + 1, row);
            }
            
        }

        private void agregarLineaRoturas()
        {
            String sufijo = "roturas";

            if(dgv.Name == "dgvDtc")
            {
                sufijo = "dtc";
            }

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String descripcion = "";

                String query = "SELECT descripcion FROM lineas_rma WHERE CMMF = '" + cmbCmmf_addLineaTest.Text + "' LIMIT 1";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    descripcion = mySqlDataReader["descripcion"].ToString();
                }
                mySqlDataReader.Close();

                for(int i = 0; i < int.Parse(tbUnidades_addLineaTest.Text); i++)
                {
                    //Buscamos el último id para calcular su código de barras nuevo
                    query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    String idArticulo = "";

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        idArticulo = mySqlDataReader["idLineas_rma"].ToString();
                        Utiles utiles = new Utiles();
                        idArticulo = utiles.calculaUltimoDigitoCodigo(idArticulo);
                    }
                    mySqlDataReader.Close();

                    query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, referencia, descripcion, udPedido, codFamilia, llegada) VALUES " +
                        "('" + idArticulo + "', '" + rmaInsertar + "', '" + rmaInsertar + "', '" + cmbCmmf_addLineaTest.Text + "', '" + tbReferencia_addLineaTest.Text + "', '" + descripcion + "', '1', " +
                        "(SELECT codigoSubFamilia FROM ref_cmmf_fam WHERE cmmf = '" + cmbCmmf_addLineaTest.Text + "' AND referenciaProducto = '" + tbReferencia_addLineaTest.Text + "'), 'Insertada')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "INSERT INTO lineas_roturas (idLineasRoturas, cmmf, referencia, descripcion, nombrePallet, rma, estado) " +
                        "VALUES ('" + idArticulo + "', '" + cmbCmmf_addLineaTest.Text + "', '" + tbReferencia_addLineaTest.Text + "', '" + descripcion + "', " +
                        "'" + pallet + "', '" + rmaInsertar + "', 'Insertada')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    if (!agrupado)
                    {
                        int index = dgv.Rows.Add();

                        dgv.Rows[index].Cells["id_" + sufijo].Value = idArticulo;
                        dgv.Rows[index].Cells["contador_" + sufijo].Value = (dgv.RowCount + 1);
                        dgv.Rows[index].Cells["cmmf_" + sufijo].Value = cmbCmmf_addLineaTest.Text;
                        dgv.Rows[index].Cells["referencia_" + sufijo].Value = tbReferencia_addLineaTest.Text;
                        dgv.Rows[index].Cells["descripcion_" + sufijo].Value = descripcion;

                        foreach (DataGridViewCell cell in dgv.Rows[index].Cells)
                        {
                            if (cell != dgv.Rows[index].Cells["test_" + sufijo])
                            {
                                cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                                cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                            }
                            else
                            {
                                cell.Style.BackColor = Color.Red;
                                cell.Style.SelectionBackColor = Color.Salmon;
                            }
                        }
                    }
                }

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUser + "', 'Agregadas " + tbUnidades_addLineaTest.Text + "ud con CMMF: " + cmbCmmf_addLineaTest.Text + " y " +
                    "Ref: " + tbReferencia_addLineaTest.Text + " al RMA: " + rmaInsertar + "', '" + DateTime.Now + "', 'Test')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                if (agrupado)
                {
                    int index = dgv.Rows.Add();

                    dgv.Rows[index].Cells["id_" + sufijo].Value = "0";
                    dgv.Rows[index].Cells["contador_" + sufijo].Value = (dgv.RowCount + 1);
                    dgv.Rows[index].Cells["cmmf_" + sufijo].Value = cmbCmmf_addLineaTest.Text;
                    dgv.Rows[index].Cells["referencia_" + sufijo].Value = tbReferencia_addLineaTest.Text;
                    dgv.Rows[index].Cells["descripcion_" + sufijo].Value = descripcion;
                    dgv.Rows[index].Cells["unidades_" + sufijo].Value = 1;
                    dgv.Rows[index].Cells["unidadesTotales_" + sufijo].Value = tbUnidades_addLineaTest.Text;

                    foreach (DataGridViewCell cell in dgv.Rows[index].Cells)
                    {
                        if (cell != dgv.Rows[index].Cells["test_" + sufijo])
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                        }
                        else
                        {
                            cell.Style.BackColor = Color.Red;
                            cell.Style.SelectionBackColor = Color.Salmon;
                        }
                    }
                }

                lblTests.Text = lblTests.Text.Split('/')[0] + "/" + (int.Parse(lblTests.Text.Split('/')[1]) + int.Parse(tbUnidades_addLineaTest.Text));

                MessageBox.Show("Líneas agregadas con exito.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al añadir una nueva línea al test. Por favor, contacte con FTP Computers.\n\nError: " + ex,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void btnCargarCMMF_addLineaTest_Click(object sender, EventArgs e)
        {
            buscarRMA();
        }

        private void tbReferencia_addLineaTest_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                buscarRMA();
            }
        }

        private void cmbCmmf_addLineaTest_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                buscarRMA();
            }
        }

        public void buscarRMA()
        {
            cmbCmmf_addLineaTest.Items.Clear();
            
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String referencia = tbReferencia_addLineaTest.Text;
            String cmmf = cmbCmmf_addLineaTest.Text;

            if(referencia != "")
            {
                cmbCmmf_addLineaTest.Text = "";

                String query = "SELECT cmmf FROM ref_cmmf_fam WHERE referenciaProducto = '" + referencia + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int cont = 0;

                    while (mySqlDataReader.Read())
                    {
                        cmmf = mySqlDataReader["cmmf"].ToString();
                        cmbCmmf_addLineaTest.Items.Add(cmmf);
                        cont++;
                    }

                    if(cont == 1)
                    {
                        cmbCmmf_addLineaTest.SelectedIndex = 0;
                    }

                    if(dgv.Name != "dgvAcer")
                    {
                        lblUnidades_addLineaTest.Visible = true;
                        tbUnidades_addLineaTest.Visible = true;
                        tbUnidades_addLineaTest.Text = "1";
                    }
                }
                else
                {
                    MessageBox.Show("No hay ningún CMMF asociado a esta referencia.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }

                 
            }
            else if (cmmf != "")
            {
                String query = "SELECT referenciaProducto FROM ref_cmmf_fam WHERE cmmf = '" + cmmf + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    
                    referencia = mySqlDataReader["referenciaProducto"].ToString();
                    tbReferencia_addLineaTest.Text = referencia;
                    
                    if(dgv.Name != "dgvAcer")
                    {
                        lblUnidades_addLineaTest.Visible = true;
                        tbUnidades_addLineaTest.Visible = true;
                        tbUnidades_addLineaTest.Text = "1";
                    }
                }
                else
                {
                    MessageBox.Show("No hay ninguna referencia asociada a este CMMF.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            mySqlDataReader.Close();
        }

        //---------------------------------------------MERCANCÍA NO SEB-------------------------------------------------------------
    
        private void inicializaMercanciaNoSeb(String fecha, String cliente, String rma, int tipo)
        {
            tbFecha_noSeb.Text = fecha;
            tbCliente_noSeb.Text = cliente;
            tbRma_noSeb.Text = rma;

            //Tipo = 2 cuándo es sobrante y Tipo = 1 cuándo es a remplazar
            if(tipo == 2)
            {
                tbEnLugarDe_noSeb.Visible = false;
                lblEnLugarDe_noSeb.Visible = false;
                cbSobrante_noSeb.Visible = true;
                lblSobrante_noSeb.Visible = true;
            }
            else
            {
                tbEnLugarDe_noSeb.Visible = true;
                lblEnLugarDe_noSeb.Visible = true;
                cbSobrante_noSeb.Visible = false;
                lblSobrante_noSeb.Visible = false;

                String terminacion = "vo";
                if(dgvTest.Name == "dgvTest")
                {
                    terminacion = "test";
                }

                tbEnLugarDe_noSeb.Text = dgvTest.SelectedRows[0].Cells["id_" + terminacion].Value.ToString();
            }
        }

        private void btnConfirmar_noSeb_Click(object sender, EventArgs e)
        {
            String estado = "";
            String movimiento = "";
            String idNoSeb = "";

            String terminacion = "vo", campoObservaciones = "observaciones_vo", campoReferencia = "referencia_vo";
            if(dgvTest.Name == "dgvTest")
            {
                terminacion = "test";
                campoObservaciones = "observ_test";
                campoReferencia = "refProducto_test";
            }

            if(cbSobrante_noSeb.Visible == true)
            {
                estado = "SOBRANTE";
            }
            else
            {
                estado = "EN LUGAR DE " + tbEnLugarDe_noSeb.Text;
            }

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "INSERT INTO mercancia_no_seb (fecha, cliente, rma, mercancia, bultos, estado, tratado, idUser) VALUES " +
                "('" + tbFecha_noSeb.Text + "', '" + tbCliente_noSeb.Text + "', '" + tbRma_noSeb.Text + "', '" + tbMercancia_noSeb.Text + "', '" + tbBultos_noSeb.Text + "', '" + estado + "', 'Test', '" + idUser + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                if (cbSobrante_noSeb.Visible == false)
                {
                    dgvTest.SelectedRows[0].Cells[campoObservaciones].Value = "REEMPLAZADA NO SEB";

                    foreach (DataGridViewCell cell in dgvTest.SelectedRows[0].Cells)
                    {
                        cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                        cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                    }

                    query = "UPDATE lineas_rma SET llegada = 'Incidencia' WHERE idLineas_rma = '" + dgvTest.SelectedRows[0].Cells["id_" + terminacion].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    String id = dgvTest.SelectedRows[0].Cells["id_" + terminacion].Value.ToString();
                    String cmmf = dgvTest.SelectedRows[0].Cells["cmmf_" + terminacion].Value.ToString();
                    String referencia = dgvTest.SelectedRows[0].Cells[campoReferencia].Value.ToString();
                    String idFamilia = dgvTest.SelectedRows[0].Cells["familia_" + terminacion].Value.ToString().Split(',')[0];

                    query = "SELECT idTest_linea FROM linea_test_productos WHERE idTest_linea = '" + id + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        query = "UPDATE linea_test_productos SET observaciones = 'REEMPLAZADA NO SEB', " +
                            "idUser = '" + idUser + "', diaTest = '" + DateTime.Today.ToString("d") + "', fechaTest = '" +  DateTime.Now.ToString("yyyy-MM-dd") + "', idPallet = '1' WHERE idTest_linea = '" + id + "'";
                    }
                    else
                    {
                        query = "INSERT INTO linea_test_productos (idTest_linea, cmmf, referenciaProductoTest, idFamilia, " +
                        "idPallet, observaciones, idUser, rma, diaTest) VALUES " +
                        "('" + id + "', '" + cmmf + "', '" + referencia + "', '" + idFamilia + "', " +
                        "'1', 'REEMPLAZADA NO SEB', '" + idUser + "', '" + tbRma_noSeb.Text + "', '" + DateTime.Today.ToString("d") + "')";
                    }
                    mySqlDataReader.Close();
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    idNoSeb = id;

                    movimiento = "Remplazado el artículo con CMMF: " + cmmf + " y Ref: " + referencia + " en el RMA: " + tbRma_noSeb.Text + " " +
                        "por la siguiente mercancía NO SEB: " + tbMercancia_noSeb.Text;
                }
                else
                {
                    int index = 0;

                    query = "SELECT idTest_linea FROM linea_test_productos WHERE idTest_linea < 999999 ORDER BY idTest_linea DESC LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    int idProducto = 0;
                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        idProducto = int.Parse(mySqlDataReader["idTest_linea"].ToString()) + 1;
                    }
                    else
                    {
                        idProducto = 100001;
                    }
                    mySqlDataReader.Close();

                    query = "INSERT INTO linea_test_productos (idTest_linea, cmmf, referenciaProductoTest, idFamilia, " +
                       "idPallet, observaciones, idUser, rma, diaTest) VALUES " +
                       "('" + idProducto + "', '', '', '53', " +
                       "'0', 'SOBRANTE NO SEB', '" + idUser + "', '" + tbRma_noSeb.Text + "', '" + tbFecha_noSeb.Text + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "UPDATE cabeceras_rma SET udTotalesPedido = (udTotalesPedido + 1) WHERE rma = '" + tbRma_noSeb.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    index = dgvTest.Rows.Add();

                    dgvTest.Rows[index].Cells[campoObservaciones].Value = "SOBRANTE NO SEB";
                    dgvTest.Rows[index].Cells["id_" + terminacion].Value = idProducto;
                    dgvTest.Rows[index].Cells["familia_" + terminacion].Value = "53. Sin test iris";
                    dgvTest.Rows[index].Cells["fechaCompra_" + terminacion].Value = "N";

                    foreach (DataGridViewCell cell in dgvTest.Rows[index].Cells)
                    {
                        cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                        cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                    }

                    idNoSeb = idProducto.ToString();

                    movimiento = "Agregada como sobrante NO SEB la mercancía: " + tbMercancia_noSeb.Text + " al RMA: " + tbRma_noSeb.Text;
                }

                Test test = new Test();
                test.insertHistorialArticulosHora(DateTime.Today, "noSeb", idUser, 1);

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUser + "', '" + movimiento + "', '" + DateTime.Now + "', 'Test')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "UPDATE mercancia_no_seb SET idLineaTest = '" + idNoSeb + "' WHERE idMercancia = (SELECT idMercancia FROM mercancia_no_seb ORDER BY idMercancia DESC LIMIT 1)";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                String nombrePdf = tbMercancia_noSeb.Text;

                if(nombrePdf.Length > 8)
                {
                    nombrePdf = nombrePdf.Substring(0, 8);
                }

                /*
                GeneraPDF generaPDF = new GeneraPDF();
                generaPDF.generaCartelaNoSeb("NoSeb_" + nombrePdf + DateTime.Now.ToString("dd-MM"), tbBultos_noSeb.Text, tbRma_noSeb.Text, tbMercancia_noSeb.Text, tbCliente_noSeb.Text);
                */
            }
            catch (Exception) 
            {
                MessageBox.Show("Ha ocurrido un error inesperado al insertar la mercancía no Seb.\nPor favor, contacte con FTP Computers.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                this.Dispose();
            }
        }

        //____________________________________________________TOTAL DESTINOS______________________________________________________________

        private void btnBuscar_totalDestinos_Click(object sender, EventArgs e)
        {
            calcularTotalDestinos();
        }

        private void calcularTotalDestinos()
        {
            dgvTotalDestinos.Rows.Clear();

            String[] destinos = { "CH", "C", "PN", "PBT", "PA", "PPA", "ST" };
            String[] conclusiones = { "CH3", "R3", "R4", "PNT", "4", "PBT", "PA", "PPA", "ST" };

            String cell = "";
            String value = "";
            String conclusionCelda = "";
            int cont = 0;

            int unidadesTotales = 0, unidades = 0, index;

            if (tbReferencia_totalDestinos.Text != "")
            {
                cell = "referencia_consultarTest";
                value = tbReferencia_totalDestinos.Text;
            }
            else if (tbCMMF_totalDestinos.Text != "")
            {
                cell = "cmmf_consultarTest";
                value = tbCMMF_totalDestinos.Text;
            }
            else
            {
                cell = "Nada";
            }

            foreach (String conclusion in conclusiones)
            {
                if (conclusion != "R4" && conclusion != "PBT")
                {
                    unidades = 0;
                }

                foreach (DataGridViewRow row in dgvConsultarTest.Rows)
                {
                    try{
                        conclusionCelda = row.Cells["conclusion_consultarTest"].Value.ToString().Split('-')[0];
                        if (cell == "Nada")
                        {
                            if(conclusion == "CH3" && (conclusionCelda == "CH" || conclusionCelda == "CH3"))
                            {
                                unidadesTotales += int.Parse(row.Cells["unidades_consultarTest"].Value.ToString());
                                unidades += int.Parse(row.Cells["unidades_consultarTest"].Value.ToString());
                            }
                            else if (conclusion == conclusionCelda)
                            {
                                unidadesTotales += int.Parse(row.Cells["unidades_consultarTest"].Value.ToString());
                                unidades += int.Parse(row.Cells["unidades_consultarTest"].Value.ToString());
                            }
                        }
                        else if (row.Cells[cell].Value.ToString() == value && conclusion == conclusionCelda)
                        {
                            unidadesTotales += int.Parse(row.Cells["unidades_consultarTest"].Value.ToString());
                            unidades += int.Parse(row.Cells["unidades_consultarTest"].Value.ToString());
                        }
                    }
                    catch (NullReferenceException) { }
                }

                if(conclusion != "R3" && conclusion != "4")
                {
                    index = dgvTotalDestinos.Rows.Add();
                    dgvTotalDestinos.Rows[index].Cells["destino_totalDestinos"].Value = destinos[cont];
                    dgvTotalDestinos.Rows[index].Cells["unidades_totalDestinos"].Value = unidades;
                    cont++;
                }
            }

            tbTotal_totalDestinos.Text = unidadesTotales.ToString();
        }


        //______________________________________________________________AÑADIR REFERENCIA/CMMF MAESTRO___________________________________________________________________

        private void cargaFamiliasAdMaestro()
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT idFamilia, nombreFamilia FROM familias";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbFamilia_addMaestro.Items.Add(mySqlDataReader["idFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString());
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        private void btnConfirmar_addMaestro_Click(object sender, EventArgs e)
        {
            Boolean encontrado = false;
            String query = "";
            int error = 0;

            if(tbCmmf_addMaestro.Text == "" || tbreferencia_addMaestro.Text == "" || cmbFamilia_addMaestro.Text == "")
            {
                error = 2; goto finAddArticuloMaestro;
            }

            DialogResult confirm = MessageBox.Show("¿Estás segura que quieres añadir este artículo al maestro?",
                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            
            if(confirm != DialogResult.Yes)
            {
                goto finAddArticuloMaestro;
            }

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            query = "SELECT cmmf FROM ref_cmmf_fam WHERE cmmf = '" + tbCmmf_addMaestro.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Close();
                error = 1; goto finAddArticuloMaestro;
            }
            mySqlDataReader.Close();

           
            int codigoSubFamilia = 0;

            query = "SELECT codigoSubFamilia FROM ref_cmmf_fam WHERE codigoFamilia = '" + cmbFamilia_addMaestro.Text.Split('.')[0] + "' ORDER BY idRef_cmmf DESC LIMIT 1";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                codigoSubFamilia = int.Parse(mySqlDataReader["codigoSubFamilia"].ToString());
            }
            mySqlDataReader.Close();

            query = "INSERT INTO ref_cmmf_fam (cmmf, referenciaProducto, codigoFamilia, codigoSubFamilia, familiaCorrecta, estadoSAP) VALUES " +
                "('" + tbCmmf_addMaestro.Text + "', '" + tbreferencia_addMaestro.Text + "', '" + cmbFamilia_addMaestro.Text.Split('.')[0] + "', '" + codigoSubFamilia + "', '1', '')";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                "('" + idUser + "', 'Añadido al maestro de artículos el artículo con cmmf: " + tbCmmf_addMaestro.Text + ", referencia: " + tbreferencia_addMaestro.Text + " y familia " + cmbFamilia_addMaestro.Text + "', " +
                "'" + DateTime.Now + "', 'Test')";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            MessageBox.Show("Artículo añadido al maestro correctamente",
                 "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            this.Close();

            finAddArticuloMaestro:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El cmmf introducido ya existe en el maestro. Si no aparece contacete con FTP Computers.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("No has rellenado todos los datos.\n\nPor favor, rellen primero todos los datos antes de confirmar.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }


        //_________________________________________________________________CAMBIAR FAMILIA REFERENCIA___________________________________________________________________________________

        private void cargaFamilias()
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT idFamilia, nombreFamilia " +
                "FROM familias";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbFamiliaNueva_cambiarFamilia.Items.Add(mySqlDataReader["idFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString());
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        private void btnBuscar_cambiarFamilia_Click(object sender, EventArgs e)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT referenciaProducto, codigoFamilia, nombreFamilia " +
                "FROM ref_cmmf_fam " +
                "INNER JOIN familias ON ref_cmmf_fam.codigoFamilia = familias.idFamilia " +
                "WHERE cmmf = '" + tbCMMF_cambiarFamilia.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                tbReferencia_cambiarFamilia.Text = mySqlDataReader["referenciaProducto"].ToString();
                tbFamiliaActual_cambiarFamilia.Text = mySqlDataReader["codigoFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString();
            }
            else
            {
                MessageBox.Show("El CMMF introducido no existe.\n\nPor favor, asegúrese de que ha escrito el CMMF correctamente.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        private void btnConfirmar_cambiarFamilia_Click(object sender, EventArgs e)
        {
            int error = 0;

            if(tbCMMF_cambiarFamilia.Text == "" || tbReferencia_cambiarFamilia.Text == "")
            {
                error = 1; goto finCambioFamilia;
            }

            if(tbFamiliaActual_cambiarFamilia.Text == cmbFamiliaNueva_cambiarFamilia.Text)
            {
                error = 2; goto finCambioFamilia;
            }

            if(cmbFamiliaNueva_cambiarFamilia.Text == "")
            {
                error = 3; goto finCambioFamilia;
            }

            DialogResult confirm = MessageBox.Show("¿Estás seguro de querer cambiar este CMMF a la familia seleccionada en el desplegable?",
                       "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if(confirm == DialogResult.Yes)
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "UPDATE ref_cmmf_fam SET codigoFamilia = '" + cmbFamiliaNueva_cambiarFamilia.Text.Split('.')[0] + "' WHERE cmmf = '" + tbCMMF_cambiarFamilia.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                error = -1;
            }

            finCambioFamilia:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El CMMF o la referencia no están rellenos.\n\nPor favor, asegúrese de que ha rellenado todos los campos correctamente.",
                       "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("La familia seleccionada es la misma que la actual.\n\nPor favor, seleccione otra o cancele la operación.",
                       "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("No se ha seleccionado nignuna familia a la que cambiar el CMMF.\n\nPor favor, seleccione una familia.",
                       "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case -1:
                    MessageBox.Show("Familia cambiada correctamente.",
                       "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    this.Close();
                    break;
            }
        }

        #region Cambiar nombre camión

        private void inicializaTipoEnvio(String tipoEnvio)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT tipoEnvio FROM tipos_camiones_salida";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbTipoEnvio_cambiarNombreCamion.Items.Add(mySqlDataReader["tipoEnvio"].ToString());
                }
            }
            mySqlDataReader.Close();

            cmbTipoEnvio_cambiarNombreCamion.SelectedItem = tipoEnvio;

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        private void tbNumCamion_cambiarNombreCamion_KeyUp(object sender, KeyEventArgs e)
        {
            tbNombreCamion_cambiarNombreCamion.Text = "Envío " + tbNumCamion_cambiarNombreCamion.Text + " " + cmbTipoEnvio_cambiarNombreCamion.Text;
        }

        private void cmbTipoEnvio_cambiarNombreCamion_SelectedIndexChanged(object sender, EventArgs e)
        {
            tbNombreCamion_cambiarNombreCamion.Text = "Envío " + tbNumCamion_cambiarNombreCamion.Text + " " + cmbTipoEnvio_cambiarNombreCamion.Text;
        }

        private void pnlMercanciaNoSeb_Paint(object sender, PaintEventArgs e)
        {

        }

        private void tbFecha_noSeb_TextChanged(object sender, EventArgs e)
        {

        }

        private void btnConfirmar_cambiarNombreCamion_Click(object sender, EventArgs e)
        {
            int numCamion = 0;

            try
            {
                numCamion = int.Parse(tbNumCamion_cambiarNombreCamion.Text);

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "UPDATE cabecera_camion SET NCamion = '" + numCamion + "', nombreCamion = '" + tbNombreCamion_cambiarNombreCamion.Text + "', " +
                    "tipoEnvio = '" + cmbTipoEnvio_cambiarNombreCamion.Text + "'" +
                    "WHERE idCamion = '" + dgv.SelectedRows[0].Cells["idCamion_consultarCamion"].Value.ToString() + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                   "('" + idUser + "', 'Cambiado el nombre del camión: " + dgv.SelectedRows[0].Cells["nombreCamion_consultarCamion"].Value.ToString() + " al nuevo nombre: " +
                   tbNombreCamion_cambiarNombreCamion.Text + "', '" + DateTime.Now + "', 'Oficina')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                dgv.SelectedRows[0].Cells["nCamion_consultarCamion"].Value = numCamion;
                dgv.SelectedRows[0].Cells["tipoEnvio_consultarCamion"].Value = cmbTipoEnvio_cambiarNombreCamion.Text;
                dgv.SelectedRows[0].Cells["nombreCamion_consultarCamion"].Value = tbNombreCamion_cambiarNombreCamion.Text;

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                MessageBox.Show("Nombre del camión cambiado correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                this.Close();
            }
            catch (Exception) 
            {
                MessageBox.Show("No se ha introducido un dato correcto en el campo número de camión.\n\nPor favor, introduce un número.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        #endregion
    }
}
