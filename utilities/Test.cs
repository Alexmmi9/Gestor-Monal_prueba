using Gestor_Monal.controller;
using Gestor_Monal.model;
using Gestor_Monal.view;
using Gestor_Monal_prueba.controller;
using MySql.Data.MySqlClient;
using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

namespace Gestor_Monal_prueba.utilities
{
    class Test
    {

        //Variables de conexion.
        private MySqlConnection mySqlConection = null;
        private MySqlConnection mySqlConection2 = null;
        private MySqlConnection mySqlConection3 = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand, mySqlCommand2;
        private MySqlDataReader mySqlDataReader, mySqlDataReader2;
        private MySqlDataAdapter mySqlDataAdapter;
        private DataTable dataTable;
        private Utiles utiles = new Utiles();

        private String query;
        private int idUser = 0;
        private String rmaGlobal = "";
        private String identificadorVO = "";

        DataGridViewCellEventArgs ePrincipal;
        private int estadoSAP;

        //-----------------Parte de Test-----------------

        //Función para mostrar la ventana de realizar test y cargar todos los datos correspondientes como la pregunta.
        //Lo hago desde aquí pasando tantos elementos por parámetro debido a que luego tengo que llamarlo desde dos clases distintas.
        public void realizarTest(DataGridViewCellEventArgs ePrincipal, int idFamilia, DataGridView dgv, String idProducto, Label lblPregunta_testIris, Button btnAccionDerecha_testIris, Button btnAccionIzquierda_testIris, Button btnFinalizarTest_testIris, int idUsuario, ComboBox cmbRMA_test, ComboBox cmbPallet_testIris, Label lblTiempo_medio, TabControl tab_test, Panel pnlTestIris, TextBox tbFamilia_testIris, int estadoSAP, String cmmf, System.Windows.Forms.Timer timer)
        {
            int numPregunta = 1;
            this.ePrincipal = ePrincipal;
            String campo = "test_test";
            this.rmaGlobal = cmbRMA_test.Text;
            this.estadoSAP = estadoSAP;

            if (dgv.Name == "dgvAmznMkp_vo")
            {
                campo = "test_vo";
            }

            if (dgv.Rows[ePrincipal.RowIndex].Cells[campo].Style.BackColor == Color.FromArgb(255, 245, 176, 65))
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT numPregunta FROM tiempo_test_aux WHERE idArticulo = '" + idProducto + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    numPregunta = int.Parse(mySqlDataReader["numPregunta"].ToString());
                }
                mySqlDataReader.Close();
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }

            cargaPreguntaTest(lblPregunta_testIris, idFamilia, numPregunta, btnAccionDerecha_testIris, btnAccionIzquierda_testIris, btnFinalizarTest_testIris, idUsuario, cmbRMA_test.Text);
            cargaComboBoxTestIris(cmbPallet_testIris, "", cmmf);

            if(dgv.Name == "dgvTest")
            {
                cargaContadorTiempoMedio(lblTiempo_medio, dgv, ePrincipal, idProducto, timer);
            }

            tab_test.Visible = false;
            pnlTestIris.Visible = true;

            tbFamilia_testIris.Text = idFamilia.ToString();
        }

        public void cargaComboBoxTest(ComboBox cmbRMA_test)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            cmbRMA_test.Items.Clear();

            String query = "SELECT rma FROM pallet_lote INNER JOIN pallets ON pallet_lote.idPallet = pallets.idPallet " +
                                "WHERE tipoPallet = 'Pre test' AND Test = 0 AND Agencia = 'No' GROUP BY rma";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbRMA_test.Items.Add(mySqlDataReader["rma"].ToString());
                }
            }
            mySqlDataReader.Close();
            /*
            mySqlDataAdapter = new MySqlDataAdapter(mySqlCommand);
            dataTable = new DataTable();
            mySqlDataAdapter.Fill(dataTable);

            cmbRMA_test.DisplayMember = "rma";
            cmbRMA_test.DataSource = dataTable;
            */

            /* Esto es para que te autocomplete según vayas escribiendo, pero la función de intro de deshabilita, tras hablar con test prefieren el intro
            cmbRMA_test.AutoCompleteMode = AutoCompleteMode.Suggest;
            cmbRMA_test.AutoCompleteSource = AutoCompleteSource.ListItems;
            */

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        private void cargaContadorTiempoMedio(Label lblTiempoMedio, DataGridView dgv, DataGridViewCellEventArgs eTest, String idProducto, System.Windows.Forms.Timer timer)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String referencia = dgv.Rows[eTest.RowIndex].Cells["refProducto_test"].Value.ToString();
            TimeSpan tiempoInicial = TimeSpan.Zero;
            TimeSpan tiempoTranscurrido = TimeSpan.Zero;
            TimeSpan tiempoMedio = TimeSpan.Zero;

            query = "SELECT tiempoMedio FROM tiempos_medios_test WHERE '" + referencia + "' LIKE CONCAT(inicioReferencia, '%') AND proceso = 'Test' ORDER BY LENGTH(inicioReferencia) DESC LIMIT 1";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                tiempoMedio = TimeSpan.Parse(mySqlDataReader["tiempoMedio"].ToString());
            }
            mySqlDataReader.Close();

            if(tiempoMedio != TimeSpan.Zero)
            {
                query = "SELECT tiempoInicio FROM tiempo_test_aux WHERE idArticulo = '" + idProducto + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    DateTime tiempoAux = DateTime.Parse(mySqlDataReader["tiempoInicio"].ToString());
                    tiempoInicial = TimeSpan.Parse(tiempoAux.ToString("HH:mm:ss"));
                }
                mySqlDataReader.Close();

                tiempoTranscurrido = TimeSpan.Parse(DateTime.Now.ToString("HH:mm:ss")) - tiempoInicial;

                if(!(tiempoMedio - tiempoTranscurrido).ToString().Contains("-"))
                {
                    lblTiempoMedio.Text = (tiempoMedio - tiempoTranscurrido).ToString();
                    timer.Start();
                }
                else
                {
                    lblTiempoMedio.Text = ":(";
                }
            }
            else
            {
                lblTiempoMedio.Text = "SIN TIEMPO";
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        //Carga en el combobox todos los pallets sin cerrar y sin estar pendiente de test.
        public void cargaComboBoxTestIris(ComboBox cmbPallet_testIris, String whereQuery, String cmmf)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if(estadoSAP == 1)
                {
                    query = "SELECT nombrePallet, color FROM `pallets` WHERE (tipoPallet = 'CH' OR tipoPallet = 'Especial') " + whereQuery + 
                        " AND cerrado = 0 AND limpieza = 'No' ORDER BY tipoPallet";
                }
                else
                {
                    String notPn = "AND tipoPallet NOT LIKE 'PN %' ";
                    if (whereQuery.Contains("PN %"))
                    {
                        notPn = "";
                    }

                    query = "SELECT destino, unicoDestino FROM posibles_destinos_cmmf WHERE cmmf = '" + cmmf + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            //MessageBox.Show("Unido destino: " + mySqlDataReader["unicoDestino"].ToString());
                            if (mySqlDataReader["unicoDestino"].ToString() == "True")
                            {
                                whereQuery += " AND (tipoPallet = '" + mySqlDataReader["destino"].ToString() + "' OR tipoPallet = 'Especial')";

                            }
                            else
                            {
                                whereQuery += " AND tipoPallet != '" + mySqlDataReader["destino"].ToString() + "'";
                            }
                        }
                    }
                    mySqlDataReader.Close();

                    query = "SELECT nombrePallet, color FROM `pallets` WHERE tipoPallet != 'Pre test' " + notPn +
                        "AND tipoPallet != 'PB' " + whereQuery + " AND cerrado = 0 ORDER BY tipoPallet";
                }
               // MessageBox.Show("Query: "+ query);
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    List<Pallet> pallets = new List<Pallet>();

                    while (mySqlDataReader.Read())
                    {
                        String nombrePallet = mySqlDataReader["nombrePallet"].ToString();

                        if(nombrePallet != "")
                        {
                            String colorRegistro = "#" + mySqlDataReader["color"].ToString().Substring(2);
                            Color colorcito = ColorTranslator.FromHtml(colorRegistro);

                            Pallet newPallet = new Pallet(nombrePallet, colorcito);
                            pallets.Add(newPallet);
                        }
                    }

                    cmbPallet_testIris.DataSource = pallets;
                    cmbPallet_testIris.DisplayMember = "nombrePallet";
                    cmbPallet_testIris.ValueMember = "colorPallet";

                    cmbPallet_testIris.DrawMode = DrawMode.OwnerDrawVariable;
                    cmbPallet_testIris.SelectedItem = null;   
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar el ComboBox de Pallets. Por favor, contacte con FTP Computers.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void cargaPreguntaTest(Label lblPregunta_testIris, int familia, int numPregunta, Button btnDerecha, Button btnIzquierda, Button btnFinalizar, int idUser, String rma)
        {
            this.idUser = idUser;
            this.rmaGlobal = rma;

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if (numPregunta > 30)
                {
                    String numPreguntaString = numPregunta.ToString();
                    numPregunta = int.Parse(numPreguntaString.Substring(0, 1));

                    if (numPregunta > 100)
                    {
                        numPregunta = int.Parse(numPreguntaString.Substring(0, 2));
                    }
                }

                query = "SELECT textoIris, posicionSiguiente FROM test_iris WHERE idFamilia = " + familia + " AND numPregunta = "+numPregunta;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    lblPregunta_testIris.Text = mySqlDataReader["textoIris"].ToString();
                    switch (int.Parse(mySqlDataReader["posicionSiguiente"].ToString()))
                    {
                        case 0:
                            btnDerecha.Text = "No";
                            btnIzquierda.Text = "Si";
                            break;

                        case 1:
                            btnDerecha.Text = "Si";
                            btnIzquierda.Text = "No";
                            break;

                        case 2:
                            btnDerecha.Visible = false;
                            btnIzquierda.Visible = false;
                            btnFinalizar.Visible = true;
                            break;
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar la pregunta de la família especificada. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public int deleteLineaTest(DataGridView dgv, ComboBox cmbRMA, String palletRoturas, Label lblNumTests, int idUsuario, int numEntrada)
        {
            int error = 0;
            Boolean eliminada = false;
            String query = "";
            String rmaReal = cmbRMA.Text;

            String terminacion = "vo";
            String campoReferencia = "referencia_vo";
            String campoObservaciones = "observaciones_vo";

            if (dgv.Name == "dgvTest")
            {
                terminacion = "test";
                campoReferencia = "refProducto_test";
                campoObservaciones = "observ_test";
            }
            else if(dgv.Name == "dgvRoturas")
            {
                terminacion = "roturas";
                campoReferencia = "referencia_roturas";
                campoObservaciones = "observaciones_roturas";
            }
            else if (dgv.Name == "dgvDtc")
            {
                terminacion = "dtc";
                campoReferencia = "referenciadtc";
                campoObservaciones = "observaciones_dtc";
            }

            if (cmbRMA.Text.StartsWith("V") || cmbRMA.Text.StartsWith("ND"))
            {
                foreach (DataGridViewRow row in dgv.SelectedRows)
                {
                    try
                    {
                        if (!row.Cells["id_test"].Value.ToString().StartsWith("841"))
                        {
                            error = 5; goto fin_deleteRow;
                        }
                    }
                    catch(Exception)
                    {
                        error = 5; goto fin_deleteRow;
                    }
                }
            }
            
            if (dgv.RowCount == 0)
            {
                error = 1; goto fin_deleteRow;
            }
            else if (dgv.SelectedRows.Count > 0)
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if (dgv.SelectedRows.Count == 1 && dgv.SelectedRows[0].Cells["test_" + terminacion].Style.BackColor == Color.FromArgb(255, 40, 180, 99))
                {
                    DialogResult confirm;

                    if (cmbRMA.Text.Contains("HB-"))
                    {
                        confirm = MessageBox.Show("Has seleccionado una línea con el test ya realizado. " +
                            "Además, este test pertenece a una hoja en blanco, por lo que la línea será eliminada completamente.\n\n" +
                            "¿Estás seguro de que deseas eliminar la linea seleccionada completamente junto con sus datos del test?\n\n" +
                            "ADVERTENCIA, ESTE PROCESO NO PODRÁ DESHACERSE.", "Confirmar", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    }
                    else
                    {
                        confirm = MessageBox.Show("Has seleccionado una línea con el test ya realizado, ¿Estás seguro de que deseas eliminar la linea seleccionada junto con sus datos del test?\n" +
                        "ADVERTENCIA, ESTE PROCESO NO PODRÁ DESHACERSE.", "Confirmar", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    }

                    eliminada = true;

                    if (confirm == DialogResult.No)
                    {
                        error = -1; goto fin_deleteRow;
                    }
                }
                else
                {
                    foreach (DataGridViewRow row in dgv.SelectedRows)
                    {
                        if (row.Cells["test_" + terminacion].Style.BackColor == Color.FromArgb(255, 40, 180, 99))
                        {
                            error = 2; goto fin_deleteRow;
                        }
                    }
                }

                Boolean confirmado = false;
                if (!eliminada)
                {
                    DialogResult confirmar;

                    if (cmbRMA.Text.Contains("HB-"))
                    {
                        confirmar = MessageBox.Show("Al tratarse de un HB, la/s linea/s seleccionada/s se eliminarán completamente, " +
                            "no se dejarán marcadas en rojo.\n\n¿Estás seguro de que quieres continuar?",
                            "Confirmar", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    }
                    else
                    {
                        confirmar = MessageBox.Show("¿Está seguro que desea eliminar la/s linea/s seleccionada/s?",
                            "Confirmar", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    }

                    if (confirmar == DialogResult.Yes)
                    {
                        confirmado = true;
                    }
                }

                if (confirmado || eliminada)
                {
                    if(dgv.Name == "dgvRoturas" || dgv.Name == "dgvDtc")
                    {
                        deleteLineaRoturas(dgv, cmbRMA.Text, palletRoturas, lblNumTests, idUsuario);
                        error = -1; goto fin_deleteRow;
                    }

                    foreach (DataGridViewRow row in dgv.SelectedRows)
                    {

                        String id = dgv.Rows[row.Index].Cells["id_" + terminacion].Value.ToString();

                        String refProducto = "";
                        if (dgv.Name == "dgvTest")
                        {
                            refProducto = dgv.Rows[row.Index].Cells["refProducto_test"].Value.ToString();
                        }
                        else
                        {
                            refProducto = dgv.Rows[row.Index].Cells["referencia_vo"].Value.ToString();
                        }

                        String cmmf = dgv.Rows[row.Index].Cells["cmmf_" + terminacion].Value.ToString();
                        String familia = dgv.Rows[row.Index].Cells["familia_" + terminacion].Value.ToString();
                        String[] idFamilia = familia.Split('.');

                        query = "SELECT llegada FROM lineas_rma WHERE idLineas_rma = '" + id + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        String llegada = "";
                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            llegada = mySqlDataReader["llegada"].ToString();
                        }
                        mySqlDataReader.Close();

                        if (rmaReal.StartsWith("V") || rmaReal.StartsWith("ND"))
                        {
                            query = "SELECT rma FROM lineas_rma WHERE idLineas_rma = '" + id + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                rmaReal = mySqlDataReader["rma"].ToString();
                            }
                            mySqlDataReader.Close();
                        }

                        if (cmbRMA.Text.Contains("HB-"))
                        {
                            llegada = "Insertada";
                        }

                        //Si la fila seleccionada tiene en la BBDD el campo llegada especificado como insertada, es que es sobrante o remplazada, por lo que procederemos a eliminarla completamente de la BBDD.
                        if (llegada == "Insertada")
                        {
                            //Actualizamos los totales de unidades de la cabecera
                            query = "UPDATE cabeceras_rma SET udTotalesPedido = udTotalesPedido - 1 WHERE rma = '" + rmaReal + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "DELETE FROM lineas_rma WHERE idLineas_rma = '" + id + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "DELETE FROM linea_test_productos WHERE idTest_linea = '" + id + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + id + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUsuario + "', 'Eliminada la línea con CMMF: " + row.Cells["cmmf_" + terminacion].Value.ToString() + ", Ref: " +
                             row.Cells[campoReferencia].Value.ToString() + " y Id: " + row.Cells["id_" + terminacion].Value.ToString() + " en el RMA: " + rmaReal + ", " +
                             "para siempre, debido a que era de color malva.', '" + DateTime.Now + "', 'Test')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            //Comprobamos primero que justo la línea malva se encuentre arriba del todo, si no al comprobar el índice menos uno fallaría
                            if(row.Index != 0)
                            {
                                String observacionesTest = "";
                                try
                                {
                                    observacionesTest = dgv.Rows[(row.Index - 1)].Cells[campoObservaciones].Value.ToString();
                                }
                                catch (NullReferenceException) { }

                                //Comprobamos que la fila de arriba tenga un id puesto en las observaciones, si es así significa que era remplazada, por lo que también desharemos la eliminación
                                //de dicha línea.
                                if (observacionesTest.Contains("84"))
                                {
                                    String idEliminadaRemplazada = dgv.Rows[(row.Index - 1)].Cells["id_" + terminacion].Value.ToString();
                                    query = "UPDATE linea_test_productos SET conclusion = '', idPallet = 0, observaciones = '', " +
                                        "diaTest = '" + DateTime.Now.ToString("dd/MM/yyyy") + "', fechaTest = '" + DateTime.Now.ToString("yyyy-MM-dd") + "' WHERE idTest_linea = '" + idEliminadaRemplazada + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "UPDATE lineas_rma SET llegada = '' WHERE idLineas_rma = '" + idEliminadaRemplazada + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();

                                    dgv.Rows[(row.Index - 1)].Cells["palletDestino_" + terminacion].Value = "";
                                    dgv.Rows[(row.Index - 1)].Cells[campoObservaciones].Value = "";

                                    int desde = 0, hasta = 4;

                                    if(dgv.Name == "dgvAmznMkp_vo")
                                    {
                                        desde = -1;
                                        hasta = 1;
                                    }

                                    //Pintar de color base la linea eliminada.
                                    foreach (DataGridViewCell cell in dgv.Rows[(row.Index - 1)].Cells)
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

                                        if (cell == dgv.Rows[(row.Index - 1)].Cells["test_" + terminacion])
                                        {
                                            cell.Style.BackColor = Color.Red;
                                            cell.Style.SelectionBackColor = Color.Salmon;
                                        }
                                    }
                                }
                            }

                            dgv.Rows.RemoveAt(row.Index);
                        }
                        else
                        {
                            //Actualizamos los totales de unidades de la cabecera
                            query = "UPDATE cabeceras_rma SET udTotalesPedido = udTotalesPedido - 1 WHERE rma = '" + rmaReal + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "UPDATE lineas_rma SET llegada = 'Incidencia' WHERE idLineas_rma = '" + id + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            //Pintamos las celdas de color rojo
                            foreach (DataGridViewCell cell in dgv.Rows[row.Index].Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                                cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                            }

                            String[] testsRealizados = lblNumTests.Text.ToString().Split('/');
                            int testTotales = int.Parse(testsRealizados[1]) - 1;
                            lblNumTests.Text = testsRealizados[0] + "/" + testTotales;

                            query = "SELECT idTest_linea FROM linea_test_productos WHERE idTest_linea = '" + id + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Close();


                                query = "DELETE FROM linea_test_productos WHERE idTest_linea = '" + id + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + id + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "INSERT INTO linea_test_productos (idTest_linea, referenciaProductoTest, cmmf, idFamilia, rma, idPallet, idUser, numEntrada, diaTest, fechaTest) " +
                                    "VALUES ('" + id + "', '" + refProducto + "', '" + cmmf + "', '" + idFamilia[0] + "', '" + rmaReal + "', '1', '" + idUsuario + "', '" + numEntrada + "', '" + DateTime.Now.ToString("dd/MM/yyyy") + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                //Hacemos esto por si acaso, debido a que en real a veces se les queda puesta la conclusión
                                query = "UPDATE linea_test_productos SET conclusion = '' WHERE idTest_linea = '" + id + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                if (dgv.Name == "dgvTest")
                                {
                                    dgv.SelectedRows[0].Cells["observ_test"].Value = "";
                                }
                                else
                                {
                                    dgv.SelectedRows[0].Cells["observaciones_vo"].Value = "";
                                }

                                dgv.SelectedRows[0].Cells["fechaFabricacion_" + terminacion].Value = "";
                                dgv.SelectedRows[0].Cells["garantia_" + terminacion].Value = "";
                                dgv.SelectedRows[0].Cells["conclusion_" + terminacion].Value = "";
                                dgv.SelectedRows[0].Cells["conclusion_" + terminacion].Value = "";
                                dgv.SelectedRows[0].Cells["palletDestino_" + terminacion].Value = "Eliminado";
                                dgv.SelectedRows[0].Cells["codigoIris_" + terminacion].Value = "";
                            }
                            else
                            {
                                mySqlDataReader.Close();

                                query = "INSERT INTO linea_test_productos (idTest_linea, referenciaProductoTest, cmmf, idFamilia, rma, idPallet, idUser, numEntrada, diaTest, fechaTest) " +
                                    "VALUES ('" + id + "', '" + refProducto + "', '" + cmmf + "', '" + idFamilia[0] + "', '" + rmaReal + "', '1', '" + idUsuario + "', '" + numEntrada + "', '" + DateTime.Now.ToString("dd/MM/yyyy") + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                dgv.SelectedRows[0].Cells["fechaFabricacion_" + terminacion].Value = "";
                                dgv.SelectedRows[0].Cells["garantia_" + terminacion].Value = "";
                                dgv.SelectedRows[0].Cells["conclusion_" + terminacion].Value = "";
                                dgv.SelectedRows[0].Cells["conclusion_" + terminacion].Value = "";
                                dgv.SelectedRows[0].Cells["palletDestino_" + terminacion].Value = "Eliminado";
                                dgv.SelectedRows[0].Cells["codigoIris_" + terminacion].Value = "";

                                //Si la línea eliminada pertenece a una hoja de ruta, tendremos que comprobar si esa eliminación es la última línea que quedaba por tratar del RMA, en caso de ser así,
                                //automáticamente confirmaremos el RMA, para dejarlo como 'Cerrado'
                                if (cmbRMA.Text.StartsWith("V") || cmbRMA.Text.StartsWith("ND"))
                                {
                                    int totalRealizados = 85252789;
                                    int totalUnidades = 1231;

                                    query = "SELECT COUNT(*) AS totalRealizados FROM linea_test_productos WHERE rma = '" + rmaReal + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection);
                                    mySqlDataReader = mySqlCommand2.ExecuteReader();

                                    if (mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Read();

                                        totalRealizados = int.Parse(mySqlDataReader["totalRealizados"].ToString());
                                    }
                                    mySqlDataReader.Close();

                                    query = "SELECT COUNT(*) AS totalUnidades FROM lineas_rma WHERE rma = '" + rmaReal + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection);
                                    mySqlDataReader = mySqlCommand2.ExecuteReader();

                                    if (mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Read();

                                        totalUnidades = int.Parse(mySqlDataReader["totalUnidades"].ToString());
                                    }
                                    mySqlDataReader.Close();

                                    if (totalRealizados == totalUnidades)
                                    {
                                        query = "UPDATE pallet_lote SET Test = 1 WHERE rma = '" + rmaReal + "'";
                                        mySqlCommand2 = new MySqlCommand(query, mySqlConection);
                                        mySqlCommand2.ExecuteNonQuery();

                                        query = "UPDATE cabeceras_rma SET fechaTest = '" + DateTime.Now.ToString("dd/MM/yyyy") + "', estado = 'Cerrado' WHERE rma = '" + rmaReal + "'";
                                        mySqlCommand2 = new MySqlCommand(query, mySqlConection);
                                        mySqlCommand2.ExecuteNonQuery();

                                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                            "('" + idUser + "', 'Confirmado el test del RMA: " + rmaReal + " mediante el confirmado automático de hoja de ruta, tratando la hoja de ruta: " + cmbRMA.Text + "', " +
                                            "'" + DateTime.Now + "', 'Test')";
                                        mySqlCommand2 = new MySqlCommand(query, mySqlConection);
                                        mySqlCommand2.ExecuteNonQuery();                       
                                    }
                                }
                            }
                        }
                    }

                    foreach (DataGridViewRow row in dgv.SelectedRows)
                    {
                        query = "DELETE FROM tiempo_test_aux WHERE idArticulo = '" + row.Cells["id_" + terminacion].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                    
                    foreach (DataGridViewRow row in dgv.SelectedRows)
                    {

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUsuario + "', 'Eliminada la línea con CMMF: " + row.Cells["cmmf_" + terminacion].Value.ToString() + ", Ref: " +
                            row.Cells[campoReferencia].Value.ToString() + " y Id: " + row.Cells["id_" + terminacion].Value.ToString() + " en el RMA: " + rmaReal + "', " +
                            "'" + DateTime.Now + "', 'Test')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }

                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                }
            }
            else
            {
                error = 3; goto fin_deleteRow;
            }

        fin_deleteRow:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No hay líneas que se puedan eliminar.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("Has seleccionado una línea con el test ya realizado.\n(Si desea elminar una línea con el test ya realizado solo puede seleccionarla individualmente.)",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("No hay líneas seleccionadas.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 4:
                    MessageBox.Show("Se ha seleccionado al mismo tiempo líneas eliminadas y líneas sin eliminar, selecciona solo de un tipo por favor.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 5:
                    MessageBox.Show("Trabajando con una hoja de ruta solo puedes seleccionar líneas de artículos, has seleccionado alguna línea que no es de artículo.\n\nRevise las líneas seleccionadas.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            return error;
        }

        public void deleteLineaRoturas(DataGridView dgvRoturas, String rma, String pallet, Label lblNumTests_roturas, int idUsuario)
        {
            String sufijo = "roturas";

            if(dgvRoturas.Name == "dgvDtc")
            {
                sufijo = "dtc";
            }

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                foreach (DataGridViewRow row in dgvRoturas.SelectedRows)
                {

                    String id = row.Cells["id_" + sufijo].Value.ToString();
                    String referencia = row.Cells["referencia_" + sufijo].Value.ToString();
                    String cmmf = row.Cells["cmmf_" + sufijo].Value.ToString();

                    query = "SELECT estado FROM lineas_roturas WHERE idLineasRoturas = '" + id + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    String estado = "";
                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        estado = mySqlDataReader["estado"].ToString();
                    }
                    mySqlDataReader.Close();

                    //Si la fila seleccionada tiene en la BBDD el campo llegada especificado como insertada, es que es sobrante o remplazada, por lo que procederemos a eliminarla completamente de la BBDD.
                    if (estado == "Insertada")
                    {
                        query = "DELETE FROM lineas_rma WHERE idLineas_rma = '" + id + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "DELETE FROM lineas_roturas WHERE idLineasRoturas = '" + id + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + id + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                        "('" + idUsuario + "', 'Eliminada la línea con CMMF: " + cmmf + ", Ref: " +
                         referencia + " y Id: " + id + " en el identificador de " + sufijo + ": " + rma + " " +
                         "y en el pallet: " + pallet + ", " +
                         "para siempre, debido a que era de color malva.', '" + DateTime.Now + "', 'Test')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        //Comprobamos primero que justo la línea malva se encuentre arriba del todo, si no al comprobar el índice menos uno fallaría
                        if (row.Index != 0)
                        {
                            String observacionesTest = "";
                            try
                            {
                                observacionesTest = row.Cells["observaciones_" + sufijo].Value.ToString();
                            }
                            catch (NullReferenceException) { }

                            //Comprobamos que la fila de arriba tenga un id puesto en las observaciones, si es así significa que era remplazada, por lo que también desharemos la eliminación
                            //de dicha línea.
                            if (observacionesTest.Contains("84"))
                            {
                                String idEliminadaRemplazada = row.Cells["id_" + sufijo].Value.ToString();
                                query = "UPDATE lineas_roturas SET conclusion = '', palletDestino = 0, observaciones = '', idUser = 0, estado = '' WHERE idLineasRoturas = '" + idEliminadaRemplazada + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                row.Cells["palletDestino_" + sufijo].Value = "";
                                row.Cells["observaciones_" + sufijo].Value = "";

                                //Pintar de color base la linea eliminada.
                                foreach (DataGridViewCell cell in row.Cells)
                                {
                                   
                                    cell.Style.BackColor = Color.White;
                                    cell.Style.SelectionBackColor = SystemColors.Highlight;
                                    

                                    if (cell == row.Cells["test_" + sufijo])
                                    {
                                        cell.Style.BackColor = Color.Red;
                                        cell.Style.SelectionBackColor = Color.Salmon;
                                    }
                                }
                            }
                        }

                        dgvRoturas.Rows.RemoveAt(row.Index);
                    }
                    else
                    {
                        query = "UPDATE lineas_roturas SET estado = 'Incidencia', conclusion = '', palletDestino = 0, observaciones = '', diaTest = '', codigoIris = '', idUser = 0 " +
                            "WHERE idLineasRoturas = '" + id + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + id + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        //Pintamos las celdas de color rojo
                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                        }

                        String[] testsRealizados = lblNumTests_roturas.Text.ToString().Split('/');
                        int testTotales = int.Parse(testsRealizados[1]) - 1;
                        lblNumTests_roturas.Text = testsRealizados[0] + "/" + testTotales;

                        row.Cells["palletDestino_" + sufijo].Value = "";
                        row.Cells["codigoIris_" + sufijo].Value = "";
                        row.Cells["conclusion_" + sufijo].Value = "";
                        row.Cells["observaciones_" + sufijo].Value = "";
                    }
                }

                foreach (DataGridViewRow row in dgvRoturas.SelectedRows)
                {
                    query = "DELETE FROM tiempo_test_aux WHERE idArticulo = '" + row.Cells["id_" + sufijo].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }

                foreach (DataGridViewRow row in dgvRoturas.SelectedRows)
                {
                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                        "('" + idUsuario + "', 'Eliminada la línea con CMMF: " + row.Cells["cmmf_" + sufijo].Value.ToString() + ", Ref: " +
                        row.Cells["referencia_" + sufijo].Value.ToString() + " y Id: " + row.Cells["id_" + sufijo].Value.ToString() + " en el identificador de " +
                        "Roturas: " + rma + " y en el pallet: " + pallet + "', '" + DateTime.Now + "', 'Test')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex);
            }
        }

        public int recogePreguntaActual(int familia, String textoIris)
        {
            int numPregunta = 1;

            try
            {

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT numPregunta FROM test_iris WHERE idFamilia = " + familia + " AND textoIris = '" + textoIris + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    numPregunta = int.Parse(mySqlDataReader["numPregunta"].ToString());
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar la siguiente pregunta. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            }

            return numPregunta;
        }

        public int compruebaBotonIzquierda(String idProducto, int familia, int numPregunta, ComboBox cmbOpciones, Label lblPreguntas, Button btnDerecha, Button btnIzquierda, Button btnFinalizar, TextBox tbCMMF, TextBox tbReferencia, TextBox tbFamilia, ComboBox cmbPallets, String tiempoTardado, int idUsuario, String id, DataGridView dgv, ComboBox cmbConclusionFinal_testIris, ComboBox cmbRMA)
        {
            /*
             int testFinalizado = 0, error = 0;
             try
             {
                 if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                 query = "SELECT textoIris FROM test_iris WHERE idFamilia = " + familia + " AND numPregunta = '" + numPregunta + "1'";
                 mySqlCommand = new MySqlCommand(query, mySqlConection);
                 mySqlDataReader = mySqlCommand.ExecuteReader();

                 if (mySqlDataReader.HasRows && numPregunta > 2)
                 {
                     while (mySqlDataReader.Read())
                     {
                         cmbOpciones.Items.Add(mySqlDataReader["textoIris"].ToString());
                     }
                     cmbOpciones.Visible = true;
                     lblPreguntas.Visible = false;
                     btnDerecha.Visible = false;
                     btnIzquierda.Visible = false;
                     btnFinalizar.Visible = true;
                 }
                 else
                 {
                     mySqlDataReader.Close();
                     int realizaTest = 0;
                     try
                     {
                         query = "SELECT codigoIris FROM test_iris WHERE idFamilia =" + familia + " AND numPregunta = " + numPregunta;
                         mySqlCommand = new MySqlCommand(query, mySqlConection);
                         mySqlDataReader2 = mySqlCommand.ExecuteReader();

                         if (mySqlDataReader2.HasRows)
                         {
                             if (cmbPallets.Text == "")
                             {

                                 error = 1; goto finCompruebaBotonIzquierda;
                             }
                             else
                             {
                                 //Comprobamos que en caso de que se haya seleccionado un pallet especial obligue a poner su conclusión final.
                                 String conclusionFinal = "";
                                 if (cmbPallets.Text.Contains("Especial"))
                                 {
                                     if (cmbConclusionFinal_testIris.Text == "")
                                     {
                                         error = 2; goto finCompruebaBotonIzquierda;
                                     }
                                     else
                                     {
                                         conclusionFinal = cmbConclusionFinal_testIris.Text;
                                     }
                                 }

                                 mySqlDataReader2.Read();
                                 String codigoIris = mySqlDataReader2["codigoIris"].ToString();
                                 mySqlDataReader2.Close();
                                 realizaTest = insertTestIris(idProducto, tbCMMF, tbFamilia, cmbPallets, tbReferencia, codigoIris, tiempoTardado, dgv, ePrincipal, conclusionFinal, 0, cmbRMA);

                                 DateTime ahora = DateTime.Now;

                                 String query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                                     "VALUES('" + idUsuario + "', 'Test realizado en un tiempo de " + tiempoTardado + " del producto con Id: " + id + "', '" + ahora + "')";

                                 mySqlCommand = new MySqlCommand(query, mySqlConection);
                                 mySqlCommand.ExecuteNonQuery();
                             }
                         }

                     finCompruebaBotonIzquierda:
                         switch (error)
                         {
                             case 1:
                                 MessageBox.Show("Es necesario especificar el pallet destino",
                                 "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                 break;
                             case 2:
                                 MessageBox.Show("Es necesario especificar conclusión final.",
                                 "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                 break;
                         }
                     }
                     catch (Exception)
                     {
                         MessageBox.Show("Ha ocurrido un error al comenzar el proceso de inserción. Por favor, contacte con FTP Computers",
                                 "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                     }

                     if (realizaTest == 1)
                     {
                         mySqlDataReader2.Close();
                         testFinalizado = 1;
                         MessageBox.Show("Test concluido con éxito",
                                     "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                     }
                 }
                 mySqlDataReader.Close();

             }
             catch (Exception)
             {
                 MessageBox.Show("Ha ocurrido un error al continuar con el test. Por favor, contacte con FTP Computers",
                                 "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
             }
             finally
             {
                 if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

             }
             return testFinalizado;
             */
            return 0;
        }

        public int finalizaTest(String idProducto, int familia, String textoIris, TextBox tbCMMF, TextBox tbReferencia, TextBox tbFamilia, ComboBox cmbPallets, String tiempoTardado, int idUsuario, string id, DataGridView dgv, ComboBox cmbConclusionFinal_testIris, ComboBox cmbRMA, int numEntrada)
        {
            int testFinalizado = 0, testRealizado = 0, error = 0;
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT codigoIris FROM test_iris WHERE idFamilia =" + familia + " AND textoIris = '" + textoIris + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    if (cmbPallets.Text == "")
                    {
                        error = 1; goto finFinalizaTest;
                    }
                    else
                    {
                        //Comprobamos que en caso de que se haya seleccionado un pallet especial obligue a poner su conclusión final.
                        String conclusionFinal = "";
                        if (cmbPallets.Text.Contains("Especial"))
                        {
                            if (cmbConclusionFinal_testIris.Text == "")
                            {
                                error = 2; goto finFinalizaTest;
                            }
                            else
                            {
                                conclusionFinal = cmbConclusionFinal_testIris.Text;
                            }
                        }

                        mySqlDataReader.Read();
                        String codigoIris = mySqlDataReader["codigoIris"].ToString();
                        mySqlDataReader.Close();
                        testRealizado = insertTestIris(idProducto, tbCMMF, tbFamilia, cmbPallets, tbReferencia, codigoIris, tiempoTardado, dgv, ePrincipal, conclusionFinal, 0, cmbRMA, numEntrada, "");
                    }
                }

            finFinalizaTest:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("Es necesario especificar el pallet destino",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("Es necesario especificar conclusión final.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al finalizar el test. Por favor, contacte con FTP Computers",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            if (testRealizado == 1)
            {


                MessageBox.Show("Test concluido con éxito",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                testFinalizado = 1;

                DateTime ahora = DateTime.Now;

                String query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                "VALUES('" + idUsuario + "', 'Test realizado en un tiempo de " + tiempoTardado + " del producto con Id: " + id + "', '" + ahora + "')";

                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            return testFinalizado;
        }

        //Carga en el combobox de cerrarPallet los pallets disponibles para cerrar, y en crearPallet todos los distintos tipos de pallets.
        public void cargaComboBoxCrearPallet(ComboBox cmbCerrarPallet_crearPallet, int tipo)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if(tipo == 1)
                {
                    query = "SELECT nombrePallet, color FROM `pallets` WHERE tipoPallet != 'Pre test' AND tipoPallet != 'PB' AND tipoPallet NOT LIKE 'PN %' AND cerrado = 0 AND limpieza = 'No' ORDER BY tipoPallet";
                }
                else if (tipo == 2)
                {
                    query = "SELECT nombrePallet, color FROM `pallets` WHERE (tipoPallet = 'PB' OR tipoPallet = 'C') AND cerrado = 0 AND (limpieza = 'Si' OR nombrePallet LIKE '%NS%' " +
                    "OR nombrePallet LIKE '%SA%' OR nombrePallet LIKE '%CE%') ORDER BY tipoPallet";
                }
                else
                {
                    query = "SELECT nombrePallet, color FROM `pallets` WHERE (tipoPallet LIKE 'PN %' OR limpieza = 'PN') AND cerrado = 0 ORDER BY tipoPallet";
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
                    cmbCerrarPallet_crearPallet.DataSource = pallets;
                    cmbCerrarPallet_crearPallet.DisplayMember = "nombrePallet";
                    cmbCerrarPallet_crearPallet.ValueMember = "colorPallet";

                    cmbCerrarPallet_crearPallet.DrawMode = DrawMode.OwnerDrawVariable;
                    cmbCerrarPallet_crearPallet.SelectedItem = null;
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar el ComboBox de pallets. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public String sacaRMAPorNDevolucion(String nDevolucion)
        {
            String rmaTest = "";

            try
            {
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                query = "SELECT rma FROM cabeceras_rma WHERE nDevolucion = '" + nDevolucion + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    rmaTest = mySqlDataReader["rma"].ToString();
                }

                mySqlDataReader.Close();

                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }    
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al sacar el RMA asociado a este número de devolución.\n" +
                    "Por favor, contacte con FTP Computers.",
                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);

            }

            return rmaTest;
        }

        public void actualizaDatosTest(DataGridView dgvTest, String rmaTest)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            try
            {
                //Antes de cargar un nuevo RMA tendré que insertar los artículos de los cuales ha introducido información
                //en la BBDD, para que luego me cargue la información y no la pierda
                foreach (DataGridViewRow row in dgvTest.Rows)
                {
                    //Si el test ya ha sido realizado significa que la línea ya ha sido insertada, así que haré un update de
                    //los únicos cambios que se han podido realizar, los cuales son fechaFabricacion, garantia y observaciones
                    if (row.Cells["test_test"].Style.BackColor == Color.FromArgb(255, 40, 180, 99))
                    {
                        String fechaFabricacion = "", garantia = "", observaciones = "";
                        try
                        {
                            fechaFabricacion = row.Cells["fechaFabricacion_test"].Value.ToString();
                            garantia = row.Cells["garantia_test"].Value.ToString();
                            observaciones = row.Cells["observ_test"].Value.ToString();
                        }
                        catch (NullReferenceException) { }

                        query = "UPDATE linea_test_productos SET fechaCompra = '" + row.Cells["fechaCompra_test"].Value.ToString() + "', " +
                            "fechaFabricacion = '" + fechaFabricacion + "', " +
                            "garantia = '" + garantia + "', " +
                            "observaciones = '" + observaciones + "' " +
                            "WHERE idTest_linea = '" + row.Cells["id_test"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                    //En caso de que el test no haya sido realizado tendré que insertar la línea entera con la información 
                    //básica y con los campos de fechaFabricacion, garantia y observaciones
                    else
                    {
                        try
                        {
                            //Como entrará en todas las líneas del dgv habrá que insertar solo las líneas de las cuales
                            //ha insertado información, por lo que comprobaremos la principal que es fehchaFabricacion
                            if (row.Cells["fechaFabricacion_test"].Value.ToString() != "")
                            {
                                String fechaFabricacion = "", garantia = "", observaciones = "";

                                int idFamilia = int.Parse(row.Cells["familia_test"].Value.ToString().Split('.')[0]);
                                fechaFabricacion = row.Cells["fechaFabricacion_test"].Value.ToString();
                                garantia = row.Cells["garantia_test"].Value.ToString();

                                try
                                {
                                    observaciones = row.Cells["observ_test"].Value.ToString();
                                }
                                catch (NullReferenceException) { }

                                query = "SELECT idTest_linea FROM linea_test_productos WHERE idTest_linea = '" + row.Cells["id_test"].Value.ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Close();

                                    query = "UPDATE linea_test_productos SET fechaCompra = '" + row.Cells["fechaCompra_test"].Value.ToString() + "', " +
                                        "fechaFabricacion = '" + fechaFabricacion + "', " +
                                        "garantia = '" + garantia + "', " +
                                        "observaciones = '" + observaciones + "' " +
                                        "WHERE idTest_linea = '" + row.Cells["id_test"].Value.ToString() + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                else
                                {
                                    mySqlDataReader.Close();

                                    query = "INSERT INTO `linea_test_productos`(`idTest_linea`, `CMMF`, `referenciaProductoTest`, `idFamilia`, fechaCompra, fechaFabricacion, garantia, observaciones, `rma`) " +
                                    "VALUES ('" + row.Cells["id_test"].Value.ToString() + "', '" + row.Cells["cmmf_test"].Value.ToString() + "','" + row.Cells["refProducto_test"].Value.ToString() + "','" + idFamilia + "','" + row.Cells["fechaCompra_test"].Value.ToString() + "', '" + row.Cells["fechaFabricacion_test"].Value.ToString() + "', '" + row.Cells["garantia_test"].Value.ToString() + "', '" + observaciones + "', '" + rmaTest + "')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                            }
                            else if (row.Cells["fechaFabricacion_test"].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                            {
                                String observaciones = "";

                                try
                                {
                                    observaciones = row.Cells["observ_test"].Value.ToString();

                                    if (observaciones != "")
                                    {
                                        query = "UPDATE linea_test_productos SET observaciones = '" + observaciones + "' WHERE " +
                                        "idTest_linea = '" + row.Cells["id_test"].Value.ToString() + "'";
                                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                                        mySqlCommand.ExecuteNonQuery();
                                    }
                                }
                                catch (NullReferenceException) { }
                            }
                        }
                        catch (NullReferenceException) { }
                    }
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al actualizar los datos de Test. Contacte con FTP Computers.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        //Metodo que rellena el datagrid a partir de una rma recibido y carga dinamicamente tanto su proveedor como la fecha.
        public void rellenarDataGridViewTest(ComboBox cmbRMA_test, DataGridView dgvTest, TextBox tb_proveedor, TextBox tbMoPed_test, ComboBox cmbFechaEntrega_test, TextBox tbObservaciones_test, TextBox tbNumCamion_test, TextBox tbDescripcion_test, Label lblNumTests_test, String nDevolucion, int agrupar, TextBox tbObservacionesOficina_test)
        {
            int contador = 0, unidadesTotalesAgrupar = 0, unidades = 0, numEntradas = 0, error = 0;
            String rmaTest = cmbRMA_test.Text;
            Boolean wo = false;
            dgvTest.Columns["woPortugal_test"].Visible = false;

            //Cerramos todas las ventanas que no sean la principal para evitar posibles errores
            try
            {
                List<Form> formList = new List<Form>();
                dgvTest.Enabled = true;

                foreach (Form form in Application.OpenForms.Cast<Form>())
                {
                    if (form.Name != "Interfaz_Principal" && form.Name != "vntLogin")
                    {
                        formList.Add(form);
                    }
                }

                foreach (Form form in formList)
                {
                    form.Close();
                }
            }
            catch (Exception) { }

            try
            {
                dgvTest.Rows.Clear();
                cmbFechaEntrega_test.Items.Clear();

                dgvTest.Columns["fechaCompra_test"].ReadOnly = false;
                dgvTest.Columns["fechaFabricacion_test"].ReadOnly = false;
                dgvTest.Columns["unidades_test"].ReadOnly = false;
                dgvTest.Columns["observ_test"].ReadOnly = false;

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                //Parte consulta-------

                if (nDevolucion != "")
                {
                    rmaTest = sacaRMAPorNDevolucion(nDevolucion);
                    cmbRMA_test.Text = rmaTest;

                    if(rmaTest == "")
                    {
                        error = 1; goto finCargaTest;
                    }
                }

                query = "SELECT estado FROM cabeceras_rma WHERE rma = '" + rmaTest + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    if (mySqlDataReader["estado"].ToString() == "Abonado")
                    {
                        DialogResult confirmar = MessageBox.Show("ESTE RMA YA HA SIDO ABONADO, por lo tanto no se puede modificar.\n Es importante que lo mismo que se le transmitió al cliente " +
                            "este siempre reflejado de la misma forma en el programa.\n\nSolo puede visualizar la información.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                        dgvTest.Columns["fechaCompra_test"].ReadOnly = true;
                        dgvTest.Columns["fechaFabricacion_test"].ReadOnly = true;
                        dgvTest.Columns["unidades_test"].ReadOnly = true;
                        dgvTest.Columns["observ_test"].ReadOnly = true;
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT Test FROM pallet_lote WHERE rma = '" + rmaTest + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    int testRealizado = int.Parse(mySqlDataReader["Test"].ToString());
                    if (testRealizado == 1)
                    {
                        DialogResult confirmar = MessageBox.Show("Este RMA ya ha sido cerrado anteriormente. ¿Desea reabrir el RMA?",
                                   "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                        if (confirmar == DialogResult.No)
                        {
                            mySqlDataReader.Close();
                            goto finCargaTest;
                        }
                    }
                }
                else
                {
                    mySqlDataReader.Close();

                    query = "SELECT rma FROM cabeceras_rma WHERE rma = '" + rmaTest + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Close();
                        MessageBox.Show("Este RMA NO ha sido validado, por lo que no puede ser tratado.\n\n" +
                                                "Cualquier problema respecto a esto habla con el encargado de validar los RMA's.",
                                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        goto finCargaTest;
                    }
                    mySqlDataReader.Close();
                }
                mySqlDataReader.Close();

                String nombre = "", fechaEntrega = "";

                query = "SELECT cabeceras_rma.fechaEntrega, cabeceras_rma.observaciones, cabeceras_rma.observacionesTest, cabeceras_rma.moPed, cabeceras_rma.numEntradas, clientes.nombre, " +
                 "pallet_lote.numero_pallet, pallet_lote.bultos FROM cabeceras_rma " +
                 "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                 "INNER JOIN pallet_lote ON cabeceras_rma.rma = pallet_lote.rma " +
                 "WHERE cabeceras_rma.rma  = '" + rmaTest + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                //Lo ponemos de nuevo normal por si acaso
                tbDescripcion_test.BackColor = SystemColors.Control;
                tbNumCamion_test.BackColor = SystemColors.Control;

                tbDescripcion_test.Cursor = Cursors.IBeam;
                tbNumCamion_test.Cursor = Cursors.IBeam;

                dgvTest.Columns["numEntrada_test"].Visible = false;

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    numEntradas = int.Parse(mySqlDataReader["numEntradas"].ToString());

                    if (numEntradas > 1)
                    {
                        tbDescripcion_test.BackColor = Color.FromArgb(249, 231, 159);
                        tbNumCamion_test.BackColor = Color.FromArgb(249, 231, 159);

                        tbDescripcion_test.Cursor = Cursors.Help;
                        tbNumCamion_test.Cursor = Cursors.Help;

                        dgvTest.Columns["numEntrada_test"].Visible = true;
                    }
                    else
                    {
                        tbObservacionesOficina_test.Text = mySqlDataReader["observaciones"].ToString();
                    }

                    nombre = mySqlDataReader["nombre"].ToString();
                    tb_proveedor.Text = nombre;
                    fechaEntrega = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                    cmbFechaEntrega_test.Items.Add (fechaEntrega + " - 1");
                    tbObservaciones_test.Text = mySqlDataReader["observacionesTest"].ToString();
                    tbMoPed_test.Text = mySqlDataReader["moPed"].ToString();

                    if (mySqlDataReader["numero_pallet"].ToString() != "-" && mySqlDataReader["bultos"].ToString() != "-")
                    {
                        tbDescripcion_test.Text = mySqlDataReader["numero_pallet"].ToString() + ": " + mySqlDataReader["bultos"].ToString();
                    }
                }
                else
                {
                    fechaEntrega = "";
                    tb_proveedor.Text = nombre;
                    cmbFechaEntrega_test.Items.Clear();
                    tbObservaciones_test.Text = "";
                    tbObservacionesOficina_test.Text = "";
                    tbMoPed_test.Text = "";
                    tbNumCamion_test.Text = "";
                    tbDescripcion_test.Text = "";
                }
                mySqlDataReader.Close();

                query = "SELECT cabecera_camion.NCamion, transporte.nombreEmpresa " +
                         "FROM cabecera_camion " +
                         "INNER JOIN transporte ON transporte.idTransporte = cabecera_camion.idTransporte " +
                         "INNER JOIN linea_Camion ON cabecera_camion.idCamion = linea_camion.idCamion " +
                         "WHERE linea_camion.rma = '" + rmaTest + "' AND (linea_camion.numEntrada = 0 OR linea_camion.numEntrada = 1)";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    tbNumCamion_test.Text = mySqlDataReader["NCamion"].ToString() + ". " + mySqlDataReader["nombreEmpresa"].ToString();
                }
                else
                {
                    tbNumCamion_test.Text = "Agencia";
                }
                mySqlDataReader.Close();

                query = "SELECT woPortugal FROM lineas_rma WHERE rma = '" + rmaTest + "' AND woPortugal != ''";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    wo = true;
                    dgvTest.Columns["woPortugal_test"].Visible = true;
                }
                mySqlDataReader.Close();

                //Si tiene más de un número de entrada buscaremos la última entrada para mostrarla de primeras
                if (numEntradas > 1)
                {
                    query = "SELECT fecha, numCamion, informacion, numEntrada FROM entradas WHERE rma = '" + rmaTest + "' ORDER BY numEntrada ASC";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            try
                            {
                                cmbFechaEntrega_test.Items.Add(mySqlDataReader["fecha"].ToString().Substring(0, 10) + " - " + mySqlDataReader["numEntrada"].ToString());
                            }
                            catch (MySql.Data.Types.MySqlConversionException) { }
                        }
                    }
                    mySqlDataReader.Close();

                    tbNumCamion_test.Text = ""; tbDescripcion_test.Text = "";
                }
                else
                {
                    cmbFechaEntrega_test.SelectedIndex = (cmbFechaEntrega_test.Items.Count - 1);
                }

                //consulta con agrupación
                if (agrupar == 1)
                {
                    query = "SELECT idLineas_rma, lineas_rma.CMMF, referencia, descripcion, nombreFamilia, idFamilia, lineas_rma.llegada, COUNT(*) as unidades " +
                        "FROM lineas_rma " +
                        "INNER JOIN ref_cmmf_fam ON lineas_rma.CMMF = ref_cmmf_fam.cmmf " +
                        "INNER JOIN familias ON ref_cmmf_fam.codigoFamilia = familias.idFamilia " +
                        "WHERE lineas_rma.rma = '" + rmaTest + "' " +
                        "GROUP BY cmmf, referencia " +
                        "ORDER BY idLineas_rma";
                }
                else
                {
                    query = "SELECT idLineas_rma, lineas_rma.CMMF, referencia, descripcion, woPortugal, nombreFamilia, idFamilia, lineas_rma.llegada " +
                        "FROM lineas_rma " +
                        "INNER JOIN ref_cmmf_fam ON lineas_rma.referencia = ref_cmmf_fam.referenciaProducto " +
                        "INNER JOIN familias ON ref_cmmf_fam.codigoFamilia = familias.idFamilia " +
                        "WHERE lineas_rma.rma = '" + rmaTest + "' " +
                        "GROUP BY idLineas_rma";
                }
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;

                    while (mySqlDataReader.Read())
                    {
                        String id = mySqlDataReader["idLineas_rma"].ToString();
                        String cmmf = mySqlDataReader["CMMF"].ToString();
                        String referencia = mySqlDataReader["referencia"].ToString();
                        String descripcion = mySqlDataReader["descripcion"].ToString();
                        String woPortugal = "";

                        if (agrupar == 0)
                        {
                            woPortugal = mySqlDataReader["woPortugal"].ToString();
                        }

                        String familia = mySqlDataReader["nombreFamilia"].ToString();
                        String idFamilia = mySqlDataReader["idFamilia"].ToString();
                        String llegada = mySqlDataReader["llegada"].ToString();

                        String familiaCompleta = idFamilia + ". " + familia;

                        //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                        index = dgvTest.Rows.Add();

                        dgvTest.Rows[index].Cells["id_test"].Value = id;
                        dgvTest.Rows[index].Cells["cmmf_test"].Value = cmmf;
                        dgvTest.Rows[index].Cells["cmmf_test"].Value = cmmf;
                        dgvTest.Rows[index].Cells["refProducto_test"].Value = referencia;
                        dgvTest.Rows[index].Cells["descripcion_test"].Value = descripcion;
                        dgvTest.Rows[index].Cells["familia_test"].Value = familiaCompleta;
                        dgvTest.Rows[index].Cells["fechaCompra_test"].Value = "N";
                        dgvTest.Rows[index].Cells["unidades_test"].Value = 1;
                        dgvTest.Rows[index].Cells["unidadesTotales_test"].Value = 1;

                        if (agrupar == 1)
                        {
                            unidades = int.Parse(mySqlDataReader["unidades"].ToString());
                            dgvTest.Rows[index].Cells["unidadesTotales_test"].Value = unidades;
                            unidadesTotalesAgrupar += unidades;
                        }
                        else if(woPortugal != "")
                        {
                            dgvTest.Rows[index].Cells["woPortugal_test"].Value = woPortugal;
                        }

                        if (llegada == "Incidencia")
                        {
                            if(agrupar == 0)
                            {
                                foreach (DataGridViewCell cell in dgvTest.Rows[index].Cells)
                                {
                                    cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                                    cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                                }
                            }
                            
                            contador--;
                        }
                        else if (llegada == "Insertada")
                        {
                            foreach (DataGridViewCell cell in dgvTest.Rows[index].Cells)
                            {
                                //Si la columna es la del botón de realizar el test pondrá los colores distintos
                                if (cell == dgvTest.Rows[index].Cells["test_test"])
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
                        }

                        if (wo && woPortugal == "")
                        {
                            dgvTest.Rows[index].Cells["woPortugal_test"].Style.BackColor = Color.FromArgb(255, 197, 0);
                            dgvTest.Rows[index].Cells["woPortugal_test"].Style.SelectionBackColor = Color.FromArgb(255, 197, 0);
                        }

                        contador++;
                        dgvTest.Rows[index].Cells["contador_test"].Value = contador;                        
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT idTest_linea, observaciones FROM linea_test_productos WHERE rma = '" + cmbRMA_test.Text + "' AND observaciones = 'SOBRANTE NO SEB'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;

                    while (mySqlDataReader.Read())
                    {
                        index = dgvTest.Rows.Add();

                        dgvTest.Rows[index].Cells["id_test"].Value = mySqlDataReader["idTest_linea"].ToString();
                        dgvTest.Rows[index].Cells["observ_test"].Value = mySqlDataReader["observaciones"].ToString();

                        foreach (DataGridViewCell cell in dgvTest.Rows[index].Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                        }
                    }
                }
                mySqlDataReader.Close();

                foreach(DataGridViewRow row in dgvTest.Rows)
                {
                    String cmmf = "EJEMPLOOOO";
                    try
                    {
                        cmmf = row.Cells["cmmf_test"].Value.ToString();
                    }
                    catch (NullReferenceException) {}

                    query = "SELECT estadoSAP FROM ref_cmmf_fam WHERE cmmf = '" + cmmf + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        //Si está relleno significa que está descatologado, ya sea con la nomenclatura que sea
                        if(mySqlDataReader["estadoSAP"].ToString() != "")
                        {
                            row.Cells["conclusion_test"].Style.BackColor = Color.LightSkyBlue;
                        }
                    }
                    mySqlDataReader.Close();
                }

            finCargaTest:
                if(error == 1)
                {
                    MessageBox.Show("El número de devolución introducido no tiene ningún RMA asignado.\n\nPor favor, revise que está bien introducido.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al cargar los datos del RMA seleccionado.\n\nERROR: " + ex.Message + ".\n\nPor favor, contacte con FTP Computers",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
            
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if(agrupar == 1)
                {
                    compruebaTestRealizadosAgrupados(dgvTest, cmbRMA_test, lblNumTests_test, unidadesTotalesAgrupar, agrupar);
                }
                else
                {
                    compruebaTestsRealizados(dgvTest, lblNumTests_test, contador, numEntradas);
                }
            }
        }
       
        public void compruebaTestsRealizados(DataGridView dgvTest, Label lblNumTests_test, int totalProductos, int numEntradas)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                int testRealizados = 0;
                String idPalletQuery = "0";
                String diaActual = DateTime.Today.ToString("dd/MM/yyyy"), diaTest = "";
                Font negrita = new Font(dgvTest.Font, FontStyle.Bold);

                for (int i = 0; i < dgvTest.RowCount; i++)
                {
                    query = "SELECT linea_test_productos.idFamilia, linea_test_productos.idPallet, linea_test_productos.idPalletPNT, codigoIris, conclusion, conclusionFinal, fechaCompra, fechaFabricacion, garantia, observaciones, numEntrada, familias.nombreFamilia, linea_test_productos.diaTest " +
                        "FROM linea_test_productos " +
                        "INNER JOIN familias ON linea_test_productos.idFamilia = familias.idFamilia " +
                        "WHERE idTest_linea = '" + dgvTest.Rows[i].Cells["id_test"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        String familia = mySqlDataReader["idFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString();
                        String conclusion = mySqlDataReader["conclusion"].ToString();
                        String conclusionFinal = mySqlDataReader["conclusionFinal"].ToString();
                        String idPallet = mySqlDataReader["idPallet"].ToString();
                        String idPalletAnterior = mySqlDataReader["idPalletPNT"].ToString();
                        int numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString());

                        try
                        {
                            diaTest = mySqlDataReader["diaTest"].ToString().ToString().Substring(0, 10);
                        }
                        catch (Exception) { }

                        idPalletQuery = idPallet;

                        if (idPalletAnterior != "0")
                        {
                            idPalletQuery = idPalletAnterior;
                        }

                        //Si se trata del pallet 1 significa que está eliminada
                        /*
                        if(idPallet == "1")
                        {
                            testRealizados--;
                        }
                        else
                        {
                            testRealizados++;
                        }
                        */
                        testRealizados++;

                        if (conclusion != "")
                        {
                            dgvTest.Rows[i].Cells["test_test"].Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                            dgvTest.Rows[i].Cells["test_test"].Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);
                        }

                        if (conclusionFinal != "")
                        {
                            dgvTest.Rows[i].Cells["conclusion_test"].Value = conclusionFinal;
                        }
                        else
                        {
                            dgvTest.Rows[i].Cells["conclusion_test"].Value = conclusion;
                        }

                        dgvTest.Rows[i].Cells["familia_test"].Value = familia;
                        dgvTest.Rows[i].Cells["codigoIris_test"].Value = mySqlDataReader["codigoIris"].ToString();
                        dgvTest.Rows[i].Cells["observ_test"].Value = mySqlDataReader["observaciones"].ToString();

                        if(mySqlDataReader["fechaCompra"].ToString() == "")
                        {
                            dgvTest.Rows[i].Cells["fechaCompra_test"].Value = "N";
                        }
                        else
                        {
                            dgvTest.Rows[i].Cells["fechaCompra_test"].Value = mySqlDataReader["fechaCompra"].ToString();
                        }

                        dgvTest.Rows[i].Cells["fechaFabricacion_test"].Value = mySqlDataReader["fechaFabricacion"].ToString();
                        dgvTest.Rows[i].Cells["garantia_test"].Value = mySqlDataReader["garantia"].ToString();

                        dgvTest.Rows[i].Cells["unidades_test"].Value = 1;
                        dgvTest.Rows[i].Cells["unidadesTotales_test"].Value = 1;

                        if(numEntradas > 1)
                        {
                            dgvTest.Rows[i].Cells["numEntrada_test"].Value = numEntrada;
                        }

                        if(diaActual != diaTest)
                        {
                            foreach (DataGridViewCell cell in dgvTest.Rows[i].Cells)
                            {
                                cell.Style.Font = negrita;
                            }
                        }

                        mySqlDataReader.Close();

                        query = "SELECT tipoPallet, nombrePallet FROM `pallets` " +
                        "WHERE idPallet = '" + idPalletQuery + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            if (mySqlDataReader["tipoPallet"].ToString() == "PA")
                            {
                                dgvTest.Rows[i].Cells["conclusion_test"].Style.ForeColor = Color.FromArgb(255, 244, 67, 54);
                            }
                            else if (mySqlDataReader["tipoPallet"].ToString() == "PPA")
                            {
                                dgvTest.Rows[i].Cells["conclusion_test"].Style.ForeColor = Color.FromArgb(255, 33, 150, 243);
                            }

                            dgvTest.Rows[i].Cells["palletDestino_test"].Value = mySqlDataReader["nombrePallet"].ToString();

                            if (mySqlDataReader["nombrePallet"].ToString() == "Eliminado")
                            {
                                testRealizados--;
                            }
                        }
                        mySqlDataReader.Close();
                    }
                    mySqlDataReader.Close();

                    query = "SELECT idArticulo FROM tiempo_test_aux WHERE idArticulo = '" + dgvTest.Rows[i].Cells["id_test"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        foreach (DataGridViewCell cell in dgvTest.Rows[i].Cells)
                        {
                            if (dgvTest.Rows[i].Cells["test_test"] != cell)
                            {
                                /*cell.Style.BackColor = Color.FromArgb(255, 245, 176, 65);
                                cell.Style.SelectionBackColor = Color.FromArgb(255, 248, 196, 113);*/
                                cell.Style.BackColor = Color.FromArgb(237, 187, 153);
                                cell.Style.SelectionBackColor = Color.FromArgb(235, 152, 78);
                                cell.Style.SelectionForeColor = Color.Black;
                            }

                        }
                    }
                    mySqlDataReader.Close();
                }

                lblNumTests_test.Text = testRealizados+"/"+totalProductos;

                String observacion = "";
                int posFilaEliminada = 0;

                for (int i = 0; i < dgvTest.Rows.Count; i++)
                {
                    if (dgvTest.Rows[i].Cells["fechaCompra_test"].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                    {
                        posFilaEliminada = i;

                        try
                        {
                            observacion = dgvTest.Rows[i].Cells["observ_test"].Value.ToString();
                        }
                        catch (NullReferenceException) { }
                        
                        if (observacion != "")
                        {
                            for (int x = 0; x < dgvTest.Rows.Count; x++)
                            {
                                if (dgvTest.Rows[x].Cells["id_test"].Value.ToString() == observacion &&
                                dgvTest.Rows[x].Cells["fechaCompra_test"].Style.BackColor == Color.FromArgb(255, 210, 180, 222))
                                {
                                    DataGridViewRow row = dgvTest.Rows[x];
                                    dgvTest.Rows.RemoveAt(x);
                                    dgvTest.Rows.Insert(posFilaEliminada + 1, row);
                                }
                            }
                        }
                    }
                }

                //Para renumerar las filas, debido a que se han intercambiado algunas posiciones
                for (int i = 0; i < dgvTest.RowCount; i++)
                {
                    dgvTest.Rows[i].Cells["contador_test"].Value = (i + 1);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al comprobar que tests están ya realizados. Por favor, contacte con FTP Computers.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void compruebaTestRealizadosAgrupados(DataGridView dgvTest, ComboBox tbRMA_test, Label lblNumTests_test, int totalProductos, int agrupar)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                int testRealizados = 0;
                int contTest, unidades = 0, unidadesTotales = 0, index = 0;
                Boolean parcial = false;

                int rowCount = dgvTest.RowCount;

                for (int i = 0; i < rowCount; i++)
                {
                    contTest = 0;
                    query = "SELECT linea_test_productos.idFamilia, linea_test_productos.idPallet, codigoIris, conclusion, conclusionFinal, fechaCompra, fechaFabricacion, garantia, observaciones, familias.nombreFamilia, COUNT(*) AS unidades " +
                            "FROM linea_test_productos " +
                            "INNER JOIN familias ON linea_test_productos.idFamilia = familias.idFamilia " +
                            "WHERE rma = '" + tbRMA_test.Text + "' AND cmmf = '" + dgvTest.Rows[i].Cells["cmmf_test"].Value.ToString() + "' " +
                            "GROUP BY linea_test_productos.idPallet";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    unidadesTotales = int.Parse(dgvTest.Rows[i].Cells["unidadesTotales_test"].Value.ToString());

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            String familia = mySqlDataReader["idFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString();
                            String conclusion = mySqlDataReader["conclusion"].ToString();
                            String conclusionFinal = mySqlDataReader["conclusion"].ToString();
                            String idPallet = mySqlDataReader["idPallet"].ToString();
                            unidades = int.Parse(mySqlDataReader["unidades"].ToString());

                            if ((unidades + contTest) == unidadesTotales)
                            {
                                parcial = false;
                                index = i;
                            }
                            else
                            {
                                parcial = true;
                                index = dgvTest.Rows.Add();
                            }

                            testRealizados += unidades;

                            if (conclusion != "")
                            {
                                dgvTest.Rows[index].Cells["test_test"].Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                                dgvTest.Rows[index].Cells["test_test"].Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);
                            }

                            if (conclusionFinal != "")
                            {
                                dgvTest.Rows[index].Cells["conclusion_test"].Value = conclusionFinal;
                            }
                            else
                            {
                                dgvTest.Rows[index].Cells["conclusion_test"].Value = conclusion;
                            }

                            dgvTest.Rows[index].Cells["familia_test"].Value = familia;
                            dgvTest.Rows[index].Cells["codigoIris_test"].Value = mySqlDataReader["codigoIris"].ToString();
                            dgvTest.Rows[index].Cells["observ_test"].Value = mySqlDataReader["observaciones"].ToString();

                            if (mySqlDataReader["fechaCompra"].ToString() == "")
                            {
                                dgvTest.Rows[index].Cells["fechaCompra_test"].Value = "N";
                            }
                            else
                            {
                                dgvTest.Rows[index].Cells["fechaCompra_test"].Value = mySqlDataReader["fechaCompra"].ToString();
                            }

                            dgvTest.Rows[index].Cells["fechaFabricacion_test"].Value = mySqlDataReader["fechaFabricacion"].ToString();
                            dgvTest.Rows[index].Cells["garantia_test"].Value = mySqlDataReader["garantia"].ToString();

                            dgvTest.Rows[index].Cells["unidades_test"].Value = unidades;
                            dgvTest.Rows[index].Cells["unidadesTotales_test"].Value = unidades;

                            contTest += unidades;

                            if (parcial)
                            {
                                dgvTest.Rows[index].Cells["contador_test"].Value = (dgvTest.RowCount + 1);
                                dgvTest.Rows[index].Cells["id_test"].Value = dgvTest.Rows[i].Cells["id_test"].Value;
                                dgvTest.Rows[index].Cells["cmmf_test"].Value = dgvTest.Rows[i].Cells["cmmf_test"].Value;
                                dgvTest.Rows[index].Cells["refProducto_test"].Value = dgvTest.Rows[i].Cells["refProducto_test"].Value;
                                dgvTest.Rows[index].Cells["descripcion_test"].Value = dgvTest.Rows[i].Cells["descripcion_test"].Value;
                                dgvTest.Rows[index].Cells["familia_test"].Value = dgvTest.Rows[i].Cells["familia_test"].Value;
                                dgvTest.Rows[index].Cells["fechaCompra_test"].Value = dgvTest.Rows[i].Cells["fechaCompra_test"].Value;
                                /*
                                DataGridViewRow row = dgvTest.Rows[index];
                                dgvTest.Rows.RemoveAt(index);
                                dgvTest.Rows.Insert(i, row);
                                */
                            }

                            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                            query = "SELECT tipoPallet, nombrePallet FROM `pallets` WHERE idPallet = '" + idPallet + "'";
                            /*
                            query = "SELECT tipoPallet, nombrePallet FROM `pallets` INNER JOIN linea_test_productos ON pallets.idPallet = linea_test_productos.idPallet " +
                                    "WHERE cmmf = '" + dgvTest.Rows[index].Cells["cmmf_test"].Value.ToString() + "' AND " +
                                    "referenciaProductoTest = '" + dgvTest.Rows[index].Cells["refProducto_test"].Value.ToString() + "' " +
                                    "AND conclusion = '" + dgvTest.Rows[index].Cells["conclusion_test"].Value.ToString() + "'" +
                                    "AND rma = '" + tbRMA_test.Text + "'";
                            */
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Read();

                                if (mySqlDataReader2["tipoPallet"].ToString() == "PA")
                                {
                                    dgvTest.Rows[index].Cells["conclusion_test"].Style.ForeColor = Color.FromArgb(255, 244, 67, 54);
                                }
                                else if (mySqlDataReader2["tipoPallet"].ToString() == "PPA")
                                {
                                    dgvTest.Rows[index].Cells["conclusion_test"].Style.ForeColor = Color.FromArgb(255, 33, 150, 243);
                                }

                                dgvTest.Rows[index].Cells["palletDestino_test"].Value = mySqlDataReader2["nombrePallet"].ToString();

                                if (mySqlDataReader2["nombrePallet"].ToString() == "Eliminado")
                                {
                                    testRealizados -= unidades;
                                    totalProductos -= unidades;
                                }

                            }
                            mySqlDataReader2.Close();
                        }

                        if (contTest != unidadesTotales)
                        {
                            dgvTest.Rows[i].Cells["unidades_test"].Value = 1;
                            dgvTest.Rows[i].Cells["unidadesTotales_test"].Value = unidadesTotales - contTest;
                        }
                    }
                    mySqlDataReader.Close();

                    query = "SELECT idArticulo FROM tiempo_test_aux WHERE idArticulo = '" + dgvTest.Rows[i].Cells["id_test"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        foreach (DataGridViewCell cell in dgvTest.Rows[i].Cells)
                        {
                            if (dgvTest.Rows[i].Cells["test_test"] != cell)
                            {
                                /*cell.Style.BackColor = Color.FromArgb(255, 245, 176, 65);
                                cell.Style.SelectionBackColor = Color.FromArgb(255, 248, 196, 113);*/
                                cell.Style.BackColor = Color.FromArgb(237, 187, 153);
                                cell.Style.SelectionBackColor = Color.FromArgb(235, 152, 78);
                                cell.Style.SelectionForeColor = Color.Black;
                            }

                        }
                    }
                    mySqlDataReader.Close();
                }

                foreach (DataGridViewRow row in dgvTest.Rows)
                {
                    //Si el id del pallet es 1 significa que la línea está eliminada, así que la mostraré en rojo
                    String palletDestino = "";
                    try
                    {
                        palletDestino = row.Cells["palletDestino_test"].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    if (palletDestino == "Eliminado")
                    {
                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                        }
                    }
                }


                lblNumTests_test.Text = testRealizados + "/" + totalProductos;

                String observacion = "";
                int posFilaEliminada = 0;

                for (int i = 0; i < dgvTest.Rows.Count; i++)
                {
                    if (dgvTest.Rows[i].Cells["fechaCompra_test"].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                    {
                        posFilaEliminada = i;
                        observacion = dgvTest.Rows[i].Cells["observ_test"].Value.ToString();

                        if (observacion != "")
                        {
                            for (int x = 0; x < dgvTest.Rows.Count; x++)
                            {
                                if (dgvTest.Rows[x].Cells["id_test"].Value.ToString() == observacion &&
                                dgvTest.Rows[x].Cells["fechaCompra_test"].Style.BackColor == Color.FromArgb(255, 210, 180, 222))
                                {
                                    DataGridViewRow row = dgvTest.Rows[x];
                                    dgvTest.Rows.RemoveAt(x);
                                    dgvTest.Rows.Insert(posFilaEliminada + 1, row);
                                }
                            }
                        }
                    }
                }

                int posFila = 0;
                //Recorremos el dgv.
                for (int i = 0; i < dgvTest.Rows.Count; i++)
                {
                    posFila = dgvTest.Rows[i].Index;
                    //Se guarda la posición de la línea eliminada.

                    for (int x = (posFila + 1); x < dgvTest.Rows.Count; x++)
                    {
                        //Si la línea es eliminada se comprueba si el campo de observación es el id de una línea insertada o no.
                        if (dgvTest.Rows[x].Cells["cmmf_test"].Value.ToString() == dgvTest.Rows[i].Cells["cmmf_test"].Value.ToString() && x > posFila)
                        {
                            DataGridViewRow row = dgvTest.Rows[x];
                            dgvTest.Rows.RemoveAt(x);
                            dgvTest.Rows.Insert(posFila + 1, row);
                        }
                    }
                }

                for (int i = 0; i < dgvTest.RowCount; i++)
                {
                    dgvTest.Rows[i].Cells["contador_test"].Value = (i + 1);
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al comprobar que tests están ya realizados. Por favor, contacte con FTP Computers",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }

        public void rellenaDgvTest_hojaRutaEspecial(ComboBox cmbRMA_test, DataGridView dgvTest, ComboBox cmbFechaEntrega_test, TextBox tbProveedor_test, TextBox tbMoPed_test, TextBox tbNumCamion_test)
        {
            try
            {
                dgvTest.Rows.Clear();

                dgvTest.Columns["fechaCompra_test"].ReadOnly = false;
                dgvTest.Columns["fechaFabricacion_test"].ReadOnly = false;
                dgvTest.Columns["unidades_test"].ReadOnly = false;
                dgvTest.Columns["observ_test"].ReadOnly = false;

                String rma = cmbRMA_test.Text;

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                query = "SELECT cabecera_camion.NCamion, cabecera_camion.fechaEntrega, transporte.nombreEmpresa, cabeceras_rma.moPed, clientes.nombre " +
                    "FROM cabecera_camion " +
                    "INNER JOIN hoja_ruta_especiales ON cabecera_camion.idCamion = hoja_ruta_especiales.idCamion " +
                    "INNER JOIN transporte ON cabecera_camion.idTransporte = transporte.idTransporte " +
                    "INNER JOIN cabeceras_rma ON hoja_ruta_especiales.rma = cabeceras_rma.rma " +
                    "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                    "WHERE identificador = '" + rma + "' LIMIT 1";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    try
                    {
                        tbNumCamion_test.Text = mySqlDataReader["NCamion"].ToString() + ". " + mySqlDataReader["nombreEmpresa"].ToString();
                        tbMoPed_test.Text = mySqlDataReader["moPed"].ToString();
                        tbProveedor_test.Text = mySqlDataReader["nombre"].ToString();
                        cmbFechaEntrega_test.Items.Add(mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10) + " - 1");
                    }
                    catch (Exception) 
                    {
                        cmbFechaEntrega_test.Items.Add("1111/11/11 - 1");
                    }
                    
                    cmbFechaEntrega_test.SelectedIndex = 0;
                    cmbFechaEntrega_test.Enabled = false;
                }
                mySqlDataReader.Close();

                if (rma.Contains("ND"))
                {
                    query = "SELECT rma, nNumDoc FROM hoja_ruta_especiales WHERE identificador = '" + rma + "' ORDER BY nNumDoc ASC";
                }
                else
                {
                    query = "SELECT rma, nNumDoc FROM hoja_ruta_especiales WHERE identificador = '" + rma + "' ORDER BY rma ASC";
                }
                
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0, contador = 1;
                    String id = "", cmmf = "", referencia = "", woPortugal = "", descripcion = "", familia = "", idFamilia = "", llegada = "";
                    String familiaCompleta = idFamilia + ". " + familia;

                    while (mySqlDataReader.Read())
                    {
                        index = dgvTest.Rows.Add();
                        dgvTest.Rows[index].Cells["cmmf_test"].Value = mySqlDataReader["rma"].ToString();
                        dgvTest.Rows[index].Cells["cmmf_test"].Style.Font = new Font(dgvTest.Font, FontStyle.Bold);
                        dgvTest.Rows[index].Cells["refProducto_test"].Value = mySqlDataReader["nNumDoc"].ToString();
                        dgvTest.Rows[index].Cells["refProducto_test"].Style.Font = new Font(dgvTest.Font, FontStyle.Bold);

                        Boolean wo = false;

                        query = "SELECT woPortugal FROM lineas_rma WHERE rma = '" + mySqlDataReader["rma"].ToString() + "' AND woPortugal != ''";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            wo = true;
                            dgvTest.Columns["woPortugal_test"].Visible = true;
                        }
                        mySqlDataReader2.Close();

                        query = "SELECT idLineas_rma, lineas_rma.CMMF, referencia, woPortugal, descripcion, nombreFamilia, idFamilia, lineas_rma.llegada " +
                        "FROM lineas_rma " +
                        "INNER JOIN ref_cmmf_fam ON lineas_rma.referencia = ref_cmmf_fam.referenciaProducto " +
                        "INNER JOIN familias ON ref_cmmf_fam.codigoFamilia = familias.idFamilia " +
                        "WHERE lineas_rma.rma = '" + mySqlDataReader["rma"] + "' " +
                        "GROUP BY idLineas_rma";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            while (mySqlDataReader2.Read())
                            {
                                id = mySqlDataReader2["idLineas_rma"].ToString();
                                cmmf = mySqlDataReader2["CMMF"].ToString();
                                referencia = mySqlDataReader2["referencia"].ToString();
                                woPortugal = mySqlDataReader2["woPortugal"].ToString();
                                descripcion = mySqlDataReader2["descripcion"].ToString();
                                familia = mySqlDataReader2["nombreFamilia"].ToString();
                                idFamilia = mySqlDataReader2["idFamilia"].ToString();
                                llegada = mySqlDataReader2["llegada"].ToString();

                                familiaCompleta = idFamilia + ". " + familia;

                                //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                                index = dgvTest.Rows.Add();

                                dgvTest.Rows[index].Cells["id_test"].Value = id;
                                dgvTest.Rows[index].Cells["cmmf_test"].Value = cmmf;
                                dgvTest.Rows[index].Cells["cmmf_test"].Value = cmmf;
                                dgvTest.Rows[index].Cells["refProducto_test"].Value = referencia;
                                dgvTest.Rows[index].Cells["descripcion_test"].Value = descripcion;
                                dgvTest.Rows[index].Cells["familia_test"].Value = familiaCompleta;
                                dgvTest.Rows[index].Cells["fechaCompra_test"].Value = "N";
                                dgvTest.Rows[index].Cells["unidades_test"].Value = 1;
                                dgvTest.Rows[index].Cells["unidadesTotales_test"].Value = 1;

                                if(woPortugal != "")
                                {
                                    dgvTest.Rows[index].Cells["woPortugal_test"].Value = woPortugal;
                                }

                                if (llegada == "Incidencia")
                                {
                                    foreach (DataGridViewCell cell in dgvTest.Rows[index].Cells)
                                    {
                                        cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                                        cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                                    }

                                    contador--;
                                }
                                else if (llegada == "Insertada")
                                {
                                    foreach (DataGridViewCell cell in dgvTest.Rows[index].Cells)
                                    {
                                        //Si la columna es la del botón de realizar el test pondrá los colores distintos
                                        if (cell == dgvTest.Rows[index].Cells["test_test"])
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
                                }

                                if(woPortugal == "" && wo)
                                {
                                    dgvTest.Rows[index].Cells["woPortugal_test"].Style.BackColor = Color.FromArgb(255, 197, 0);
                                    dgvTest.Rows[index].Cells["woPortugal_test"].Style.SelectionBackColor = Color.FromArgb(255, 197, 0);
                                }

                                contador++;
                            }
                        }
                        else
                        {
                            dgvTest.Rows[index].Cells["refProducto_test"].Value = "CUIDADO";
                            dgvTest.Rows[index].Cells["descripcion_test"].Value = "ESTE RMA NO ESTÁ DOCUMENTADO, POR FAVOR, TRATADLO COMO HOJA EN BLANCO. PARA MAS INFORMACIÓN LLAMAD A OFICINA";

                            foreach (DataGridViewCell cell in dgvTest.Rows[index].Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(255, 139, 0);
                                cell.Style.SelectionBackColor = Color.FromArgb(255, 139, 0);
                            }
                        }

                        
                        dgvTest.Rows.Add();
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();

                compruebaTestRealizadosHojaRuta(dgvTest);
            }
            catch(Exception ex)
            {
                MessageBox.Show("Ha ocurrido un al cargar la hoja de ruta seleccionada.\n\nError: " + ex,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }

        private void compruebaTestRealizadosHojaRuta(DataGridView dgvTest)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                int testRealizados = 0;
                String idPalletQuery = "0";

                for (int i = 0; i < dgvTest.RowCount; i++)
                {
                    try
                    {
                        if (dgvTest.Rows[i].Cells["id_test"].Value.ToString().StartsWith("841"))
                        {
                            String familia = "", conclusion = "", conclusionFinal = "", idPallet = "", idPalletAnterior = "";
                            int numEntrada = 0;

                            query = "SELECT linea_test_productos.idFamilia, linea_test_productos.idPallet, linea_test_productos.idPalletPNT, codigoIris, conclusion, conclusionFinal, fechaCompra, fechaFabricacion, garantia, observaciones, numEntrada, familias.nombreFamilia " +
                                "FROM linea_test_productos " +
                                "INNER JOIN familias ON linea_test_productos.idFamilia = familias.idFamilia " +
                                "WHERE idTest_linea = '" + dgvTest.Rows[i].Cells["id_test"].Value.ToString() + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                familia = mySqlDataReader["idFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString();
                                conclusion = mySqlDataReader["conclusion"].ToString();
                                conclusionFinal = mySqlDataReader["conclusionFinal"].ToString();
                                idPallet = mySqlDataReader["idPallet"].ToString();
                                idPalletAnterior = mySqlDataReader["idPalletPNT"].ToString();
                                numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString());

                                idPalletQuery = idPallet;

                                if (idPalletAnterior != "0")
                                {
                                    idPalletQuery = idPalletAnterior;
                                }

                                testRealizados++;

                                if (conclusion != "")
                                {
                                    dgvTest.Rows[i].Cells["test_test"].Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                                    dgvTest.Rows[i].Cells["test_test"].Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);
                                }

                                if (conclusionFinal != "")
                                {
                                    dgvTest.Rows[i].Cells["conclusion_test"].Value = conclusionFinal;
                                }
                                else
                                {
                                    dgvTest.Rows[i].Cells["conclusion_test"].Value = conclusion;
                                }

                                //dgvTest.Rows[i].Cells["familia_test"].Value = familia;
                                dgvTest.Rows[i].Cells["codigoIris_test"].Value = mySqlDataReader["codigoIris"].ToString();
                                dgvTest.Rows[i].Cells["observ_test"].Value = mySqlDataReader["observaciones"].ToString();

                                if (mySqlDataReader["fechaCompra"].ToString() == "")
                                {
                                    dgvTest.Rows[i].Cells["fechaCompra_test"].Value = "N";
                                }
                                else
                                {
                                    dgvTest.Rows[i].Cells["fechaCompra_test"].Value = mySqlDataReader["fechaCompra"].ToString();
                                }

                                dgvTest.Rows[i].Cells["fechaFabricacion_test"].Value = mySqlDataReader["fechaFabricacion"].ToString();
                                dgvTest.Rows[i].Cells["garantia_test"].Value = mySqlDataReader["garantia"].ToString();

                                dgvTest.Rows[i].Cells["unidades_test"].Value = 1;
                                dgvTest.Rows[i].Cells["unidadesTotales_test"].Value = 1;

                                mySqlDataReader.Close();

                                query = "SELECT tipoPallet, nombrePallet FROM `pallets` " +
                                "WHERE idPallet = '" + idPalletQuery + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();

                                    if (mySqlDataReader["tipoPallet"].ToString() == "PA")
                                    {
                                        dgvTest.Rows[i].Cells["conclusion_test"].Style.ForeColor = Color.FromArgb(255, 244, 67, 54);
                                    }
                                    else if (mySqlDataReader["tipoPallet"].ToString() == "PPA")
                                    {
                                        dgvTest.Rows[i].Cells["conclusion_test"].Style.ForeColor = Color.FromArgb(255, 33, 150, 243);
                                    }

                                    dgvTest.Rows[i].Cells["palletDestino_test"].Value = mySqlDataReader["nombrePallet"].ToString();

                                    if (mySqlDataReader["nombrePallet"].ToString() == "Eliminado")
                                    {
                                        testRealizados--;
                                    }
                                }
                                mySqlDataReader.Close();
                            }
                            mySqlDataReader.Close();

                            /*
                            query = "SELECT idArticulo FROM tiempo_test_aux WHERE idArticulo = '" + dgvTest.Rows[i].Cells["id_test"].Value.ToString() + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                foreach (DataGridViewCell cell in dgvTest.Rows[i].Cells)
                                {
                                    if (dgvTest.Rows[i].Cells["test_test"] != cell)
                                    {
                                        //cell.Style.BackColor = Color.FromArgb(255, 245, 176, 65);
                                        //cell.Style.SelectionBackColor = Color.FromArgb(255, 248, 196, 113);
                                        cell.Style.BackColor = Color.FromArgb(237, 187, 153);
                                        cell.Style.SelectionBackColor = Color.FromArgb(235, 152, 78);
                                        cell.Style.SelectionForeColor = Color.Black;
                                    }

                                }
                            }
                            mySqlDataReader.Close();
                           */
                        }

                        //lblNumTests_test.Text = testRealizados + "/" + totalProductos;

                        String observacion = "";
                        int posFilaEliminada = 0;

                        for (int j = 0; j < dgvTest.Rows.Count; j++)
                        {
                            if (dgvTest.Rows[j].Cells["fechaCompra_test"].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                            {
                                posFilaEliminada = j;

                                try
                                {
                                    observacion = dgvTest.Rows[j].Cells["observ_test"].Value.ToString();
                                }
                                catch (NullReferenceException) { }

                                if (observacion != "")
                                {
                                    for (int x = 0; x < dgvTest.Rows.Count; x++)
                                    {
                                        if (dgvTest.Rows[x].Cells["id_test"].Value.ToString() == observacion &&
                                        dgvTest.Rows[x].Cells["fechaCompra_test"].Style.BackColor == Color.FromArgb(255, 210, 180, 222))
                                        {
                                            DataGridViewRow row = dgvTest.Rows[x];
                                            dgvTest.Rows.RemoveAt(x);
                                            dgvTest.Rows.Insert(posFilaEliminada + 1, row);
                                        }
                                    }
                                }
                            }
                        }
                    }
                    catch (NullReferenceException) { }
                }

                //Para renumerar las filas, debido a que se han intercambiado algunas posiciones
                int cont = 0;
                for (int j = 0; j < dgvTest.RowCount; j++)
                {
                    try
                    {
                        if (dgvTest.Rows[j].Cells["id_test"].Value.ToString() != "")
                        {
                            dgvTest.Rows[j].Cells["contador_test"].Value = (cont + 1);
                            cont++;
                        }
                    }
                    catch (NullReferenceException) { }
                }
            }
            catch (Exception) { }
        }

        public void buscaNumDocHojaRutaPortugal(String numDoc, DataGridView dgvTest)
        {
            foreach(DataGridViewRow row in dgvTest.Rows)
            {
                try
                {
                    if (row.Cells["refProducto_test"].Value.ToString() == numDoc)
                    {
                        row.Selected = true;
                        dgvTest.CurrentCell = row.Cells[0];
                    }
                }
                catch (NullReferenceException) { }
            }
        }

        public Boolean revisaPosibleConfirmacion(ComboBox cmbRMA_test, DataGridView dgvTest)
        {
            Boolean cambiar = true;

            try
            {
                if (dgvTest.RowCount != 0)
                {
                    Boolean confirmar = true;
                    String conclusion = "";

                    foreach (DataGridViewRow row in dgvTest.Rows)
                    {
                        try
                        {
                            conclusion = row.Cells["conclusion_test"].Value.ToString();
                        }
                        catch (NullReferenceException)
                        {
                            conclusion = "";
                        }

                        if (conclusion == "" && row.Cells["cmmf_test"].Style.BackColor != Color.FromArgb(255, 245, 183, 177))
                        {
                            confirmar = false;
                        }
                    }

                    if (confirmar)
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        query = "SELECT Test FROM pallet_lote WHERE rma = '" + cmbRMA_test.Text + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            if (mySqlDataReader["Test"].ToString() != "0")
                            {
                                confirmar = false;
                            }
                        }
                        mySqlDataReader.Close();

                        if (confirmar)
                        {

                            DialogResult confirm = MessageBox.Show("Se ha detectado que el RMA se ha terminado de tratar, pero no se ha confirmado.\n\n¿Deseas cambiar igualmente de RMA?",
                            "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                            if (confirm != DialogResult.Yes)
                            {
                                cambiar = false;
                            }
                        }

                    }
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al comproiobar si se puede confirmar el test. Contacta con FTP Computers.",
                         "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            return cambiar;
        }

        public void buscaReferenciaTest(DataGridView dgvTest, TextBox tbBuscarReferencia_test, Label lblTestsRefCmmf_test, String rma)
        {
            try
            {
                int error = 0, cont = 0, contTotal = 0;
                dgvTest.ClearSelection();
                dgvTest.CurrentCell = null;

                if (tbBuscarReferencia_test.Text == "")
                {
                    lblTestsRefCmmf_test.Text = "0/0";
                    error = 1; goto fin_buscarReferencia;
                }
                else
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    query = "SELECT idLineas_rma FROM lineas_rma WHERE rma = '" + rma + "' AND " +
                        "(referencia LIKE '%" + tbBuscarReferencia_test.Text + "%' OR codBarrasSeb = '" + tbBuscarReferencia_test.Text + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        Boolean bucle;
                        int index = 0;
                        List<DataGridViewRow> rowList = new List<DataGridViewRow>();
                        while (mySqlDataReader.Read())
                        {
                            bucle = true;

                            while (bucle)
                            {
                                try
                                {
                                    if (dgvTest.Rows[index].Cells["id_test"].Value.ToString() == mySqlDataReader["idLineas_rma"].ToString())
                                    {
                                        bucle = false;

                                        try
                                        {
                                            if (dgvTest.Rows[index].Cells["conclusion_test"].Value.ToString() != "")
                                            {
                                                cont++;
                                            }
                                        }
                                        catch (NullReferenceException) { }

                                        rowList.Add(dgvTest.Rows[index]);
                                        dgvTest.Rows.RemoveAt(index);
                                        contTotal++;
                                    }
                                    else
                                    {
                                        index++;
                                    }
                                }
                                catch (ArgumentOutOfRangeException) 
                                {
                                    index = 0;
                                    bucle = false;
                                }
                            }
                        }

                        foreach(DataGridViewRow row in rowList)
                        {
                            dgvTest.Rows.Insert(0, row);
                            dgvTest.Rows[0].Selected = true;
                        }

                        tbBuscarReferencia_test.Text = "";
                    }
                    mySqlDataReader.Close();

                    lblTestsRefCmmf_test.Text = cont + "/" + contTotal;
                }

            fin_buscarReferencia:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("Es necesario introducir algún dato para buscar.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al buscar los artículos. Por favor, contacte con FTP Computers.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void buscaCMMFTest(DataGridView dgvTest, TextBox tbBuscarCMMF_test, Label lblTestsRefCmmf_test, String rma)
        {
            try
            {
                int error = 0, cont = 0, contTotal = 0;
                dgvTest.ClearSelection();
                dgvTest.CurrentCell = null;

                if (tbBuscarCMMF_test.Text == "")
                {
                    lblTestsRefCmmf_test.Text = "0/0";
                    error = 1; goto fin_buscarReferencia;
                }
                else
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    query = "SELECT idLineas_rma FROM lineas_rma WHERE rma = '" + rma + "' AND " +
                        "(CMMF LIKE '%" + tbBuscarCMMF_test.Text + "%' OR codBarrasSeb = '" + tbBuscarCMMF_test.Text + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        Boolean bucle;
                        int index = 0;
                        List<DataGridViewRow> rowList = new List<DataGridViewRow>();

                        while (mySqlDataReader.Read())
                        {
                            bucle = true;

                            while (bucle)
                            {
                                if (dgvTest.Rows[index].Cells["id_test"].Value.ToString() == mySqlDataReader["idLineas_rma"].ToString())
                                {
                                    bucle = false;

                                    try
                                    {
                                        if (dgvTest.Rows[index].Cells["conclusion_test"].Value.ToString() != "")
                                        {
                                            cont++;
                                        }
                                    }
                                    catch (NullReferenceException) { }

                                    rowList.Add(dgvTest.Rows[index]);
                                    dgvTest.Rows.RemoveAt(index);
                                    contTotal++;
                                }
                                else
                                {
                                    index++;
                                }
                            }
                        }

                        foreach(DataGridViewRow row in rowList)
                        {
                            dgvTest.Rows.Insert(0, row);
                            dgvTest.Rows[0].Selected = true;
                        }

                        tbBuscarCMMF_test.Text = "";
                    }
                    mySqlDataReader.Close();

                    lblTestsRefCmmf_test.Text = cont + "/" + contTotal;
                }

            fin_buscarReferencia:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("Es necesario introducir algún dato para buscar.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al buscar los artículos. Por favor, contacte con FTP Computers.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public int insertTestIris(String idProducto, TextBox tbCMMF_testIris, TextBox tbFamilia_testIris, ComboBox cmbPallet_testIris, TextBox referencia, String codigoIris, String tiempoTardado, DataGridView dgv, DataGridViewCellEventArgs e, String conclusionFinal, int agrupar, ComboBox cmbRMA, int numEntrada, String idProductoAuxTiempoTardado)
        {
            int insertCorrecto = 0;
            int error = 0;
            String tipoPallet = cmbPallet_testIris.Text;
            String[] tipoPalletSplit = tipoPallet.Split('-');
            String conclusion = "", tipoEnvio = "";
            String terminacion = "test";
            int unidades = 1;
            Utiles utiles = new Utiles();

            String rmaCorrecto = cmbRMA.Text, hojaRuta = "";

            if ((rmaCorrecto.StartsWith("V") || rmaCorrecto.StartsWith("ND")) && dgv.Name == "dgvTest")
            {
                Boolean salir = false;
                int index = e.RowIndex;
                do
                {
                    index--;
                    if (dgv.Rows[index].Cells["cmmf_test"].Value.ToString().StartsWith("1826"))
                    {
                        hojaRuta = rmaCorrecto;
                        rmaCorrecto = dgv.Rows[index].Cells["cmmf_test"].Value.ToString();
                        salir = true;
                    }

                } while (!salir);

                //rmaCorrecto = dgv.Rows[(e.RowIndex - 1)].Cells["cmmf_test"].Value.ToString();
            }

            if(dgv.Name == "dgvAmznMkp_vo")
            {
                agrupar = 0;
                terminacion = "vo";
                try
                {
                    unidades = int.Parse(dgv.Rows[e.RowIndex].Cells["unidades_vo"].Value.ToString());
                    tipoEnvio = dgv.Rows[e.RowIndex].Cells["tipoEnvio_vo"].Value.ToString();
                }
                catch (NullReferenceException){}   
            }
            else if(agrupar == 1 || rmaCorrecto.Contains("HB-"))
            {
                unidades = int.Parse(dgv.Rows[e.RowIndex].Cells["unidades_test"].Value.ToString());
            }

            DateTime ahora = DateTime.Today;
            
            try
            {
            
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }
                if (mySqlConection3 == null) { mySqlConection3 = connection.conectar_mysql(); }

                if (idProducto == "noTiene")
                {
                    query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        idProducto = mySqlDataReader["idLineas_rma"].ToString();
                    }
                    mySqlDataReader.Close();

                    utiles = new Utiles();
                    idProducto = utiles.calculaUltimoDigitoCodigo(idProducto);
                }

                //Debido a que copian y pegan los códigos iris de los pdf cuando hay un espacio entre medias lo suprime, ej:
                //Si el código iris es el siguiente: 18X  6 Y5, al pegarlo se queda así 18X 6 Y5, así que comprobamos en la BBDD
                //si existe ese campo para cambiarlo al siguiente código 18X - 6 Y5
                query = "SELECT codigoIris FROM test_iris WHERE codigoIrisMal = '" + codigoIris + "'";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlDataReader = mySqlCommand2.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    codigoIris = mySqlDataReader["codigoIris"].ToString();
                }
                mySqlDataReader.Close();

                //Buscamos si el código iris introducido existe én la BBDD, si no existe significa que es un código iris erróneo y notificaremos al usuario
                query = "SELECT idTest FROM test_iris WHERE codigoIris = '" + codigoIris + "'";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlDataReader = mySqlCommand2.ExecuteReader();

                if (!mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Close();
                    error = 2; goto fin_insertTest;
                }
                mySqlDataReader.Close();

                query = "SELECT idPallet FROM pallets WHERE nombrePallet = '" + cmbPallet_testIris.Text + "'";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection3);
                mySqlDataReader = mySqlCommand2.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    String fechaCompra = "", fechaFabricacion = "", garantia = "";
                    try
                    {
                        fechaCompra = dgv.Rows[e.RowIndex].Cells["fechaCompra_" + terminacion].Value.ToString();
                        fechaFabricacion = dgv.Rows[e.RowIndex].Cells["fechaFabricacion_" + terminacion].Value.ToString();
                        garantia = dgv.Rows[e.RowIndex].Cells["garantia_" + terminacion].Value.ToString();
                    }
                    catch(NullReferenceException){}
                    
                    conclusion = calculaDestino(tipoPalletSplit[0], codigoIris, conclusionFinal);

                    mySqlDataReader.Read();

                    Boolean insertada = false;
                    //Compruebo si ya existe o no en la tabla, para hacer el update o el insert
                    if(agrupar == 1)
                    {
                        //Si el botón es verde significa que la línea ya ha sido insertada, por lo tanto se tratará de un update
                        if(dgv.Rows[e.RowIndex].Cells["test_test"].Style.BackColor == Color.FromArgb(255, 40, 180, 99))
                        {
                            insertada = true;
                        }
                    }
                    else
                    {
                        query = "SELECT idTest_linea FROM linea_test_productos WHERE idTest_linea = '" + idProducto + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();
                    }

                    if (mySqlDataReader2.HasRows || insertada)
                    {
                        mySqlDataReader2.Close();

                        int numOrden = 0;

                        Boolean bucle = false;

                        //_____________________________________________PARTE DE ACTUALIZAR EL NÚMERO DE ORDEN___________________________________________________________
                        if (agrupar == 1)
                        {
                            bucle = true;

                            query = "SELECT idTest_linea FROM linea_test_productos WHERE CMMF = '" + tbCMMF_testIris.Text + "' AND codigoIris = '" + dgv.Rows[e.RowIndex].Cells["codigoIris_test"].Value.ToString() + "' " +
                                "AND fechaFabricacion = '" + dgv.Rows[e.RowIndex].Cells["fechaFabricacion_test"].Value.ToString() + "' AND rma = '" + rmaCorrecto + "' AND " +
                                "idPallet = (SELECT idPallet FROM pallets WHERE nombrePallet = '" + dgv.Rows[e.RowIndex].Cells["palletDestino_test"].Value.ToString() + "')";
                        }
                        else if (rmaCorrecto.Contains("HB-") && dgv.Name == "dgvTest")
                        {
                            bucle = true;

                            query = "SELECT idTest_linea FROM linea_test_productos WHERE CMMF = '" + tbCMMF_testIris.Text + "' AND codigoIris = '" + dgv.Rows[e.RowIndex].Cells["codigoIris_test"].Value.ToString() + "' " +
                                "AND fechaFabricacion = '" + dgv.Rows[e.RowIndex].Cells["fechaFabricacion_test"].Value.ToString() + "' AND rma = '" + rmaCorrecto + "'";
                        }
                        else
                        {
                            numOrden = cargaNumOrden(mySqlDataReader["idPallet"].ToString(), idProducto, 1, 0);

                            query = "UPDATE linea_test_productos SET numOrden = '" + numOrden + "' " +
                                "WHERE idTest_linea = '" + idProducto + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                           
                        }

                        if (bucle)
                        {
                            MySqlConnection mySqlConnectionAux1 = new MySqlConnection();
                            mySqlConnectionAux1 = connection.conectar_mysql();
                            MySqlConnection mySqlConnectionAux2 = new MySqlConnection();
                            mySqlConnectionAux2 = connection.conectar_mysql();

                            mySqlCommand2 = new MySqlCommand(query, mySqlConnectionAux1);
                            MySqlDataReader mySqlDataReaderAux = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReaderAux.HasRows)
                            {
                                MySqlCommand mySqlCommandAux = new MySqlCommand();

                                while (mySqlDataReaderAux.Read())
                                {
                                    numOrden = cargaNumOrden(mySqlDataReader["idPallet"].ToString(), mySqlDataReaderAux["idTest_linea"].ToString(), 1, 0);

                                    query = "UPDATE linea_test_productos SET numOrden = '" + numOrden + "' " +
                                        "WHERE idTest_linea = '" + mySqlDataReaderAux["idTest_linea"].ToString() + "'";
                                    mySqlCommandAux = new MySqlCommand(query, mySqlConnectionAux2);
                                    mySqlCommandAux.ExecuteNonQuery();
                                }
                                connection.desconectar_mysql(mySqlConnectionAux1);
                                connection.desconectar_mysql(mySqlConnectionAux2);
                            }
                            mySqlDataReaderAux.Close();
                        }
                        //_______________________________________________________________________________________________________________________________________________

                        String actualizacionTiempo = "";

                        //Todo esto para que cuándo la línea haya estado eliminada (Por lo que está insertada en linea_test_productos, pero no tiene ningún tiempo ni test, 
                        //podamos guardar dicha información
                        if (agrupar != 1 && !rmaCorrecto.Contains("HB-"))
                        {
                            //Esta consulta es para ver si tiene tiempoAsociado, en caso de tenerlo no tocaremos nada, ya que queremos mantener su tiempoInicial
                            query = "SELECT horaInicioTest FROM linea_test_productos WHERE idTest_linea = '" + idProducto + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Read();

                                //Si no tiene significará que la línea estaba previamente eliminada, y han deshecho la eliminación
                                if(mySqlDataReader2["horaInicioTest"].ToString() == "00:00:00")
                                {
                                    mySqlDataReader2.Close();
                                    //Buscamos el tiempo inicial del test, a partir del 21/11/2025 quieren tenerlo en la línea guardado
                                    query = "SELECT tiempoInicio FROM tiempo_test_aux WHERE idArticulo = '" + idProducto + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                    DateTime tiempoFin = DateTime.Now;
                                    DateTime tiempoInicio = DateTime.Now;
                                    TimeSpan tiempoTardadoTS = tiempoFin - tiempoInicio;

                                    if (mySqlDataReader2.HasRows)
                                    {
                                        mySqlDataReader2.Read();
                                        tiempoInicio = DateTime.Parse(mySqlDataReader2["tiempoInicio"].ToString());

                                        tiempoTardadoTS = tiempoFin - tiempoInicio;
                                    }
                                    mySqlDataReader2.Close();
                                    tiempoTardado = tiempoTardadoTS.ToString().Substring(0, 8);

                                    actualizacionTiempo = ", horaInicioTest = '" + tiempoInicio.ToString("HH:mm:ss") + "', horaTest = '" + tiempoFin.ToString("HH:mm:ss") + "', tiempoTardado = '" + tiempoTardado + "'";
                                }
                                else
                                {
                                    mySqlDataReader2.Close();
                                }
                            }
                            else
                            {
                                mySqlDataReader2.Close();
                            }
                        }

                        query = "UPDATE linea_test_productos SET fechaCompra = '" + fechaCompra + "', " +
                            "fechaFabricacion = '" + fechaFabricacion + "', garantia = '" + garantia + "', " +
                            "codigoIris = '" + codigoIris + "', conclusion = '" + conclusion + "', " +
                            "idPallet = '" + mySqlDataReader["idPallet"].ToString() + "', idUser = '" + idUser + "', " +
                            "tiempoTardado = '" + tiempoTardado + "', diaTest = '" + ahora.ToString("d") + "', " +
                            "conclusionFinal = '" + conclusionFinal + "', numEntrada = '" + numEntrada + "', " +
                            "tipoEnvio = '" + tipoEnvio + "', fechaTest = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'" + actualizacionTiempo;

                        if(agrupar == 1)
                        {
                            //Actualizo la información en todos los registros con ese CMMF, debido a que ya he comprobado antes que si
                            //voy a hacer un update las unidades introducidas por el usuario deben de coincidir con el número de 
                            //registros ya metidos en la tabla linea_test_productos.
                            query += "WHERE CMMF = '" + tbCMMF_testIris.Text + "' AND codigoIris = '" + dgv.Rows[e.RowIndex].Cells["codigoIris_test"].Value.ToString() + "' " +
                                "AND fechaFabricacion = '" + dgv.Rows[e.RowIndex].Cells["fechaFabricacion_test"].Value.ToString() + "' AND rma = '" + rmaCorrecto + "' AND " +
                                "idPallet = (SELECT idPallet FROM pallets WHERE nombrePallet = '" + dgv.Rows[e.RowIndex].Cells["palletDestino_test"].Value.ToString() + "')";
                        }
                        else if (rmaCorrecto.Contains("HB-") && dgv.Name == "dgvTest")
                        {
                            query += "WHERE CMMF = '" + tbCMMF_testIris.Text + "' AND codigoIris = '" + dgv.Rows[e.RowIndex].Cells["codigoIris_test"].Value.ToString() + "' " +
                                "AND fechaFabricacion = '" + dgv.Rows[e.RowIndex].Cells["fechaFabricacion_test"].Value.ToString() + "' AND rma = '" + rmaCorrecto + "'";
                        }
                        else
                        {
                            query += "WHERE idTest_linea = '" + idProducto + "'";
                        }

                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        if (conclusion != "PA" && conclusion != "PPA" && conclusionFinal != "PA" && conclusionFinal != "PPA")
                        {
                            try
                            {
                                String pallet = cmbPallet_testIris.Text;
                                String palletEspecial = "";

                                if (cmbPallet_testIris.Text.Contains("PBT"))
                                {
                                    if (cmbPallet_testIris.Text.Contains("Planchas"))
                                    {
                                        pallet = cmbPallet_testIris.Text.Split('.')[0] + ". P/G";
                                    } 
                                    else
                                    {
                                        pallet = cmbPallet_testIris.Text.Split('.')[0] + "."  + cmbPallet_testIris.Text.Split('.')[1].Substring(0, 4);
                                    }
                                }
                                else if (cmbPallet_testIris.Text.Contains("Especial"))
                                {
                                    pallet = cmbPallet_testIris.Text.Split('.')[0].Replace("Especial", "ESP") + "." + cmbPallet_testIris.Text.Split('.')[1].Substring(0, 4);
                                    palletEspecial = cmbPallet_testIris.Text;
                                }

                                utiles.imprimirEtiquetaArticulo(idProducto, referencia.Text, tbCMMF_testIris.Text, idUser, pallet, rmaCorrecto, palletEspecial);
                            }
                            catch (Exception)
                            {
                                error = 1; goto fin_insertTest;
                            }
                        }

                        //Si ya se ha insertado algo de información de la línea entraba por el update, y no insertaba las demás unidades
                        if (dgv.Name == "dgvAmznMkp_vo" && unidades > 1)
                        {
                            unidades--;

                            for (int i = 0; i < unidades; i++)
                            {
                                query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();

                                    idProducto = mySqlDataReader2["idLineas_rma"].ToString();
                                }
                                mySqlDataReader2.Close();

                                utiles = new Utiles();
                                idProducto = utiles.calculaUltimoDigitoCodigo(idProducto);

                                //Buscamos el tiempo inicial del test, a partir del 21/11/2025 quieren tenerlo en la línea guardado
                                query = "SELECT tiempoInicio FROM tiempo_test_aux WHERE idArticulo = '" + idProducto + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                DateTime tiempoFin = DateTime.Now;
                                DateTime tiempoInicio = DateTime.Now;
                                TimeSpan tiempoTardadoTS = tiempoFin-tiempoInicio;

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();
                                    tiempoInicio = DateTime.Parse(mySqlDataReader2["tiempoInicio"].ToString());

                                    tiempoTardadoTS = tiempoFin - tiempoInicio;
                                }
                                mySqlDataReader2.Close();
                                tiempoTardado = tiempoTardadoTS.ToString().Substring(0, 8);

                                numOrden = cargaNumOrden(mySqlDataReader["idPallet"].ToString(), idProducto, 0, 0);
                                
                                query = "INSERT INTO `linea_test_productos`(`idTest_linea`, `CMMF`, `referenciaProductoTest`, `idFamilia`, fechaCompra, fechaFabricacion, garantia, `codigoIris`, conclusion, `idPallet`, `rma`, `idUser`, `tiempoTardado`, `diaTest`, conclusionFinal, numOrden, numEntrada, tipoEnvio, horaInicioTest, horaTest) " +
                                            "VALUES ('" + idProducto + "', '" + tbCMMF_testIris.Text + "', '" + referencia.Text + "', '" + tbFamilia_testIris.Text + "', " +
                                            "'" + fechaCompra + "', '" + fechaFabricacion + "', '" + garantia + "', '" + codigoIris + "','" + conclusion + "', " +
                                            "'" + mySqlDataReader["idPallet"].ToString() + "', '" + rmaCorrecto + "', '" + idUser + "', '" + tiempoTardado + "', " +
                                            "'" + ahora.ToString("d") + "', '" + conclusionFinal + "', '" + numOrden + "', '" + numEntrada + "', '" + tipoEnvio + "', " +
                                            "'" + tiempoInicio.ToString("HH:mm:ss") + "', '" + tiempoFin.ToString("HH:mm:ss") + "')";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand2.ExecuteNonQuery();

                                //Al terminar el test si se trata de un artículo introducido a mano tendrá que insertarlo también 
                                //en la tabla de lineas_rma, para relacionar los ids correctamente.

                                query = "SELECT idLineas_rma FROM lineas_rma WHERE idLineas_rma = '" + idProducto + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (!mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Close();

                                    query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, referencia, " +
                                        "descripcion, mr, alarma, facturado, motivoRechazo, udPedido, udAnuladas, udAlbaran, codFamilia, subCodFamilia, descripcionMarca, llegada) VALUES " +
                                        "('" + idProducto + "','','" + rmaCorrecto + "','" + tbCMMF_testIris.Text + "','" + referencia.Text + "', " +
                                        "'','','','','','1','0','0','" + tbFamilia_testIris.Text + "','','','')";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();
                                }

                                mySqlDataReader2.Close();

                                if (conclusion != "PA" && conclusion != "PPA" && conclusionFinal != "PA" && conclusionFinal != "PPA")
                                {
                                    try
                                    {
                                        String pallet = cmbPallet_testIris.Text;
                                        String palletEspecial = "";

                                        if (cmbPallet_testIris.Text.Contains("PBT"))
                                        {
                                            if (cmbPallet_testIris.Text.Contains("Planchas"))
                                            {
                                                pallet = cmbPallet_testIris.Text.Split('.')[0] + ". P/G";
                                            }
                                            else
                                            {
                                                pallet = cmbPallet_testIris.Text.Split('.')[0] + "." + cmbPallet_testIris.Text.Split('.')[1].Substring(0, 4);
                                            }
                                        }
                                        else if (cmbPallet_testIris.Text.Contains("Especial"))
                                        {
                                            pallet = cmbPallet_testIris.Text.Split('.')[0].Replace("Especial", "ESP") + "." + cmbPallet_testIris.Text.Split('.')[1].Substring(0, 4);
                                            palletEspecial = cmbPallet_testIris.Text;
                                        }

                                        utiles.imprimirEtiquetaArticulo(idProducto, referencia.Text, tbCMMF_testIris.Text, idUser, pallet, rmaCorrecto, palletEspecial);
                                    }
                                    catch (Exception)
                                    {
                                        error = 1; goto fin_insertTest;
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        mySqlDataReader2.Close();

                        //Buscamos todos los ids en lineas rma de ese cmmf y ese rma que ya hayan sido asignados a un test, para coger
                        //los que falten, por lo que voy concatenando a la query las condicionales de que no pille ese.
                        String whereQueryIds = "";
                        if (agrupar == 1)
                        {
                            query = "SELECT idLineas_rma FROM lineas_rma INNER JOIN linea_test_productos ON " +
                                "lineas_rma.idLineas_rma = linea_test_productos.idTest_linea " +
                                "WHERE lineas_rma.CMMF = '" + tbCMMF_testIris.Text + "' AND lineas_rma.rma = '" + rmaCorrecto + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                while (mySqlDataReader2.Read())
                                {
                                    whereQueryIds += " AND idLineas_rma != '" + mySqlDataReader2["idLineas_rma"].ToString() + "'";
                                }
                            }
                            mySqlDataReader2.Close();
                        }

                        for (int i = 0; i < unidades; i++)
                        {
                            if (agrupar == 1)
                            {
                                query = "SELECT idLineas_rma FROM lineas_rma " +
                                "WHERE lineas_rma.CMMF = '" + tbCMMF_testIris.Text + "' AND lineas_rma.rma = '" + rmaCorrecto + "' " + whereQueryIds;
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();
                                    idProducto = mySqlDataReader2["idLineas_rma"].ToString();
                                    whereQueryIds += " AND idLineas_rma != '" + idProducto + "'";
                                }
                                mySqlDataReader2.Close();
                            }

                            if(idProductoAuxTiempoTardado == "")
                            {
                                idProductoAuxTiempoTardado = idProducto;
                            }

                            //Buscamos el tiempo inicial del test, a partir del 21/11/2025 quieren tenerlo en la línea guardado
                            query = "SELECT tiempoInicio FROM tiempo_test_aux WHERE idArticulo = '" + idProductoAuxTiempoTardado + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            DateTime tiempoFin = DateTime.Now;
                            DateTime tiempoInicio = DateTime.Now;
                            TimeSpan tiempoTardadoTS = tiempoFin - tiempoInicio;

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Read();
                                tiempoInicio = DateTime.Parse(mySqlDataReader2["tiempoInicio"].ToString());

                                tiempoTardadoTS = tiempoFin - tiempoInicio;
                            }
                            mySqlDataReader2.Close();
                            tiempoTardado = tiempoTardadoTS.ToString().Substring(0, 8);

                            int numOrden = cargaNumOrden(mySqlDataReader["idPallet"].ToString(), idProducto, 0, 0);

                            query = "INSERT INTO linea_test_productos (`idTest_linea`, `CMMF`, `referenciaProductoTest`, `idFamilia`, fechaCompra, fechaFabricacion, garantia, `codigoIris`, conclusion, `idPallet`, `rma`, `idUser`, `tiempoTardado`, `diaTest`, conclusionFinal, numOrden, numEntrada, tipoEnvio, fechaTest, horaInicioTest, horaTest) " +
                                        "VALUES ('" + idProducto + "', '" + tbCMMF_testIris.Text + "', '" + referencia.Text + "', '" + tbFamilia_testIris.Text + "', " +
                                        "'" + fechaCompra + "', '" + fechaFabricacion + "', '" + garantia + "', '" + codigoIris + "','" + conclusion + "', " +
                                        "'" + mySqlDataReader["idPallet"].ToString() + "', '" + rmaCorrecto + "', '" + idUser + "', '" + tiempoTardado + "', " +
                                        "'" + ahora.ToString("d") + "', '" + conclusionFinal + "', '" + numOrden + "', '" + numEntrada + "', '" + tipoEnvio + "', " +
                                        "'" + DateTime.Now.ToString("yyyy-MM-dd") + "', '" + tiempoInicio.ToString("HH:mm:ss") + "', '" + tiempoFin.ToString("HH:mm:ss") + "')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) VALUES " +
                                "('" + mySqlDataReader["idPallet"].ToString() + "', '" + idProducto + "', '" + numOrden + "')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            //Al terminar el test si se trata de un artículo introducido a mano tendrá que insertarlo también 
                            //en la tabla de lineas_rma, para relacionar los ids correctamente.
                            if (dgv.Name == "dgvAmznMkp_vo" || rmaCorrecto.Contains("HB-"))
                            {
                                String descripcion = "";
                                if (dgv.Name == "dgvTest" && rmaCorrecto.Contains("HB-"))
                                {
                                    descripcion = dgv.Rows[e.RowIndex].Cells["descripcion_test"].Value.ToString();
                                }

                                query = "SELECT idLineas_rma FROM lineas_rma WHERE idLineas_rma = '" + idProducto + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (!mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Close();

                                    query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, referencia, " +
                                        "descripcion, mr, alarma, facturado, motivoRechazo, udPedido, udAnuladas, udAlbaran, codFamilia, subCodFamilia, descripcionMarca, llegada) VALUES " +
                                        "('" + idProducto + "','','" + rmaCorrecto + "','" + tbCMMF_testIris.Text + "','" + referencia.Text + "', " +
                                        "'" + descripcion + "','','','','','1','0','0','" + tbFamilia_testIris.Text + "','','','')";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();
                                }

                                mySqlDataReader2.Close();

                                dgv.Rows[e.RowIndex].Cells["id_" + terminacion].Value = idProducto;
                            }

                            if (conclusion != "PA" && conclusion != "PPA" && conclusionFinal != "PA" && conclusionFinal != "PPA")
                            {
                                try
                                {
                                    String pallet = cmbPallet_testIris.Text;
                                    String palletEspecial = "";

                                    if (cmbPallet_testIris.Text.Contains("PBT"))
                                    {
                                        if (cmbPallet_testIris.Text.Contains("Planchas"))
                                        {
                                            pallet = cmbPallet_testIris.Text.Split('.')[0] + ". P/G";
                                        }
                                        else
                                        {
                                            pallet = cmbPallet_testIris.Text.Split('.')[0] + "." + cmbPallet_testIris.Text.Split('.')[1].Substring(0, 4);
                                        }
                                    }
                                    else if (cmbPallet_testIris.Text.Contains("Especial"))
                                    {
                                        int limit = 4;
                                        if (cmbPallet_testIris.Text.Split('.')[1].Length < 4)
                                        {
                                            limit = cmbPallet_testIris.Text.Split('.')[1].Length;
                                        }

                                        pallet = cmbPallet_testIris.Text.Split('.')[0].Replace("Especial", "ESP") + "." + cmbPallet_testIris.Text.Split('.')[1].Substring(0, limit);
                                        palletEspecial = cmbPallet_testIris.Text;
                                    }

                                    utiles.imprimirEtiquetaArticulo(idProducto, referencia.Text, tbCMMF_testIris.Text, idUser, pallet, rmaCorrecto, palletEspecial);
                                }
                                catch (Exception)
                                {
                                    error = 1; goto fin_insertTest;
                                }
                            }

                            if (i < unidades - 1)
                            {
                                query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();

                                    idProducto = mySqlDataReader2["idLineas_rma"].ToString();
                                }
                                mySqlDataReader2.Close();

                                utiles = new Utiles();
                                idProducto = utiles.calculaUltimoDigitoCodigo(idProducto);
                            }
                        }
                    }

                    insertCorrecto = 1;

                    if (tipoPalletSplit[0] == "PA")
                    {
                        dgv.Rows[e.RowIndex].Cells["conclusion_" + terminacion].Style.ForeColor = Color.FromArgb(255, 244, 67, 54);
                    } 
                    else if(tipoPalletSplit[0] == "PPA")
                    {
                        dgv.Rows[e.RowIndex].Cells["conclusion_" + terminacion].Style.ForeColor = Color.FromArgb(255, 33, 150, 243);
                    }
                }
                mySqlDataReader.Close();

                //Eliminamos el tiempo aux guardado previamente
                query = "DELETE FROM `tiempo_test_aux` WHERE idArticulo = '" + idProducto + "' OR idArticulo = '" + idProductoAuxTiempoTardado + "'";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlCommand2.ExecuteNonQuery();
                

                dgv.Rows[e.RowIndex].Cells["conclusion_" + terminacion].Value = conclusion;
                dgv.Rows[e.RowIndex].Cells["codigoIris_" + terminacion].Value = codigoIris;
                dgv.Rows[e.RowIndex].Cells["palletDestino_" + terminacion].Value = cmbPallet_testIris.Text;
                dgv.Rows[e.RowIndex].Cells["numEntrada_" + terminacion].Value = numEntrada;

                //Por defecto cogerá el tipo del pallet, para hacer el conteo en su determinada categoría
                String palletConclusionFinal = tipoPalletSplit[0];
                //En caso de que el pallet sea especial hará el conteo de su conclusión final, ya que en verdad se trata de esa conclusión,
                //solo que se pone en especial temporalmente.
                if (tipoPalletSplit[0] == "Especial")
                {
                    palletConclusionFinal = conclusionFinal;
                }

                insertHistorialArticulosHora(ahora, palletConclusionFinal, idUser, unidades);

                //Comprobamos si se ha guardado ya el primer artículo, para registrar la hora en caso de no estar todavía
                query = "SELECT horaPrimerArticulo FROM entradas_personal " +
                "WHERE idUsuario = '" + idUser + "' AND fecha = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlDataReader = mySqlCommand2.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    if(mySqlDataReader["horaPrimerArticulo"].ToString() == "")
                    {
                        mySqlDataReader.Close();
                        utiles.marcarEntrada(idUser, "Articulo", null);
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

                if (hojaRuta != "")
                {
                    Boolean insertar = true;

                    if (hojaRuta.Contains("ND"))
                    {
                        insertar = false;
                        int totalRealizados = 85252789;
                        int totalUnidades = 1231;

                        query = "SELECT COUNT(*) AS totalRealizados FROM linea_test_productos WHERE rma = '" + rmaCorrecto + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            totalRealizados = int.Parse(mySqlDataReader["totalRealizados"].ToString());
                        }
                        mySqlDataReader.Close();

                        query = "SELECT COUNT(*) AS totalUnidades FROM lineas_rma WHERE rma = '" + rmaCorrecto + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            totalUnidades = int.Parse(mySqlDataReader["totalUnidades"].ToString());
                        }
                        mySqlDataReader.Close();

                        if(totalRealizados == totalUnidades)
                        {
                            insertar = true;
                        }
                    }

                    if (insertar)
                    {
                        query = "UPDATE pallet_lote SET Test = 1 WHERE rma = '" + rmaCorrecto + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        query = "UPDATE cabeceras_rma SET fechaTest = '" + DateTime.Now.ToString("dd/MM/yyyy") + "', estado = 'Cerrado' WHERE rma = '" + rmaCorrecto + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUser + "', 'Confirmado el test del RMA: " + rmaCorrecto + " mediante el confirmado automático de hoja de ruta', " +
                            "'" + DateTime.Now + "', 'Test')";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        int totalRMAsRealizados = 0;
                        int totalRMAs = 0;

                        query = "SELECT COUNT(*) AS totalRealizados " +
                            "FROM cabeceras_rma " +
                            "INNER JOIN hoja_ruta_especiales ON cabeceras_rma.rma = hoja_ruta_especiales.rma " +
                            "WHERE (cabeceras_rma.estado = 'Cerrado' || cabeceras_rma.estado = 'Abonado') AND hoja_ruta_especiales.identificador = '" + hojaRuta + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            totalRMAsRealizados = int.Parse(mySqlDataReader["totalRealizados"].ToString());
                        }
                        mySqlDataReader.Close();

                        query = "SELECT COUNT(*) AS totalRealizados FROM hoja_ruta_especiales " +
                            "WHERE identificador = '" + hojaRuta + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            totalRMAs = int.Parse(mySqlDataReader["totalRealizados"].ToString());
                        }
                        mySqlDataReader.Close();

                        if(totalRMAsRealizados == totalRMAs)
                        {
                            insertCorrecto = 2;
                        }
                    }
                }

            fin_insertTest:
                switch (error)
                {
                    case 1:
                        query = "DELETE FROM linea_test_productos WHERE idTest_linea = '" + idProducto + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();
                        insertCorrecto = 0;
                        MessageBox.Show("Ha ocurrido un error al generar la etiqueta del artículo. Por favor, contacte con FTP Computers.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("Se ha insertado un código Iris inexistente, revise si se ha equivocado.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al insertar los datos del test. Por favor, contacte con FTP Computers.\n\n\nError producido: " + ex.Message,
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection3 != null) { connection.desconectar_mysql(mySqlConection3); mySqlConection3 = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        
            return insertCorrecto;
        }

        public int cargaNumOrden(String idPallet, String idArticulo, int edicion, int metodo)
        {
            //Metodo será 1 cuándo lo que estoy buscando es que me devuelva el número de orden de un artículo y será 0 cúando
            //quiero sacar el siguiente número correspondiente de un pallet.

            //A esta función o se le pasa un id de un artículo para sacar su número de orden
            //o se le pasa un id de un pallet para sacar el número de orden correspondiente.
            int numOrden = 1;
            Boolean cargarNumOrden = true;

            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            //Si edicion es igual a 1 significa que esta rehaciendo un test y es igual a 2 está rectificando una limpieza
            if(edicion != 0)
            {
                query = "SELECT relacion_num_orden.numOrden, relacion_num_orden.idPallet " +
                    "FROM relacion_num_orden " +
                    "WHERE idArticulo = '" + idArticulo + "' AND idPallet = '" + idPallet + "'";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                if (mySqlDataReader2.HasRows)
                {
                    mySqlDataReader2.Read();

                    if(mySqlDataReader2["idPallet"].ToString() == idPallet)
                    {
                        numOrden = int.Parse(mySqlDataReader2["numOrden"].ToString());
                        cargarNumOrden = false;
                    }
                    /* Como le paso el idPallet del pallet nuevo, al cual voy a cambiar el artículo, pues no encontraba rows, por que estaba buscando ese artículo con el pallet nuevo
                     * y el artículo está pero con el antiguo, por lo tanto nunca entraba por aquí, por lo que lo cambio, y lo pongo abajo, para que si tiene rows, significa que es el mismo, y si no tiene 
                     * rows, significa que es uno distinto.
                    else
                    {
                        mySqlDataReader2.Close();

                        query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + idArticulo + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();
                    }
                    */
                    mySqlDataReader2.Close();

                    if (edicion == 2)
                    {
                        query = "DELETE FROM relacion_num_orden " +
                            "WHERE idArticulo = '" + idArticulo + "' AND idPallet = '" + idPallet + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();
                    }
                }
                else
                {
                    mySqlDataReader2.Close();

                    if(edicion == 1)
                    {
                        query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + idArticulo + "'";
                    }
                    else if (edicion == 2)
                    {
                        query = "DELETE relacion_num_orden FROM relacion_num_orden " +
                            "INNER JOIN pallets ON relacion_num_orden.idPallet = pallets.idPallet WHERE idArticulo = '" + idArticulo + "' " +
                            "AND pallets.tipoPallet != 'PBT'";
                    }

                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlCommand2.ExecuteNonQuery();
                }
            }

            //Si queremos buscar un número de orden de un artículo y pallet concreto.
            if (metodo == 1)
            {
                query = "SELECT numOrden FROM relacion_num_orden WHERE idArticulo = '" + idArticulo + "' AND idPallet = '" + idPallet + "'";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                if (mySqlDataReader2.HasRows)
                {
                    mySqlDataReader2.Read();
                    numOrden = int.Parse(mySqlDataReader2["numOrden"].ToString());
                }

                mySqlDataReader2.Close();
            }
            //Si queremos buscar el número de orden siguiente que le corresponde a x pallet.
            else if(cargarNumOrden)
            {
                query = "SELECT numOrden FROM relacion_num_orden WHERE idPallet = '" + idPallet + "' ORDER BY numOrden ASC";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                if (mySqlDataReader2.HasRows)
                {
                    Boolean exit = false;
                    int cont = 1, numAnterior = 0;
                    while (mySqlDataReader2.Read() && !exit)
                    {
                        //Si encuentra un hueco entre los números de orden del pallet, le asignará ese hueco al 
                        //artículo, para que no quede descuadrado los contadores del contenidod del pallet.
                        if(cont != numAnterior && cont != int.Parse(mySqlDataReader2["numOrden"].ToString()))
                        {
                            numOrden = cont;
                            exit = true;
                        }
                        numAnterior = cont;
                        cont++;
                    }  
                    
                    //En el caso de que no haya encontrado un hueco le asignaremos el siguiente número correspondiente.
                    if(!exit)
                    {
                        //No se incrementa ahora porque al terminar la función ya lo incrementó, por lo que ya tiene el siguiente valor.
                        numOrden = cont;
                    }
                }
                mySqlDataReader2.Close();
            }

            if(edicion == 1)
            {
                query = "SELECT idArticulo FROM relacion_num_orden WHERE idArticulo = '" + idArticulo + "' AND idPallet = '" + idPallet + "'";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                if (mySqlDataReader2.HasRows)
                {
                    mySqlDataReader2.Close();
                    query = "UPDATE relacion_num_orden SET numOrden = '" + numOrden + "' " +
                    "WHERE idArticulo = '" + idArticulo + "' AND idPallet = '" + idPallet + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlCommand2.ExecuteNonQuery();
                }
                else
                {
                    mySqlDataReader2.Close();
                    query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) " +
                        "VALUES ('" + idPallet + "', '" + idArticulo + "', '" + numOrden + "')";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlCommand2.ExecuteNonQuery();
                }
            }

            return numOrden;
        }

        public void guardaObservaciones(TextBox tbObservaciones, ComboBox cmbRMA, int idUsuario)
        {
            int error = 0;

            try
            {
                if(cmbRMA.Text == "")
                {
                    error = 1; goto finGuardaObservaciones;
                }


                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "UPDATE cabeceras_rma SET observacionesTest = '" + tbObservaciones.Text + "' WHERE rma = '" + cmbRMA.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUsuario + "', 'Guardada la observación general: " + tbObservaciones.Text + " al RMA: " + cmbRMA.Text + "', " +
                            "'" + DateTime.Now + "', 'Test')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al guardar la observación, contacte con FTP Computers.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }

        finGuardaObservaciones:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha seleccionado ningún RMA al cual guardar la observación.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 0:
                    MessageBox.Show("Observación guardada correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
            }
        }

        public String calculaDestino(String tipoPallet, String codigoIris, String conclusionFinal)
        {
            String destino = "";

            switch (tipoPallet)
            {
                case "CH":
                    destino = "CH3";
                    break;

                case "C":
                case "Re":
                    if (codigoIris.Contains("Y5"))
                    {
                        destino = "R4";
                    }
                    else
                    {
                        destino = "R3";
                    }
                    break;

                case "PPA":
                    destino = "PPA";
                    break;

                case "PA":
                case "PAT":
                    destino = "PA";
                    break;

                case "PBT":
                    destino = "4";
                    break;

                case "PN":
                case "PNT":
                    destino = "PNT";
                    break;
                case "ST":
                    destino = "ST";
                    break;
                case "Especial":
                    destino = conclusionFinal;
                    break;
                case "IST":
                    destino = "IST";
                    break;
            }

            if (tipoPallet.Contains("PPA"))
            {
                destino = "PPA";
            }

            return destino;
        }

        public Boolean pausaTest(String idArticulo, int idFamilia, String textoIris, String tiempoInicio)
        {
            int numPregunta = 0;
            Boolean fin = true;
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }


                query = "SELECT idArticulo FROM tiempo_test_aux WHERE idArticulo = '" + idArticulo + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (!mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Close();

                    query = "SELECT numPregunta FROM test_iris WHERE idFamilia =" + idFamilia + " AND textoIris = '" + textoIris + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        numPregunta = int.Parse(mySqlDataReader["numPregunta"].ToString());
                    }
                    mySqlDataReader.Close();

                    query = "INSERT INTO tiempo_test_aux (idArticulo, idFamilia, numPregunta, tiempoInicio) " +
                                "VALUES('" + idArticulo + "', '" + idFamilia + "', '" + numPregunta + "', '" + tiempoInicio + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
                else
                {
                    mySqlDataReader.Close();
                } 
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al intentar pausar el test, por favor, contacte con FTP Computers",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                fin = false;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            return fin;
        }

        public void calculaGarantia(DataGridViewCellEventArgs e, DataGridView dgv)
        {
            int error = 0;
            String fechaFabricacion = "";

            String terminacion = "test";
            if(dgv.Name == "dgvAmznMkp_vo")
            {
                terminacion = "vo";
            }

            try
            {
                fechaFabricacion = dgv.Rows[e.RowIndex].Cells["fechaFabricacion_" + terminacion].Value.ToString();
            }
            catch (NullReferenceException) 
            {
                error = 2;  goto finCalculaGarantia;
            }
            

            if (fechaFabricacion.Length == 0)
            {
                goto finCalculaGarantia;
            }
            else if(fechaFabricacion.Length != 4)
            {
                error = 1; goto finCalculaGarantia;
            }

            String fechaActual = DateTime.Now.ToString();
            fechaActual = fechaActual.Substring(0, 10);
            String[] fechaSeparadaActual = fechaActual.Split('/');

            //no quiero poner ano
            int yearGarantia = (int.Parse(fechaSeparadaActual[2]) - 2);
            
            DateTimeFormatInfo dfi = DateTimeFormatInfo.CurrentInfo;
            Calendar calendar = dfi.Calendar;
            DateTime date = new DateTime(int.Parse(fechaSeparadaActual[2]), int.Parse(fechaSeparadaActual[1]), int.Parse(fechaSeparadaActual[0]));

            int weekGarantia = calendar.GetWeekOfYear(date, dfi.CalendarWeekRule, dfi.FirstDayOfWeek);
            int weekGarantiaFinal = 0;
            if (weekGarantia > 28)
            {
                weekGarantiaFinal = weekGarantia - 28;
            }
            else
            {
                yearGarantia--;
                weekGarantiaFinal = 28 - weekGarantia;
                weekGarantiaFinal = 52 - weekGarantiaFinal;
                
                
            }

            if(int.Parse(fechaFabricacion.Substring(2, 2)) < int.Parse(yearGarantia.ToString().Substring(2, 2)))
            {
                dgv.Rows[e.RowIndex].Cells["garantia_" + terminacion].Value = "N";
            }
            else
            {
                if (int.Parse(fechaFabricacion.Substring(2, 2)) > int.Parse(yearGarantia.ToString().Substring(2, 2)))
                {
                    dgv.Rows[e.RowIndex].Cells["garantia_" + terminacion].Value = "S";
                }
                else if (int.Parse(fechaFabricacion.Substring(0, 2)) < weekGarantiaFinal)
                {
                    dgv.Rows[e.RowIndex].Cells["garantia_" + terminacion].Value = "N";
                }
                else
                {
                    dgv.Rows[e.RowIndex].Cells["garantia_" + terminacion].Value = "S";
                }
            }
            
            finCalculaGarantia:

                if(error == 1)
                {
                    MessageBox.Show("No se ha introducido un formato de fecha de fabricación correcto",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else if(error == 2)
                {
                    dgv.Rows[e.RowIndex].Cells["garantia_" + terminacion].Value = "";
                }
        }

        public void insertHistorialArticulosHora(DateTime ahora, String tipoPallet, int idUserHistorial, int unidades)
        {
            MySqlConnection mySqlConnectionInsertHistorial1 = null;
            MySqlConnection mySqlConnectionInsertHistorial2 = null;

            try
            {
                if (mySqlConnectionInsertHistorial1 == null) { mySqlConnectionInsertHistorial1 = connection.conectar_mysql(); }
                if (mySqlConnectionInsertHistorial2 == null) { mySqlConnectionInsertHistorial2 = connection.conectar_mysql(); }

                //Buscamos en la BBDD si existe ya el registro de la hora creado
                String hora = DateTime.Now.ToString("hh");
                if (int.Parse(hora) < 6)
                {
                    hora = (int.Parse(hora) + 12).ToString();
                }

                hora += ":00";

                query = "SELECT idHistorico FROM historial_articulos_hora " +
                    "WHERE idUsuario = '" + idUserHistorial + "' AND hora = '" + hora + "' AND fecha = '" + ahora.ToString("d") + "'";
                mySqlCommand2 = new MySqlCommand(query, mySqlConnectionInsertHistorial1);
                mySqlDataReader = mySqlCommand2.ExecuteReader();

                //En caso de que no exista insertamos la nueva hora
                if (!mySqlDataReader.HasRows)
                {
                    query = "INSERT INTO historial_articulos_hora (idUsuario, hora, fecha, CH, C, PNT, PBT, PA, PPA, ST, IST, noSeb) " +
                        "VALUES ('" + idUserHistorial + "', '" + hora + "', '" + ahora.ToString("d") + "', '0', '0', '0', '0', '0', '0', '0', '0', '0')";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConnectionInsertHistorial2);
                    mySqlCommand2.ExecuteNonQuery();
                }
                mySqlDataReader.Close();

                //Comprobamos si el tipo de pallet tiene especificación, Ej:
                //CH-1 no lo tiene, por lo que cogeremos tal cual la información de tipoPalletSplit[0]
                //Sin embargo, PBT Planchas-1 si tiene, así que habrá que hacer otro split para coger solo PBT
                if (tipoPallet.Contains(" "))
                {
                    String[] datosTipoPallet = tipoPallet.Split(' ');
                    tipoPallet = datosTipoPallet[0];

                    if(tipoPallet == "PN")
                    {
                        tipoPallet = "PNT";
                    }
                }

                if(tipoPallet != "Especial")
                {
                    //Antes el pallet era de tipo Re, ahora es C, hacemos esto para que no falle con los anteriores.
                    if(tipoPallet == "Re")
                    {
                        tipoPallet = "C";
                    }else if(tipoPallet == "PAT")
                    {
                        tipoPallet = "PA";
                    }

                    //Incrementamos en una unidad el campo del pallet de destino, ej:
                    //Si lo ha mandado a CH-6, sacamos CH, entonces en el campo CH incrementamos uno
                    query = "UPDATE historial_articulos_hora SET " + tipoPallet + " = (" + tipoPallet + " + " + unidades + ") " +
                        "WHERE idUsuario = '" + idUserHistorial + "' AND hora = '" + hora + "' AND fecha = '" + ahora.ToString("d") + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConnectionInsertHistorial1);
                    mySqlCommand2.ExecuteNonQuery();
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al insertar en el historial de artículos x hora. Por favor, contacte con FTP Computers.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            if (mySqlConnectionInsertHistorial1 != null) { connection.desconectar_mysql(mySqlConnectionInsertHistorial1); mySqlConnectionInsertHistorial1 = null; }
            if (mySqlConnectionInsertHistorial2 != null) { connection.desconectar_mysql(mySqlConnectionInsertHistorial2); mySqlConnectionInsertHistorial2 = null; }
        }

        public void rectificaProduccion(String destinoAnterior, DataGridView dgv, int idUsuario)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if (destinoAnterior == "Especial")
                {
                    destinoAnterior = dgv.Rows[ePrincipal.RowIndex].Cells["conclusion_test"].Value.ToString();
                }
                else if (destinoAnterior.Contains("PPA"))
                {
                    destinoAnterior = "PPA";
                }

                DateTime dateTime = DateTime.Today;
                String hora = DateTime.Now.ToString("hh");
                if (int.Parse(hora) < 7)
                {
                    hora = (int.Parse(hora) + 12).ToString();
                }

                hora += ":00";

                //Compruebo si tiene algún artículo contabilizado en la misma hora que rehace el test con el destino anterior, para 
                //reducir en uno la contabilización, debido a que ha cambiado el destino y hacerlo lo más real posible.
                query = "SELECT * FROM historial_articulos_hora WHERE idUsuario = '" + idUsuario + "' " +
                    "AND hora = '" + hora + "' AND fecha = '" + dateTime.ToString("d") + "' AND " + destinoAnterior + " != 0";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Close();
                    query = "UPDATE historial_articulos_hora SET " + destinoAnterior + " = (" + destinoAnterior + " - 1) " +
                    "WHERE idUsuario = '" + idUsuario + "' AND hora = '" + hora + "' AND fecha = '" + dateTime.ToString("d") + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
                else
                {
                    //Si no tiene ninguno busco en todo el día una hora en la que haya al menos una unidad contabilizada de ese destino,
                    //cojiendo la última hora en la que se ha contabilizado una unidad de ese tipo.
                    mySqlDataReader.Close();

                    query = "SELECT * FROM historial_articulos_hora WHERE idUsuario = '" + idUsuario + "' " +
                    " AND fecha = '" + dateTime.ToString("d") + "' AND " + destinoAnterior + " != 0 ORDER BY hora DESC";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        String horaQuery = mySqlDataReader["hora"].ToString();
                        mySqlDataReader.Close();

                        query = "UPDATE historial_articulos_hora SET " + destinoAnterior + " = (" + destinoAnterior + " - 1) " +
                        "WHERE idUsuario = '" + idUsuario + "' AND hora = '" + horaQuery + "' AND fecha = '" + dateTime.ToString("d") + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                    mySqlDataReader.Close();
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al rectificar la producción. Por favor, contacte con FTP Computers.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void buscaInformacionEntrada(String fechaEntrada, String rma, TextBox tbNumCamion_test, TextBox tbDescripcion_test, TextBox tbObservacionesOficina_test)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if(fechaEntrada.Split(' ')[2] == "1")
                {
                    query = "SELECT cabecera_camion.NCamion, transporte.nombreEmpresa, pallet_lote.numero_pallet, pallet_lote.bultos " +
                        "FROM cabecera_camion " +
                        "INNER JOIN transporte ON cabecera_camion.idTransporte = transporte.idTransporte " +
                        "INNER JOIN linea_camion ON cabecera_camion.idCamion = linea_camion.idCamion " +
                        "INNER JOIN pallet_lote ON linea_camion.rma = pallet_lote.rma " +
                        "WHERE pallet_lote.rma = '" + rma + "'";
                }
                else
                {
                    query = "SELECT numCamion, informacion FROM entradas WHERE numEntrada = '" + fechaEntrada.Split(' ')[2] + "' AND rma = '" + rma + "'";
                }

                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                   
                    if (fechaEntrada.Split(' ')[2] == "1")
                    {
                        tbNumCamion_test.Text = mySqlDataReader["NCamion"].ToString() + ". " + mySqlDataReader["nombreEmpresa"].ToString();
                        tbDescripcion_test.Text = mySqlDataReader["numero_pallet"].ToString() + ": " + mySqlDataReader["bultos"].ToString();
                    }
                    else
                    {
                        tbNumCamion_test.Text = mySqlDataReader["numCamion"].ToString();
                        tbDescripcion_test.Text = mySqlDataReader["informacion"].ToString();
                    }
                }
                mySqlDataReader.Close();

                if (fechaEntrada.Split(' ')[2] == "1")
                {
                    query = "SELECT observaciones AS observ FROM cabeceras_rma WHERE rma = '" + rma + "'";
                }
                else
                {
                    query = "SELECT observacionesAbono as observ FROM entradas WHERE rma = '" + rma + "' AND numEntrada = '" + fechaEntrada.Split(' ')[2] + "'";
                }
                    
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    tbObservacionesOficina_test.Text = mySqlDataReader["observ"].ToString();
                }
                else
                {
                    tbObservacionesOficina_test.Text = "";
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar los datos asociados a la entrada seleccionada. Por favor, contacte con FTP Computers.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        //--------------------------------------------------PARTE DE LIMPIEZA-------------------------------------------------------
        public void cargaInfoLimpieza(TextBox tbFecha_limpieza, TextBox tbManipulador_limpieza, int idUsuario)
        {
            String fechaActual = DateTime.Now.ToString();
            fechaActual = fechaActual.Substring(0, 10);
            tbFecha_limpieza.Text = fechaActual;

            String usuario = "";

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT username FROM usuarios WHERE idUser = '" + idUsuario + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    usuario = mySqlDataReader["username"].ToString();
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar la información principal de limpieza. Por favor, contacte con FTP Computers",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                usuario = idUsuario + ". " + usuario;
                tbManipulador_limpieza.Text = usuario;
            }
        }

        public void cargaArticuloLimpieza(DataGridView dgvLimpieza, TextBox tbArticulo_limpieza)
        {
            int error = 1;

            try
            {
                for (int i = 0; i < dgvLimpieza.RowCount; i++)
                {
                    if (dgvLimpieza.Rows[i].Cells["id_limpieza"].Value.ToString() == tbArticulo_limpieza.Text)
                    {
                        foreach (DataGridViewCell cell in dgvLimpieza.Rows[i].Cells)
                        {
                            cell.Style.SelectionBackColor = Color.FromArgb(240, 178, 122);
                            cell.Style.SelectionForeColor = Color.Black;
                        }
                        DataGridViewRow row = dgvLimpieza.Rows[i];
                        dgvLimpieza.Rows.RemoveAt(i);
                        dgvLimpieza.Rows.Insert(0, row);
                        dgvLimpieza.Rows[0].Selected = true;
                        error = 0;

                        tbArticulo_limpieza.Text = "";
                    }
                }
                for (int i = 1; i < dgvLimpieza.RowCount; i++)
                {
                    foreach (DataGridViewCell cell in dgvLimpieza.Rows[i].Cells)
                    {
                        cell.Style.SelectionBackColor = Color.FromArgb(46, 139, 200);
                    }
                    dgvLimpieza.Rows[i].Selected = false;
                }

                if (error == 1)
                {
                    MessageBox.Show("El artículo introducido no pertenece a este pallet de limpieza temporal.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al leer el artículo seleccionado. Por favor, contacte con FTP Computers",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void cargaComboBoxLimpieza(ComboBox cmbPalletDestinoB_limpieza, ComboBox cmbPalletDestinoRe_limpieza, ComboBox cmbPalletDestinoCH_limpieza)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT nombrePallet, color FROM pallets WHERE tipoPallet = 'PB' AND cerrado = 0 AND (limpieza = 'Si' OR nombrePallet LIKE '%NS%' " +
                    "OR nombrePallet LIKE '%SA%' OR nombrePallet LIKE '%CE%')";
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

                    cmbPalletDestinoB_limpieza.DataSource = pallets;
                    cmbPalletDestinoB_limpieza.DisplayMember = "nombrePallet";
                    cmbPalletDestinoB_limpieza.ValueMember = "colorPallet";

                    cmbPalletDestinoB_limpieza.DrawMode = DrawMode.OwnerDrawVariable;
                    cmbPalletDestinoB_limpieza.SelectedItem = null;
                }
                mySqlDataReader.Close();

                query = "SELECT nombrePallet, color FROM pallets WHERE tipoPallet = 'C' AND cerrado = 0";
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

                    cmbPalletDestinoRe_limpieza.DataSource = pallets;
                    cmbPalletDestinoRe_limpieza.DisplayMember = "nombrePallet";
                    cmbPalletDestinoRe_limpieza.ValueMember = "colorPallet";

                    cmbPalletDestinoRe_limpieza.DrawMode = DrawMode.OwnerDrawVariable;
                    cmbPalletDestinoRe_limpieza.SelectedItem = null;
                }
                mySqlDataReader.Close();

                query = "SELECT nombrePallet, color FROM pallets WHERE (tipoPallet = 'CH' OR tipoPallet = 'IST' OR tipoPallet = 'Especial') AND cerrado = 0";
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

                    cmbPalletDestinoCH_limpieza.DataSource = pallets;
                    cmbPalletDestinoCH_limpieza.DisplayMember = "nombrePallet";
                    cmbPalletDestinoCH_limpieza.ValueMember = "colorPallet";

                    cmbPalletDestinoCH_limpieza.DrawMode = DrawMode.OwnerDrawVariable;
                    cmbPalletDestinoCH_limpieza.SelectedItem = null;
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar los comboBox de los pallets destino de limpieza. Por favor, contacte con FTP Computers.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void cargaDgvLimpieza(DataGridView dgvLimpieza, TextBox tbCodigoBarras_limpieza, TextBox tbPallet_limpieza, Label lblContadorRealizados_limpieza)
        {
            dgvLimpieza.Rows.Clear();

            String idTest_linea = "", cmmf = "", referenciaProductoTest = "", rma = "", conclusion = "", username = "", observacionesLimpieza = "", idArticulo;
            int index = 0, idUserLimpieza = 0, error = 0, limpiezasRealizadas = 0, totalArticulos = 0, contador = 1;

           try
           {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                query = "SELECT nombrePallet, tipoPallet, cerrado " +
                    "FROM pallets " +
                    "WHERE idPallet = '" + tbCodigoBarras_limpieza.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    {
                        if(mySqlDataReader["tipoPallet"].ToString() != "PBT")
                        {
                            error = 1; goto fin_cargaDgvLimpieza;
                        }
                        else if(mySqlDataReader["cerrado"].ToString() == "False")
                        {
                            error = 3; goto fin_cargaDgvLimpieza;
                        }
                        tbPallet_limpieza.Text = mySqlDataReader["nombrePallet"].ToString();
                    }
                }
                else
                {
                    error = 2; goto fin_cargaDgvLimpieza;
                }
                mySqlDataReader.Close();

                query = "SELECT idArticulo, numOrden " +
                    "FROM relacion_num_orden " +
                    "WHERE idPallet = '" + tbCodigoBarras_limpieza.Text + "' ORDER BY numOrden ASC";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        idArticulo = mySqlDataReader["idArticulo"].ToString();

                        query = "SELECT idTest_linea, CMMF, referenciaProductoTest, rma, conclusion, usuarios.idUser, username, observacionesLimpieza, idUserLimpieza " +
                            "FROM linea_test_productos " +
                            "INNER JOIN usuarios ON linea_test_productos.idUser = usuarios.idUser " +
                            "WHERE idTest_linea = '" + idArticulo + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            idTest_linea = mySqlDataReader2["idTest_linea"].ToString();
                            cmmf = mySqlDataReader2["CMMF"].ToString();
                            referenciaProductoTest = mySqlDataReader2["referenciaProductoTest"].ToString();
                            rma = mySqlDataReader2["rma"].ToString();
                            conclusion = mySqlDataReader2["conclusion"].ToString();
                            username = mySqlDataReader2["idUser"].ToString() + ". " + mySqlDataReader2["username"].ToString();
                            observacionesLimpieza = mySqlDataReader2["observacionesLimpieza"].ToString();
                            idUserLimpieza = int.Parse(mySqlDataReader2["idUserLimpieza"].ToString());

                            mySqlDataReader2.Close();
                        }
                        else
                        {
                            mySqlDataReader2.Close();

                            query = "SELECT idProducto, cmmf, referencia, rma, destino, usuarios.idUser, username, observacionesLimpieza, idUserLimpieza " +
                                "FROM mercancia_parcel " +
                                "INNER JOIN usuarios ON mercancia_parcel.idUser = usuarios.idUser " +
                                "WHERE idProducto = '" + idArticulo + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Read();

                                idTest_linea = mySqlDataReader2["idProducto"].ToString();
                                cmmf = mySqlDataReader2["cmmf"].ToString();
                                referenciaProductoTest = mySqlDataReader2["referencia"].ToString();
                                rma = mySqlDataReader2["rma"].ToString();
                                conclusion = mySqlDataReader2["destino"].ToString();
                                username = mySqlDataReader2["idUser"].ToString() + ". " + mySqlDataReader2["username"].ToString();
                                observacionesLimpieza = mySqlDataReader2["observacionesLimpieza"].ToString();
                                idUserLimpieza = int.Parse(mySqlDataReader2["idUserLimpieza"].ToString());

                                mySqlDataReader2.Close();
                            }
                            else
                            {
                                mySqlDataReader2.Close();

                                query = "SELECT idLineasRoturas, cmmf, referencia, rma, destinoLimpieza, usuarios.idUser, username, observacionesLimpieza, idUserLimpieza " +
                                "FROM lineas_roturas " +
                                "INNER JOIN usuarios ON lineas_roturas.idUser = usuarios.idUser " +
                                "WHERE idLineasRoturas = '" + idArticulo + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();

                                    idTest_linea = mySqlDataReader2["idLineasRoturas"].ToString();
                                    cmmf = mySqlDataReader2["cmmf"].ToString();
                                    referenciaProductoTest = mySqlDataReader2["referencia"].ToString();
                                    rma = mySqlDataReader2["rma"].ToString();
                                    conclusion = mySqlDataReader2["destinoLimpieza"].ToString();
                                    username = mySqlDataReader2["idUser"].ToString() + ". " + mySqlDataReader2["username"].ToString();
                                    observacionesLimpieza = mySqlDataReader2["observacionesLimpieza"].ToString();
                                    idUserLimpieza = int.Parse(mySqlDataReader2["idUserLimpieza"].ToString());

                                    mySqlDataReader2.Close();
                                }
                                else
                                {
                                    mySqlDataReader2.Close();
                                }
                            }
                        }

                        index = dgvLimpieza.Rows.Add();

                        dgvLimpieza.Rows[index].Cells["contador_limpieza"].Value = contador;
                        dgvLimpieza.Rows[index].Cells["id_limpieza"].Value = idTest_linea;
                        dgvLimpieza.Rows[index].Cells["cmmf_limpieza"].Value = cmmf;
                        dgvLimpieza.Rows[index].Cells["referencia_limpieza"].Value = referenciaProductoTest;
                        dgvLimpieza.Rows[index].Cells["rma_limpieza"].Value = rma;
                        dgvLimpieza.Rows[index].Cells["personaTest_limpieza"].Value = username;

                        totalArticulos++;
                        contador++;

                        if (idUserLimpieza != 0)
                        {
                            dgvLimpieza.Rows[index].Cells["conclusion_limpieza"].Value = conclusion;
                            dgvLimpieza.Rows[index].Cells["comentario_limpieza"].Value = observacionesLimpieza;
                            limpiezasRealizadas++;

                            foreach (DataGridViewCell cell in dgvLimpieza.Rows[index].Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(212, 239, 223);
                            }
                        }
                        else
                        {
                            query = "SELECT idArticulo FROM tiempo_test_aux WHERE idArticulo = '" + idTest_linea + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                foreach (DataGridViewCell cell in dgvLimpieza.Rows[index].Cells)
                                {
                                    cell.Style.BackColor = Color.FromArgb(237, 187, 153);
                                    cell.Style.SelectionBackColor = Color.FromArgb(235, 152, 78);
                                    cell.Style.SelectionForeColor = Color.Black;
                                }
                            }
                            mySqlDataReader2.Close();
                        }
                    }
                }
                /*
                query = "SELECT idTest_linea, CMMF, referenciaProductoTest, rma, conclusion, usuarios.idUser, username, observacionesLimpieza, idUserLimpieza " +
                    "FROM linea_test_productos " +
                    "INNER JOIN usuarios ON linea_test_productos.idUser = usuarios.idUser " +
                    "WHERE idPallet = '" + tbCodigoBarras_limpieza.Text + "' OR idPalletPNT = '" + tbCodigoBarras_limpieza.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        idTest_linea = mySqlDataReader["idTest_linea"].ToString();
                        cmmf = mySqlDataReader["CMMF"].ToString();
                        referenciaProductoTest = mySqlDataReader["referenciaProductoTest"].ToString();
                        rma = mySqlDataReader["rma"].ToString();
                        conclusion = mySqlDataReader["conclusion"].ToString();
                        username = mySqlDataReader["idUser"].ToString() + ". " + mySqlDataReader["username"].ToString();
                        observacionesLimpieza = mySqlDataReader["observacionesLimpieza"].ToString();
                        idUserLimpieza = int.Parse(mySqlDataReader["idUserLimpieza"].ToString());

                        index = dgvLimpieza.Rows.Add();

                        dgvLimpieza.Rows[index].Cells["contador_limpieza"].Value = contador;
                        dgvLimpieza.Rows[index].Cells["id_limpieza"].Value = idTest_linea;
                        dgvLimpieza.Rows[index].Cells["cmmf_limpieza"].Value = cmmf;
                        dgvLimpieza.Rows[index].Cells["referencia_limpieza"].Value = referenciaProductoTest;
                        dgvLimpieza.Rows[index].Cells["rma_limpieza"].Value = rma;
                        dgvLimpieza.Rows[index].Cells["personaTest_limpieza"].Value = username;

                        totalArticulos++;
                        contador++;

                        if(idUserLimpieza != 0)
                        {
                            dgvLimpieza.Rows[index].Cells["conclusion_limpieza"].Value = conclusion;
                            dgvLimpieza.Rows[index].Cells["comentario_limpieza"].Value = observacionesLimpieza;
                            limpiezasRealizadas++;

                            foreach (DataGridViewCell cell in dgvLimpieza.Rows[index].Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(212, 239, 223);
                            }
                        }
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT idProducto, cmmf, referencia, rma, destino, usuarios.idUser, username, observacionesLimpieza, idUserLimpieza " +
                    "FROM mercancia_parcel " +
                    "INNER JOIN usuarios ON mercancia_parcel.idUser = usuarios.idUser " +
                    "WHERE idPallet = '" + tbCodigoBarras_limpieza.Text + "' OR idPalletPNT = '" + tbCodigoBarras_limpieza.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        idTest_linea = mySqlDataReader["idProducto"].ToString();
                        cmmf = mySqlDataReader["cmmf"].ToString();
                        referenciaProductoTest = mySqlDataReader["referencia"].ToString();
                        rma = mySqlDataReader["rma"].ToString();
                        conclusion = mySqlDataReader["destino"].ToString();
                        username = mySqlDataReader["idUser"].ToString() + ". " + mySqlDataReader["username"].ToString();
                        observacionesLimpieza = mySqlDataReader["observacionesLimpieza"].ToString();
                        idUserLimpieza = int.Parse(mySqlDataReader["idUserLimpieza"].ToString());

                        index = dgvLimpieza.Rows.Add();

                        dgvLimpieza.Rows[index].Cells["contador_limpieza"].Value = contador;
                        dgvLimpieza.Rows[index].Cells["id_limpieza"].Value = idTest_linea;
                        dgvLimpieza.Rows[index].Cells["cmmf_limpieza"].Value = cmmf;
                        dgvLimpieza.Rows[index].Cells["referencia_limpieza"].Value = referenciaProductoTest;
                        dgvLimpieza.Rows[index].Cells["rma_limpieza"].Value = rma;
                        dgvLimpieza.Rows[index].Cells["personaTest_limpieza"].Value = username;

                        totalArticulos++;
                        contador++;

                        if (idUserLimpieza != 0)
                        {
                            dgvLimpieza.Rows[index].Cells["conclusion_limpieza"].Value = conclusion;
                            dgvLimpieza.Rows[index].Cells["comentario_limpieza"].Value = observacionesLimpieza;
                            limpiezasRealizadas++;

                            foreach (DataGridViewCell cell in dgvLimpieza.Rows[index].Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(212, 239, 223);
                            }
                        }
                    }
                }
                mySqlDataReader.Close();

                */

                lblContadorRealizados_limpieza.Text = limpiezasRealizadas + "/" + totalArticulos;

                fin_cargaDgvLimpieza:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("El pallet introducido no es de tipo B temporal.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("No existe ningún pallet con el código introducido.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 3:
                        MessageBox.Show("El pallet de limpieza temporal escaneado todavía no ha sido cerrado.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            
           }
           catch (Exception)
           {
                MessageBox.Show("Ha ocurrido un error al cargar la información correspondiente al pallet seleccionado. Por favor, contacte con FTP Computers.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
           }
           finally
           {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
           }        
        }

        public void confirmaLimpieza(DataGridView dgvLimpieza, TextBox tbCodigoBarras_limpieza)
        {
            int error = 0;

            for(int i = 0; i < dgvLimpieza.RowCount; i++)
            {
                if(dgvLimpieza.Rows[i].Cells["conclusion_limpieza"].Style.BackColor != Color.FromArgb(212, 239, 223))
                {
                    error = 1; goto fin_confirmarLimpieza;
                }
            }

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "UPDATE pallets SET cerrado = 1 WHERE idPallet = '" + tbCodigoBarras_limpieza.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();


            }
            catch (Exception)
            {
                error = 2; goto fin_confirmarLimpieza;
            }

            fin_confirmarLimpieza:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha realizado la limpieza de todos los artículos dentro del pallet.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 2:
                    MessageBox.Show("Ha ocurrido un error al confirmar la limpieza. Por favor, contacte con FTP Computers.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 0:
                    MessageBox.Show("Pallet de limpieza confirmado correctamente.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void marcarErrorTest(DataGridView dgv, int idUsuario)
        {
            int error = -1;

            if(dgv.SelectedRows.Count == 0)
            {
                error = 1;
            }
            else if(dgv.SelectedRows.Count != 1)
            {
                error = 2;
            }

            DialogResult confirm = MessageBox.Show("Se va a añadir un error al personal de test que ha tratado este aparato.\nAviso: se deberá notificar " +
                "personalmente a quién trato el aparato para que se apunte el fallo en su hoja personal.\n\n¿Estás segura de que desea continuar?",
                "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if(confirm == DialogResult.Yes)
            {
                String terminacion = "", idArticulo = "", rma = "", cmmf = "", idUser = "", palabra = "";

                if(dgv.Name == "dgvLimpieza")
                {
                    terminacion = "_limpieza";
                    idUser = "personaTest_limpieza";
                    palabra = "limpieza";
                }
                else
                {
                    terminacion = "_gestionPN";
                    idUser = "usuario_gestionPN";
                    palabra = "gestion PN";
                }

                idArticulo = dgv.SelectedRows[0].Cells["id" + terminacion].Value.ToString();
                rma = dgv.SelectedRows[0].Cells["rma" + terminacion].Value.ToString();
                cmmf = dgv.SelectedRows[0].Cells["cmmf" + terminacion].Value.ToString();
                idUser  = dgv.SelectedRows[0].Cells[idUser].Value.ToString().Split('.')[0];

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "INSERT INTO errores_test (idArticulo, idUsuario, fechaNotificacion) " +
                    "VALUES ('" + idArticulo + "', '" + idUser + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUsuario + "', 'Marcado un error en el artículo con cmmf: " + cmmf + ", id: " + idArticulo + ", perteneciente " +
                    "al RMA: " + rma + " en " + palabra + "', '" + DateTime.Now + "', 'Test')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                error = 0;

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }

            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha seleccionado ninguna línea para marcar con error de test.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("Se ha seleccionado más de una línea al mismo tiempo. Por favor, seleccione solo una línea.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 0:
                    MessageBox.Show("Error registrado correctamente.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
            }
        }

        //--------------------------------------------GESTIÓN DE PN--------------------------------------------------------------

        public void cargaDgvGestionPN(DataGridView dgvGestionPN, TextBox tbCodigoPalletTemporal_gestionPN, TextBox tbCodigoArticulo_gestionPN)
        {
            dgvGestionPN.Rows.Clear();

            String idTest_linea = "", rma = "", cmmf = "", referenciaProductoTest = "", codigoIris = "", username = "", idPallet = "", idPalletPNT = "";
            int index = 0, error = 0, contador = 1;

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                query = "SELECT nombrePallet, tipoPallet, cerrado, gestionPN " +
                    "FROM pallets " +
                    "WHERE idPallet = '" + tbCodigoPalletTemporal_gestionPN.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    {
                        if (mySqlDataReader["tipoPallet"].ToString() != "PNT" && mySqlDataReader["tipoPallet"].ToString() != "ST")
                        {
                            error = 1; goto fin_cargaDgvGestionPN;
                        }
                        else if (mySqlDataReader["cerrado"].ToString() == "1")
                        {
                            error = 3; goto fin_cargaDgvGestionPN;
                        }
                        else if (mySqlDataReader["cerrado"].ToString() == "False")
                        {
                            error = 4; goto fin_cargaDgvGestionPN;
                        }
                    }
                }
                else
                {
                    error = 2; goto fin_cargaDgvGestionPN;
                }
                mySqlDataReader.Close();

                String tipoPallet = "";
               
                query = "SELECT pallets.tipoPallet FROM pallets INNER JOIN linea_test_productos ON pallets.idPallet = linea_test_productos.idPalletPNT " +
                    "WHERE linea_test_productos.idPallet = '" + tbCodigoPalletTemporal_gestionPN.Text + "' OR idPalletPNT = '" + tbCodigoPalletTemporal_gestionPN.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    tipoPallet = mySqlDataReader["tipoPallet"].ToString();
                }
                mySqlDataReader.Close();

                query = "SELECT idArticulo, numOrden " +
                   "FROM relacion_num_orden " +
                   "WHERE idPallet = '" + tbCodigoPalletTemporal_gestionPN.Text + "'" +
                   "ORDER BY numOrden ASC";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        idTest_linea = mySqlDataReader["idArticulo"].ToString();

                        query = "SELECT idTest_linea, rma, CMMF, referenciaProductoTest, codigoIris, usuarios.idUser, username, idPallet, idPalletPNT " +
                            "FROM linea_test_productos " +
                            "INNER JOIN usuarios ON linea_test_productos.idUser = usuarios.idUser " +
                            "WHERE idTest_linea = '" + idTest_linea + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            idTest_linea = mySqlDataReader2["idTest_linea"].ToString();
                            rma = mySqlDataReader2["rma"].ToString();
                            cmmf = mySqlDataReader2["CMMF"].ToString();
                            referenciaProductoTest = mySqlDataReader2["referenciaProductoTest"].ToString();
                            codigoIris = mySqlDataReader2["codigoIris"].ToString();
                            username = mySqlDataReader2["idUser"].ToString() + ". " + mySqlDataReader2["username"].ToString();
                            idPallet = mySqlDataReader2["idPallet"].ToString();
                            idPalletPNT = mySqlDataReader2["idPalletPNT"].ToString();

                            mySqlDataReader2.Close();
                        }
                        else
                        {
                            mySqlDataReader2.Close();

                            query = "SELECT idProducto, rma, cmmf, referencia, usuarios.idUser, usuarios.username, idPallet, idPalletPNT " +
                                "FROM mercancia_parcel " +
                                "INNER JOIN usuarios ON mercancia_parcel.idUser = usuarios.idUser " +
                                "WHERE idProducto = '" + idTest_linea + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Read();

                                idTest_linea = mySqlDataReader2["idProducto"].ToString();
                                rma = mySqlDataReader2["rma"].ToString();
                                cmmf = mySqlDataReader2["cmmf"].ToString();
                                referenciaProductoTest = mySqlDataReader2["referencia"].ToString();
                                codigoIris = "";
                                username = mySqlDataReader2["idUser"].ToString() + ". " + mySqlDataReader2["username"].ToString();
                                idPallet = mySqlDataReader2["idPallet"].ToString();
                                idPalletPNT = mySqlDataReader2["idPalletPNT"].ToString();

                                mySqlDataReader2.Close();
                            }
                            else
                            {
                                mySqlDataReader2.Close();

                                query = "SELECT idLineasAcer, rma, productBrand, productModel, referencia, usuarios.idUser, usuarios.username, palletDestino, palletDestinoAnterior " +
                                    "FROM lineas_acer " +
                                    "INNER JOIN usuarios ON lineas_acer.idUser = usuarios.idUser " +
                                    "WHERE idLineasAcer = '" + idTest_linea + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();

                                    idTest_linea = mySqlDataReader2["idLineasAcer"].ToString();
                                    rma = mySqlDataReader2["rma"].ToString();
                                    cmmf = mySqlDataReader2["productModel"].ToString();
                                    referenciaProductoTest = mySqlDataReader2["referencia"].ToString();
                                    codigoIris = "";
                                    username = mySqlDataReader2["idUser"].ToString() + ". " + mySqlDataReader2["username"].ToString();
                                    idPallet = mySqlDataReader2["palletDestino"].ToString();
                                    idPalletPNT = mySqlDataReader2["palletDestinoAnterior"].ToString();

                                    mySqlDataReader2.Close();
                                }
                                else
                                {
                                    mySqlDataReader2.Close();

                                    query = "SELECT idLineasRoturas, rma, cmmf, descripcion, referencia, codigoIris, usuarios.idUser, usuarios.username, palletDestino, palletDestinoAnterior " +
                                    "FROM lineas_roturas " +
                                    "INNER JOIN usuarios ON lineas_roturas.idUser = usuarios.idUser " +
                                    "WHERE idLineasRoturas = '" + idTest_linea + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                    if (mySqlDataReader2.HasRows)
                                    {
                                        mySqlDataReader2.Read();

                                        idTest_linea = mySqlDataReader2["idLineasRoturas"].ToString();
                                        rma = mySqlDataReader2["rma"].ToString();
                                        cmmf = mySqlDataReader2["cmmf"].ToString();
                                        referenciaProductoTest = mySqlDataReader2["referencia"].ToString();
                                        codigoIris = mySqlDataReader2["codigoIris"].ToString();
                                        username = mySqlDataReader2["idUser"].ToString() + ". " + mySqlDataReader2["username"].ToString();
                                        idPallet = mySqlDataReader2["palletDestino"].ToString();
                                        idPalletPNT = mySqlDataReader2["palletDestinoAnterior"].ToString();

                                        mySqlDataReader2.Close();
                                    }
                                }
                            }
                        }

                        index = dgvGestionPN.Rows.Add();

                        dgvGestionPN.Rows[index].Cells["contador_gestionPN"].Value = contador;
                        dgvGestionPN.Rows[index].Cells["id_gestionPN"].Value = idTest_linea;
                        dgvGestionPN.Rows[index].Cells["rma_gestionPN"].Value = rma;
                        dgvGestionPN.Rows[index].Cells["cmmf_gestionPN"].Value = cmmf;
                        dgvGestionPN.Rows[index].Cells["referencia_gestionPN"].Value = referenciaProductoTest;
                        dgvGestionPN.Rows[index].Cells["codigoIris_gestionPN"].Value = codigoIris;
                        dgvGestionPN.Rows[index].Cells["usuario_gestionPN"].Value = username;

                        contador++;

                        if (idPalletPNT != "0" && tipoPallet != "Especial")
                        {
                            foreach (DataGridViewCell cell in dgvGestionPN.Rows[index].Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(214, 234, 248);
                                cell.Style.ForeColor = Color.Black;
                                cell.Style.SelectionBackColor = Color.FromArgb(174, 214, 241);
                                cell.Style.SelectionForeColor = Color.Black;
                            }
                        }
                    }
                }
                tbCodigoArticulo_gestionPN.Focus();

            fin_cargaDgvGestionPN:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("El pallet introducido no es de tipo PN temporal o de tipo ST.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("No existe ningún pallet con el código introducido.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 3:
                        MessageBox.Show("Ya se ha realizado la distribución de los artículos dentro de este pallet con este código.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 4:
                        MessageBox.Show("El pallet PNT seleccionado no está cerrado todavía. Es necesario cerrar el pallet primero para realizar su distribución",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar la información correspondiente al pallet seleccionado. Por favor, contacte con FTP Computers",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }

        public void cargaArticulo_gestionPN(DataGridView dgvGestionPN, TextBox tbCodigoArticulo_gestionPN, TextBox tbCodigoPalletFinal_gestionPN)
        {
            int error = 1;

            try
            {
                for(int i = 0; i < dgvGestionPN.RowCount; i++)
                {
                    if (dgvGestionPN.Rows[i].Cells["id_gestionPN"].Value.ToString() == tbCodigoArticulo_gestionPN.Text)
                    {
                        foreach (DataGridViewCell cell in dgvGestionPN.Rows[i].Cells)
                        {
                            cell.Style.SelectionBackColor = Color.FromArgb(240, 178, 122);
                            cell.Style.SelectionForeColor = Color.Black;
                        }
                        DataGridViewRow row = dgvGestionPN.Rows[i];
                        dgvGestionPN.Rows.RemoveAt(i);
                        dgvGestionPN.Rows.Insert(0, row);
                        dgvGestionPN.Rows[0].Selected = true;
                        error = 0;

                        tbCodigoPalletFinal_gestionPN.Focus();
                    }
                }
                for (int i = 1; i < dgvGestionPN.RowCount; i++)
                {
                    foreach (DataGridViewCell cell in dgvGestionPN.Rows[i].Cells)
                    {
                        cell.Style.SelectionBackColor = Color.FromArgb(46, 139, 200);
                    }
                    dgvGestionPN.Rows[i].Selected = false;
                }

                if (error == 1)
                {
                    MessageBox.Show("El artículo introducido no pertenece a este pallet PN temporal.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }   
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al leer el artículo seleccionado. Por favor, contacte con FTP Computers",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void insertaPalletDefinitivo(DataGridView dgvGestionPN, TextBox tbCodigoArticulo_gestionPN, TextBox tbCodigoPalletFinal_gestionPN, TextBox tbCodigoPalletTemporal_gestionPN, int idUsuario)
        {
            int error = 0;

            try
            {
                if (tbCodigoPalletFinal_gestionPN.Text == "")
                {
                    error = 1; goto fin_insertaPNFinal;
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String nombrePalletPN = "";

                query = "SELECT nombrePallet, tipoPallet, cerrado, limpieza " +
                    "FROM pallets " +
                    "WHERE idPallet = '" + tbCodigoPalletFinal_gestionPN.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    nombrePalletPN = mySqlDataReader["nombrePallet"].ToString();

                    if (mySqlDataReader["tipoPallet"].ToString().Substring(0, 3) != "PN " && mySqlDataReader["tipoPallet"].ToString() != "Especial" && mySqlDataReader["limpieza"].ToString() != "PN")
                    {
                        error = 2; goto fin_insertaPNFinal;
                    }
                    else if (mySqlDataReader["cerrado"].ToString() == "True")
                    {
                        error = 3; goto fin_insertaPNFinal;
                    }
                }
                else
                {
                    error = 4; goto fin_insertaPNFinal;
                }
                mySqlDataReader.Close();

                String idArticulo = dgvGestionPN.Rows[0].Cells["id_gestionPN"].Value.ToString();

                if(dgvGestionPN.Rows[0].Cells["id_gestionPN"].Style.SelectionBackColor != Color.FromArgb(240, 178, 122))
                {
                    error = 5; goto fin_insertaPNFinal;
                }

                query = "SELECT idTest_linea FROM linea_test_productos WHERE idTest_linea = '" + idArticulo + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Close();

                    query = "UPDATE linea_test_productos SET idPallet = '" + tbCodigoPalletFinal_gestionPN.Text + "', idPalletPNT = '" + tbCodigoPalletTemporal_gestionPN.Text + "'" +
                    "WHERE idTest_linea = '" + idArticulo + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
                else
                {
                    mySqlDataReader.Close();

                    query = "SELECT idProducto FROM mercancia_parcel WHERE idProducto = '" + idArticulo + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Close();

                        query = "UPDATE mercancia_parcel SET idPallet = '" + tbCodigoPalletFinal_gestionPN.Text + "', idPalletPNT = '" + tbCodigoPalletTemporal_gestionPN.Text + "'" +
                        "WHERE idProducto = '" + idArticulo + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                    else
                    {
                        mySqlDataReader.Close();

                        query = "SELECT idLineasAcer FROM lineas_acer WHERE idLineasAcer = '" + idArticulo + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Close();

                            query = "UPDATE lineas_acer SET palletDestino = '" + tbCodigoPalletFinal_gestionPN.Text + "', palletDestinoAnterior = '" + tbCodigoPalletTemporal_gestionPN.Text + "'" +
                            "WHERE idLineasAcer = '" + idArticulo + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                        else
                        {
                            mySqlDataReader.Close();

                            query = "SELECT idLineasRoturas FROM lineas_roturas WHERE idLineasRoturas = '" + idArticulo + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Close();

                                query = "UPDATE lineas_roturas SET palletDestino = '" + tbCodigoPalletFinal_gestionPN.Text + "', palletDestinoAnterior = '" + tbCodigoPalletTemporal_gestionPN.Text + "'" +
                                "WHERE idLineasRoturas = '" + idArticulo + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                        }
                    }
                }

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                   "('" + idUsuario + "', 'Colocado el artículo con id: " + idArticulo + " perteneciente al pallet PNT con id: " + tbCodigoPalletTemporal_gestionPN.Text + " " +
                   "en el pallet de PN con id: " + tbCodigoPalletFinal_gestionPN.Text + " y nombre: " + nombrePalletPN + "', '" + DateTime.Now + "', 'Almacen')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                int numOrden = cargaNumOrden(tbCodigoPalletFinal_gestionPN.Text, idArticulo, 0, 0);

                query = "SELECT idRelacion, idArticulo FROM relacion_num_orden WHERE idArticulo = '" + idArticulo + "' AND idPallet != '" + tbCodigoPalletTemporal_gestionPN.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    int idRelacion = int.Parse(mySqlDataReader["idRelacion"].ToString());

                    mySqlDataReader.Close();

                    query = "UPDATE relacion_num_orden SET idPallet = '" + tbCodigoPalletFinal_gestionPN.Text + "', numOrden = '" + numOrden + "' " +
                        "WHERE idRelacion = '" + idRelacion + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
                else
                {
                    mySqlDataReader.Close();

                    query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) " +
                        "VALUES ('" + tbCodigoPalletFinal_gestionPN.Text + "', '" + idArticulo + "', '" + numOrden + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }

            fin_insertaPNFinal:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("No se ha introducido ningún pallet PN definitivo.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("El pallet introducido no es de tipo PN definitivo.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 3:
                        MessageBox.Show("El pallet introducido ya ha sido cerrado.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 4:
                        MessageBox.Show("No existe ningún pallet con este código.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 5:
                        MessageBox.Show("No se ha seleccionado ningún artículo para mandar a este pallet.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 0:

                        foreach (DataGridViewCell cell in dgvGestionPN.Rows[0].Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(214, 234, 248);
                            cell.Style.ForeColor = Color.Black;
                            cell.Style.SelectionBackColor = Color.FromArgb(174, 214, 241);
                            cell.Style.SelectionForeColor = Color.Black;
                        }
                        //dgvGestionPN.Rows.RemoveAt(0);
                        tbCodigoPalletFinal_gestionPN.Text = "";
                        tbCodigoArticulo_gestionPN.Text = "";
                        tbCodigoArticulo_gestionPN.Focus();
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al intentar insertar el artículo en el pallet introducido. Por favor, contacte con FTP Computers",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void confirmaGestionPN(DataGridView dgvGestionPN, TextBox tbCodigoPalletTemporal_gestionPN)
        {

            int error = 0;

            if (tbCodigoPalletTemporal_gestionPN.Text == "")
            {
                error = 3; goto fin_confirmarPN;
            }

            foreach(DataGridViewRow row in dgvGestionPN.Rows)
            {
                if(row.Cells["id_gestionPN"].Style.BackColor != Color.FromArgb(214, 234, 248))
                {
                    error = 1; goto fin_confirmarPN;
                }
            }

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "UPDATE pallets SET gestionPN = 1 WHERE idPallet = '" + tbCodigoPalletTemporal_gestionPN.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();
            }
            catch (Exception)
            {
                error = 2; goto fin_confirmarPN;
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }

        fin_confirmarPN:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha realizado el traspaso de todos los artículos dentro del pallet.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 2:
                    MessageBox.Show("Ha ocurrido un error al confirmar la gestión PN. Por favor, contacte con FTP Computers.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 3:
                    MessageBox.Show("No se ha seleccionado ningún pallet temporal para cerrar.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 0:
                    MessageBox.Show("Pallet PN temporal confirmado correctamente.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
            }
        }

        //--------------------------------------------VENTA ONLINE--------------------------------------------------------------

        public void cargaIdentificadorVentaOnline(ComboBox cmbVentaOnline, String whereQuery)
        {

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            
            String query = "SELECT rma FROM pallet_lote INNER JOIN pallets ON pallet_lote.idPallet = pallets.idPallet " +
                                "WHERE tipoPallet = 'Pre test' AND Test = 0 AND Agencia = 'Si' " + whereQuery + " GROUP BY rma";
            mySqlCommand = new MySqlCommand(query, mySqlConection);

            mySqlDataAdapter = new MySqlDataAdapter(mySqlCommand);
            dataTable = new DataTable();
            mySqlDataAdapter.Fill(dataTable);

            cmbVentaOnline.DisplayMember = "rma";
            cmbVentaOnline.DataSource = dataTable;

            cmbVentaOnline.AutoCompleteMode = AutoCompleteMode.Suggest;
            cmbVentaOnline.AutoCompleteSource = AutoCompleteSource.ListItems;


            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaIdentificadorParcel(ComboBox cmbIdentificador_parcel)
        {
            cmbIdentificador_parcel.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT numSitelicon FROM cabecera_parcel " +
                                "WHERE llegada = 'Si' AND cerrado = 'No'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                String numSitelicon = "";

                while (mySqlDataReader.Read())
                {
                    numSitelicon = mySqlDataReader["numSitelicon"].ToString();
                    cmbIdentificador_parcel.Items.Add(numSitelicon);
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void confirmaVentaOnline(DataGridView dgvAmznMkp_vo, ComboBox cmbIdentificadorAmznMkp_vo, TextBox tbObservaciones_vo, int idUser, ComboBox cmbFechaEntrada_vo)
        {
            int error = 0;

            if(dgvAmznMkp_vo.Rows.Count == 1)
            {
                error = 1; goto finConfirmarVentaOnline;
            }

            for(int i = 0; i < (dgvAmznMkp_vo.Rows.Count - 1); i++)
            {
                String[] dataCells = new string[20];
                int cont = 0;

                //Guardamos el contenido de todas las celdas de la línea en un array, comprobando que si está vacía no
                //salte la excepción NullReference.
                foreach(DataGridViewCell cell in dgvAmznMkp_vo.Rows[i].Cells)
                { 
                    try
                    {
                        dataCells[cont] = cell.Value.ToString();
                    }
                    catch (NullReferenceException) 
                    {
                        dataCells[cont] = "";
                    }
                    cont++;
                }

                String id = dataCells[1];
                String fechaCompra = dataCells[5];
                String fechaFabricacion = dataCells[6];
                String garantia = dataCells[7];
                String conclusion = dataCells[10];
                String observaciones = dataCells[12];
                String tipoEnvio = dataCells[14];

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "UPDATE linea_test_productos SET fechaCompra = '" + fechaCompra + "', fechaFabricacion = '" + fechaFabricacion + "', garantia = '" + garantia
                                + "', conclusion = '" + conclusion + "', observaciones = '" + observaciones + "', tipoEnvio = '" + tipoEnvio + "' WHERE idTest_linea = '" + id + "'";

                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();
            }

            String fechaTest = "";

            if (cmbFechaEntrada_vo.SelectedIndex == 0)
            {
                query = "UPDATE pallet_lote SET Test = 1 WHERE rma = '" + cmbIdentificadorAmznMkp_vo.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                fechaTest = DateTime.Today.ToString("dd/MM/yyyy"); 

                query = "UPDATE cabeceras_rma SET estado = 'Cerrado', fechaTest = '" + fechaTest + "' WHERE rma = '" + cmbIdentificadorAmznMkp_vo.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                MessageBox.Show("Venta online confirmada con éxito.",
                             "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUser + "', 'Confirmado el RMA de venta online: " + cmbIdentificadorAmznMkp_vo.Text + "', '" + DateTime.Now + "', 'Test')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();
            }
            else
            {
                query = "UPDATE cabeceras_rma SET estado = 'Cerrado' WHERE rma = '" + cmbIdentificadorAmznMkp_vo.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                fechaTest = DateTime.Now.ToString("yyyy-MM-dd");

                query = "UPDATE entradas SET fechaTest = '" + fechaTest + "' " +
                    "WHERE rma = '" + cmbIdentificadorAmznMkp_vo.Text + "' AND numEntrada = '" + (cmbFechaEntrada_vo.SelectedIndex + 1) + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                MessageBox.Show((cmbFechaEntrada_vo.SelectedIndex + 1) + "º entrada del RMA confirmada con éxito.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUser + "', 'Confirmada la entrada número " + (cmbFechaEntrada_vo.SelectedIndex + 1) + " del RMA de venta online: " + cmbIdentificadorAmznMkp_vo.Text + "', " +
                    "'" + DateTime.Now + "', 'Test')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();
            }

            dgvAmznMkp_vo.Rows.Clear();
            tbObservaciones_vo.Text = "";
            cargaIdentificadorVentaOnline(cmbIdentificadorAmznMkp_vo, "");
            cmbIdentificadorAmznMkp_vo.Text = "";

        finConfirmarVentaOnline:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Es necesario introducir mínimo un registro antes de confirmar.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public String calculaCMMF(String referencia)
        {
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            query = "SELECT cmmf FROM ref_cmmf_fam WHERE referenciaProducto = '" + referencia + "' LIMIT 1";
            mySqlCommand = new MySqlCommand(query, mySqlConection2);
            mySqlDataReader2 = mySqlCommand.ExecuteReader();

            String cmmf = "";

            if (mySqlDataReader2.HasRows)
            {
                mySqlDataReader2.Read();
                cmmf = mySqlDataReader2["cmmf"].ToString();
            }
            mySqlDataReader2.Close();

            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

            return cmmf;
        }

        public String calculaDescripcion(String cmmf)
        {
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            query = "SELECT descripcion FROM lineas_rma WHERE CMMF = '" + cmmf + "' LIMIT 1";
            mySqlCommand = new MySqlCommand(query, mySqlConection2);
            mySqlDataReader2 = mySqlCommand.ExecuteReader();

            String descripcion = "";

            if (mySqlDataReader2.HasRows)
            {
                mySqlDataReader2.Read();
                descripcion = mySqlDataReader2["descripcion"].ToString();
            }
            mySqlDataReader2.Close();

            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

            return descripcion;
        }

        public String calculaReferencia(String cmmf)
        {
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            query = "SELECT referenciaProducto FROM ref_cmmf_fam WHERE cmmf = '" + cmmf + "' LIMIT 1";
            mySqlCommand = new MySqlCommand(query, mySqlConection2);
            mySqlDataReader2 = mySqlCommand.ExecuteReader();

            String referencia = "";

            if (mySqlDataReader2.HasRows)
            {
                mySqlDataReader2.Read();
                referencia = mySqlDataReader2["referenciaProducto"].ToString();
            }
            mySqlDataReader2.Close();

            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

            return referencia;
        }

        public String calculaFamilia(String referencia)
        {
            String familia = "";

            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            query = "SELECT idFamilia, nombreFamilia " +
            "FROM familias " +
            "INNER JOIN ref_cmmf_fam ON familias.idFamilia = ref_cmmf_fam.codigoFamilia " +
            "WHERE ref_cmmf_fam.referenciaProducto = '" + referencia + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection2);
            mySqlDataReader2 = mySqlCommand.ExecuteReader();

            if (mySqlDataReader2.HasRows)
            {
                mySqlDataReader2.Read();
                familia = mySqlDataReader2["idFamilia"].ToString() + ". " + mySqlDataReader2["nombreFamilia"].ToString();
            }
            mySqlDataReader2.Close();

            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

            return familia;
        }

        public void cargaParcel(DataGridView dgvParcel, ComboBox cmbIdentificador_parcel, TextBox tbFechaEntrada_parcel, TextBox tbCliente_parcel, TextBox tbAlbaran_parcel, TextBox tbReferencia_parcel, CheckBox cbAutorizado_parcel)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            //------PARTE GUARDADO MODIFICACIONES------

            for(int i = 0; i < (dgvParcel.RowCount - 1); i++)
            {
                String estado = "";

                if(dgvParcel.Rows[i].Cells["sinUsar_parcel"].Value.ToString() == "True")
                {
                    estado = "Sin usar";
                }
                else if(dgvParcel.Rows[i].Cells["usadoSin_parcel"].Value.ToString() == "True")
                {
                    estado = "Usado sin daños aparentes";
                }
                else if (dgvParcel.Rows[i].Cells["usadoCon_parcel"].Value.ToString() == "True")
                {
                    estado = "Usado con daños aparentes";
                }
                else
                {
                    estado = "No es el producto comprado";
                }

                try
                {
                    if (dgvParcel.Rows[i].Cells["id_parcel"].Value.ToString() != "")
                    {
                        query = "UPDATE mercancia_parcel SET cmmf = '" + dgvParcel.Rows[i].Cells["cmmf_parcel"].Value.ToString() + "', " +
                            "referencia = '" + dgvParcel.Rows[i].Cells["referencia_parcel"].Value.ToString() + "', cajaOriginal = '" + dgvParcel.Rows[i].Cells["cajaOriginal_parcel"].Value.ToString() + "', " +
                            "accesorio = '" + dgvParcel.Rows[i].Cells["accesorio_parcel"].Value.ToString() + "', estado = '" + estado + "', fechaRevision = '" + DateTime.Today.ToString("yyyy-MM-dd") + "' " +
                            "WHERE idProducto = '" + dgvParcel.Rows[i].Cells["id_parcel"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                }
                catch (NullReferenceException)
                {
                    query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    String idProducto = "";
                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        idProducto = mySqlDataReader["idLineas_rma"].ToString();
                    }
                    mySqlDataReader.Close();

                    Utiles utiles = new Utiles();
                    idProducto = utiles.calculaUltimoDigitoCodigo(idProducto);

                    query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, referencia, " +
                            "descripcion, mr, alarma, facturado, motivoRechazo, udPedido, udAnuladas, udAlbaran, codFamilia, subCodFamilia, descripcionMarca, llegada) VALUES " +
                            "('" + idProducto + "', '', '" + cmbIdentificador_parcel.Text + "','" + dgvParcel.Rows[i].Cells["cmmf_parcel"].Value.ToString() + "', " +
                            "'" + dgvParcel.Rows[i].Cells["referencia_parcel"].Value.ToString() + "', '', '', '', '', '', '1', '0', '0', '0', '', '', '')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "INSERT INTO mercancia_parcel (idProducto, rma, cmmf, referencia, unidades, cajaOriginal, accesorio, estado, destino, idPallet, fechaRevision) " +
                        "VALUES ('" + idProducto + "', '" + cmbIdentificador_parcel.Text + "', '" + dgvParcel.Rows[i].Cells["cmmf_parcel"].Value.ToString() + "', " +
                        "'" + dgvParcel.Rows[i].Cells["referencia_parcel"].Value.ToString() + "', '1', '" + dgvParcel.Rows[i].Cells["cajaOriginal_parcel"].Value.ToString() + "', " +
                        "'" + dgvParcel.Rows[i].Cells["accesorio_parcel"].Value.ToString() + "', '" + estado + "', '', '', '" + DateTime.Today.ToString("yyyy-MM-dd") + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
            }

            //------PARTE CONSULTA------

            dgvParcel.Rows.Clear();

            int index = 0;

            query = "SELECT fechaEntrada, albaran, referencia, nombreCliente, autorizado FROM cabecera_parcel WHERE numSitelicon = '" + cmbIdentificador_parcel.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                try
                {
                    tbCliente_parcel.Text = mySqlDataReader["nombreCliente"].ToString();
                    tbAlbaran_parcel.Text = mySqlDataReader["albaran"].ToString();
                    tbReferencia_parcel.Text = mySqlDataReader["referencia"].ToString();
                    
                    if(mySqlDataReader["autorizado"].ToString() == "S")
                    {
                        cbAutorizado_parcel.Checked = true;
                    }
                    else
                    {
                        cbAutorizado_parcel.Checked = false;
                    }

                    tbFechaEntrada_parcel.Text = mySqlDataReader["fechaEntrada"].ToString().Substring(0, 10);
                } 
                catch (MySql.Data.Types.MySqlConversionException)
                {
                    tbFechaEntrada_parcel.Text = "";
                }
            }
            mySqlDataReader.Close();

            query = "SELECT idProducto, cmmf, referencia, unidades, cajaOriginal, accesorio, estado, destino, destinoFinal FROM mercancia_parcel " +
                "WHERE rma = '" + cmbIdentificador_parcel.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    index = dgvParcel.Rows.Add();

                    dgvParcel.Rows[index].Cells["id_parcel"].Value = mySqlDataReader["idProducto"].ToString();
                    dgvParcel.Rows[index].Cells["cmmf_parcel"].Value = mySqlDataReader["cmmf"].ToString();
                    dgvParcel.Rows[index].Cells["referencia_parcel"].Value = mySqlDataReader["referencia"].ToString();
                    dgvParcel.Rows[index].Cells["unidades_parcel"].Value = mySqlDataReader["unidades"].ToString();
                    dgvParcel.Rows[index].Cells["cajaOriginal_parcel"].Value = mySqlDataReader["cajaOriginal"].ToString();
                    dgvParcel.Rows[index].Cells["accesorio_parcel"].Value = mySqlDataReader["accesorio"].ToString();

                    String estado = mySqlDataReader["estado"].ToString();

                    if(estado == "Sin usar")
                    {
                        dgvParcel.Rows[index].Cells["sinUsar_parcel"].Value = true;
                        dgvParcel.Rows[index].Cells["usadoSin_parcel"].Value = false;
                        dgvParcel.Rows[index].Cells["usadoCon_parcel"].Value = false;
                        dgvParcel.Rows[index].Cells["noProducto_parcel"].Value = false;
                    }
                    else if(estado == "Usado sin daños aparentes")
                    {
                        dgvParcel.Rows[index].Cells["sinUsar_parcel"].Value = false;
                        dgvParcel.Rows[index].Cells["usadoSin_parcel"].Value = true;
                        dgvParcel.Rows[index].Cells["usadoCon_parcel"].Value = false;
                        dgvParcel.Rows[index].Cells["noProducto_parcel"].Value = false;
                    }
                    else if (estado == "Usado con daños aparentes")
                    {
                        dgvParcel.Rows[index].Cells["sinUsar_parcel"].Value = false;
                        dgvParcel.Rows[index].Cells["usadoSin_parcel"].Value = false;
                        dgvParcel.Rows[index].Cells["usadoCon_parcel"].Value = true;
                        dgvParcel.Rows[index].Cells["noProducto_parcel"].Value = false;
                    }
                    else
                    {
                        dgvParcel.Rows[index].Cells["sinUsar_parcel"].Value = false;
                        dgvParcel.Rows[index].Cells["usadoSin_parcel"].Value = false;
                        dgvParcel.Rows[index].Cells["usadoCon_parcel"].Value = false;
                        dgvParcel.Rows[index].Cells["noProducto_parcel"].Value = true;
                    }

                    if(mySqlDataReader["destinoFinal"].ToString() != "")
                    {
                        dgvParcel.Rows[index].Cells["destino_parcel"].Value = mySqlDataReader["destinoFinal"].ToString();
                    }
                    else
                    {
                        dgvParcel.Rows[index].Cells["destino_parcel"].Value = mySqlDataReader["destino"].ToString();
                    }
                    
                    dgvParcel.Rows[index].Cells["destino_parcel"].Style.BackColor = Color.PaleGreen;
                    dgvParcel.Rows[index].Cells["destino_parcel"].Style.SelectionBackColor = Color.PaleGreen;
                } 
            }
            mySqlDataReader.Close();
        }

        public void cargaVentaOnline(DataGridView dgvAmznMkp_vo, ComboBox cmbIdentificadorAmznMkp_vo, TextBox tbDescripcion_vo, ComboBox cmbFechaEntrada_vo, TextBox tbObservacionesOficina_vo)
        {
            Boolean nuevaEntrada = false, cambioUnidades = false;

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            query = "SELECT Test FROM pallet_lote WHERE rma = '" + cmbIdentificadorAmznMkp_vo.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                if(int.Parse(mySqlDataReader["Test"].ToString()) == 1)
                {
                    DialogResult confirmar = MessageBox.Show("Esta venta online ya ha sido cerrada anteriormente.\n¿Se trata de una nueva entrada?", 
                        "Confirmar", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Warning);

                    if(confirmar == DialogResult.Cancel)
                    {
                        mySqlDataReader.Close();
                        goto finCargaVentaOnline;
                    }
                    else if(confirmar == DialogResult.Yes)
                    {
                        nuevaEntrada = true;
                    }
                }
            }
            mySqlDataReader.Close();


            String idTest_producto = "";

            if (dgvAmznMkp_vo.Rows.Count > 1)
            {
                for (int i = 0; i < (dgvAmznMkp_vo.RowCount - 1); i++)
                {
                    //Guardamos todos los datos de las celdas en variables
                    String cmmf = "", referencia = "", idFamilia = "", fechaCompra = "", fechaFabricacion = "", garantia = "", tipoEnvio = "", observaciones = "";
                    int unidades = 0;

                    try
                    {
                        cmmf = dgvAmznMkp_vo.Rows[i].Cells["cmmf_vo"].Value.ToString();
                        referencia = dgvAmznMkp_vo.Rows[i].Cells["referencia_vo"].Value.ToString();
                        idFamilia = dgvAmznMkp_vo.Rows[i].Cells["familia_vo"].Value.ToString().Split('.')[0];
                        fechaCompra = dgvAmznMkp_vo.Rows[i].Cells["fechaCompra_vo"].Value.ToString();
                        fechaFabricacion = dgvAmznMkp_vo.Rows[i].Cells["fechaFabricacion_vo"].Value.ToString();
                        garantia = dgvAmznMkp_vo.Rows[i].Cells["garantia_vo"].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    //Separo estas dos en try catch individuales porque de normal suelen estar vacías, así
                    //me aseguro de que en el caso de que alguna no lo es´te la guarde correctamente
                    try
                    {
                        tipoEnvio = dgvAmznMkp_vo.Rows[i].Cells["tipoEnvio_vo"].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    try
                    {
                        observaciones = dgvAmznMkp_vo.Rows[i].Cells["observaciones_vo"].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    try
                    {
                        //Si la fila tiene id significa que ya ha sido insertada, por lo tanto haré un update
                        idTest_producto = dgvAmznMkp_vo.Rows[i].Cells["id_vo"].Value.ToString();

                        query = "SELECT idTest_linea FROM linea_test_productos WHERE idTest_linea = '" + idTest_producto + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Close();

                            query = "UPDATE linea_test_productos SET fechaCompra = '" + fechaCompra + "', " +
                            "fechaFabricacion = '" + fechaFabricacion + "', garantia = '" + garantia + "', " +
                            "observaciones = '" + observaciones + "', tipoEnvio = '" + tipoEnvio + "' WHERE idTest_linea = '" + idTest_producto + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "SELECT COUNT(*) as totalUnidades FROM linea_test_productos WHERE rma = '" + identificadorVO + "' AND CMMF = '" + cmmf + "' AND referenciaProductoTest = '" + referencia + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                int unidadesSql = int.Parse(mySqlDataReader["totalUnidades"].ToString());

                                //Calculo todas las unidades introducidas de esa misma referencia y ese mismo CMMF
                                for (int j = 0; j < (dgvAmznMkp_vo.RowCount - 1); j++)
                                {
                                    if (dgvAmznMkp_vo.Rows[j].Cells["referencia_vo"].Value.ToString() == referencia &&
                                        dgvAmznMkp_vo.Rows[j].Cells["cmmf_vo"].Value.ToString() == cmmf)
                                    {
                                        try
                                        {
                                            unidades += int.Parse(dgvAmznMkp_vo.Rows[j].Cells["unidades_vo"].Value.ToString());
                                        }
                                        catch (NullReferenceException)
                                        {
                                            unidades += 1;
                                        }
                                    }
                                }
                                mySqlDataReader.Close();

                                //Si el total de unidades guardadas en la BBDD es menos que las unidades introducidas en el programa
                                //significa que ha editado las unidades y quiere incrementarlas (No se puede deincrementar)
                                if (unidadesSql < unidades)
                                {
                                    int diferencia = 0;
                                    String conclusion = "";
                                    String palletDestino = "";
                                    String codigoIris = "";
                                    String idPallet = "";

                                    try
                                    {
                                        diferencia = unidades - unidadesSql;
                                        conclusion = dgvAmznMkp_vo.Rows[i].Cells["conclusion_vo"].Value.ToString().Split('.')[0];
                                        palletDestino = dgvAmznMkp_vo.Rows[i].Cells["palletDestino_vo"].Value.ToString();
                                        codigoIris = dgvAmznMkp_vo.Rows[i].Cells["codigoIris_vo"].Value.ToString();
                                        idPallet = "fallo";

                                        for (int j = 0; j < diferencia; j++)
                                        {
                                            query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                                            mySqlDataReader = mySqlCommand.ExecuteReader();

                                            if (mySqlDataReader.HasRows)
                                            {
                                                mySqlDataReader.Read();
                                                Utiles utiles = new Utiles();
                                                idTest_producto = utiles.calculaUltimoDigitoCodigo(mySqlDataReader["idLineas_rma"].ToString());
                                            }
                                            mySqlDataReader.Close();

                                            query = "SELECT idPallet FROM pallets WHERE nombrePallet = '" + palletDestino + "'";
                                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                                            mySqlDataReader = mySqlCommand.ExecuteReader();

                                            if (mySqlDataReader.HasRows)
                                            {
                                                mySqlDataReader.Read();
                                                idPallet = mySqlDataReader["idPallet"].ToString();
                                            }
                                            mySqlDataReader.Close();

                                            //Inserto en las dos tablas, para llevar el registro
                                            query = "INSERT INTO linea_test_productos (idTest_linea, CMMF, referenciaProductoTest, " +
                                                "idFamilia, fechaCompra, fechaFabricacion, garantia, codigoIris, conclusion, idPallet, " +
                                                "observaciones, rma, tipoEnvio, diaTest, fechaTest, horaTest) VALUES ('" + idTest_producto + "', '" + cmmf + "', '" + referencia + "', " +
                                                "'" + idFamilia + "', '" + fechaCompra + "', '" + fechaFabricacion + "', '" + garantia + "', " +
                                                "'" + codigoIris + "', '" + conclusion + "', '" + idPallet + "', '" + observaciones + "', '" + identificadorVO + "', '" + tipoEnvio + "', " +
                                                "'" + DateTime.Now.ToString("dd/MM/yyyy") + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '" + DateTime.Now.ToString("HH:mm:ss") + "')";
                                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                                            mySqlCommand.ExecuteNonQuery();

                                            query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, referencia, descripcion, mr, alarma, facturado, " +
                                                "motivoRechazo, udPedido, udAnuladas, udAlbaran, codFamilia, subCodFamilia, descripcionMarca, llegada) " +
                                                "VALUES ('" + idTest_producto + "', '', '" + identificadorVO + "', '" + cmmf + "', " +
                                                "'" + referencia + "', '', '', '', '', '', '1', '0', '1', '" + idFamilia + "', '', '', '')";
                                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                                            mySqlCommand.ExecuteNonQuery();

                                            try
                                            {
                                                String pallet = palletDestino;
                                                String palletEspecial = "";

                                                if (palletDestino.Contains("PBT"))
                                                {
                                                    if (palletDestino.Contains("Planchas"))
                                                    {
                                                        pallet = palletDestino.Split('.')[0] + ". P/G";
                                                    }
                                                    else
                                                    {
                                                        pallet = palletDestino.Split('.')[0] + "." + palletDestino.Split('.')[1].Substring(0, 3);
                                                    }
                                                }
                                                else if (palletDestino.Contains("Especial"))
                                                {
                                                    pallet = palletDestino.Split('.')[0].Replace("Especial", "ESP") + "." + palletDestino.Split('.')[1].Substring(0, 4);
                                                    palletEspecial = palletDestino;
                                                }

                                                utiles.imprimirEtiquetaArticulo(idTest_producto, referencia, cmmf, idUser, pallet, identificadorVO, palletEspecial);
                                            }
                                            catch (Exception) { }
                                        }
                                    }
                                    catch (NullReferenceException)
                                    {
                                        cambioUnidades = true;
                                    }
                                }
                            }
                            mySqlDataReader.Close();
                        }
                        //Si entra por el el else significa que tiene id, debido a que era un RMA de Amazon que venía por la query
                        //pero todavía no se ha hecho el test
                        else
                        {
                            //Por lo tanto hago esto para provocar que salte NullReferenceException y entre al try catch
                            mySqlDataReader.Close();
                            idTest_producto = dgvAmznMkp_vo.Rows[i].Cells["conclusion_vo"].Value.ToString();
                        }
                    }
                    catch (NullReferenceException)
                    {
                        mySqlDataReader.Close();

                        //Busco si ya existe en lineas_rma, debido a que si viene por query tendrá id así que solo habrá que insertarlo en linea_test_productos
                        query = "SELECT idLineas_rma FROM lineas_rma WHERE idLineas_rma = '" + idTest_producto + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Close();

                            query = "INSERT INTO linea_test_productos (idTest_linea, CMMF, referenciaProductoTest, " +
                                "idFamilia, fechaCompra, fechaFabricacion, garantia, observaciones, rma, tipoEnvio) VALUES ('" + idTest_producto + "', " +
                                "'" + cmmf + "', '" + referencia + "', '" + idFamilia + "', '" + fechaCompra + "', '" + fechaFabricacion + "', " +
                                "'" + garantia + "', '" + observaciones + "', '" + identificadorVO + "', '" + tipoEnvio + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                        else
                        {
                            mySqlDataReader.Close();

                            //Si no existe en lineas_rma, significa que todavía no se ha insertado, así que sacaremos un nuevo id y lo 
                            //guardaremos en las dos tablas.
                            query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                Utiles utiles = new Utiles();
                                idTest_producto = utiles.calculaUltimoDigitoCodigo(mySqlDataReader["idLineas_rma"].ToString());
                            }
                            mySqlDataReader.Close();

                            //Inserto en las dos tablas, para llevar el registro
                            query = "INSERT INTO linea_test_productos (idTest_linea, CMMF, referenciaProductoTest, " +
                                "idFamilia, fechaCompra, fechaFabricacion, garantia, observaciones, rma, tipoEnvio) VALUES ('" + idTest_producto + "', " +
                                "'" + cmmf + "', '" + referencia + "', '" + idFamilia + "', '" + fechaCompra + "', '" + fechaFabricacion + "', " +
                                "'" + garantia + "', '" + observaciones + "', '" + identificadorVO + "', '" + tipoEnvio + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, referencia, descripcion, mr, alarma, facturado, " +
                                "motivoRechazo, udPedido, udAnuladas, udAlbaran, codFamilia, subCodFamilia, descripcionMarca, llegada) " +
                                "VALUES ('" + idTest_producto + "', '', '" + identificadorVO + "', '" + cmmf + "', " +
                                "'" + referencia + "', '', '', '', '', '', '1', '0', '1', '" + idFamilia + "', '', '', '')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                    }
                }
            }

            if (cambioUnidades)
            {
                MessageBox.Show("Los cambios de unidades no se aplicarán debido a que solo se pueden aplicar al haber realizado el test.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }


            //Prte de consulta-------------------
            dgvAmznMkp_vo.Rows.Clear();
            cmbFechaEntrada_vo.Items.Clear();
            tbObservacionesOficina_vo.Text = "";
            int contLineas = 1, numEntradas = 0;

            query = "SELECT cabeceras_rma.fechaEntrega, cabeceras_rma.numEntradas, cabeceras_rma.observaciones, pallet_lote.numero_pallet, pallet_lote.bultos " +
                    "FROM cabeceras_rma " +
                    "INNER JOIN pallet_lote ON cabeceras_rma.rma = pallet_lote.rma " +
                    "WHERE cabeceras_rma.rma = '" + cmbIdentificadorAmznMkp_vo.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            //Lo ponemos de nuevo normal por si acaso
            tbDescripcion_vo.BackColor = SystemColors.Control;

            tbDescripcion_vo.Cursor = Cursors.IBeam;

            dgvAmznMkp_vo.Columns["numEntrada_vo"].Visible = false;

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                if (int.Parse(mySqlDataReader["numEntradas"].ToString()) > 1)
                {
                    tbDescripcion_vo.BackColor = Color.FromArgb(249, 231, 159);

                    tbDescripcion_vo.Cursor = Cursors.Help;

                    dgvAmznMkp_vo.Columns["numEntrada_vo"].Visible = true;
                }

                numEntradas = int.Parse(mySqlDataReader["numEntradas"].ToString());
                cmbFechaEntrada_vo.Items.Add(mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10) + " - 1");

                if(numEntradas == 1)
                {
                    tbDescripcion_vo.Text = mySqlDataReader["numero_pallet"].ToString() + ": " + mySqlDataReader["bultos"].ToString();
                    tbObservacionesOficina_vo.Text = mySqlDataReader["observaciones"].ToString();
                }
                
            }
            mySqlDataReader.Close();

            if (numEntradas > 1)
            {
                query = "SELECT fecha, numCamion, informacion, numEntrada FROM entradas WHERE rma = '" + cmbIdentificadorAmznMkp_vo.Text + "' ORDER BY numEntrada ASC";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        try
                        {
                            cmbFechaEntrada_vo.Items.Add(mySqlDataReader["fecha"].ToString().Substring(0, 10) + " - " + mySqlDataReader["numEntrada"].ToString());
                        }
                        catch (MySql.Data.Types.MySqlConversionException) { }
                    }
                }
                mySqlDataReader.Close();
            }
            else
            {
                try
                {
                    cmbFechaEntrada_vo.SelectedIndex = 0;
                }
                catch (Exception) 
                {
                    MessageBox.Show("No se ha detectado ninguna entrada para este RMA, seguramente no haya sido validado, ponte en contacto con el responsable para que lo valide. " +
                        "En caso de estar validado y seguir saliendo este error, ponte en contacto con FPT Computers.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }

            int index = 0;
            Boolean existente = false;

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            query = "SELECT idLineas_rma, lineas_rma.cmmf, referencia, familias.idFamilia, familias.nombreFamilia, lineas_rma.llegada " +
                "FROM lineas_rma " +
                "INNER JOIN ref_cmmf_fam ON lineas_rma.CMMF = ref_cmmf_fam.cmmf " +
                "INNER JOIN familias ON ref_cmmf_fam.codigoFamilia = familias.idFamilia " +
                "WHERE rma = '" + cmbIdentificadorAmznMkp_vo.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                existente = true;

                while (mySqlDataReader.Read())
                {
                    index = dgvAmznMkp_vo.Rows.Add();

                    dgvAmznMkp_vo.Rows[index].Cells["contador_vo"].Value = contLineas;
                    dgvAmznMkp_vo.Rows[index].Cells["id_vo"].Value = mySqlDataReader["idLineas_rma"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["cmmf_vo"].Value = mySqlDataReader["cmmf"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["referencia_vo"].Value = mySqlDataReader["referencia"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["familia_vo"].Value = mySqlDataReader["idFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["fechaCompra_vo"].Value = "N";
                    dgvAmznMkp_vo.Rows[index].Cells["unidades_vo"].Value = "1";
                    String llegada = mySqlDataReader["llegada"].ToString();

                    dgvAmznMkp_vo.Rows[index].Cells["unidades_vo"].ReadOnly = true;

                    contLineas++;

                    if (llegada == "Incidencia")
                    {
                        foreach (DataGridViewCell cell in dgvAmznMkp_vo.Rows[index].Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                        }
                    }
                    else if (llegada == "Insertada")
                    {
                        foreach (DataGridViewCell cell in dgvAmznMkp_vo.Rows[index].Cells)
                        {
                            //Si la columna es la del botón de realizar el test pondrá los colores distintos
                            if (cell == dgvAmznMkp_vo.Rows[index].Cells["test_vo"])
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
                    }

                    if (nuevaEntrada)
                    {
                        foreach (DataGridViewCell cell in dgvAmznMkp_vo.Rows[index].Cells)
                        {
                            cell.Style.Font = new Font(dgvAmznMkp_vo.Font, FontStyle.Bold);
                        }
                    }
                }                
            }
            mySqlDataReader.Close();

            query = "SELECT idTest_linea, cmmf, referenciaProductoTest, familias.idFamilia, familias.nombreFamilia, fechaCompra, fechaFabricacion, garantia, codigoIris, " +
                "conclusion, observaciones, numEntrada, tipoEnvio " +
                "FROM linea_test_productos " +
                "INNER JOIN familias ON linea_test_productos.idFamilia = familias.idFamilia " +
                "WHERE rma = '" + cmbIdentificadorAmznMkp_vo.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    Boolean salir = false;
                    existente = true;
                    int cont = 0;

                    if (existente)
                    {
                        String id = "";
                        while (!salir && cont < dgvAmznMkp_vo.Rows.Count)
                        {
                            try
                            {
                                id = dgvAmznMkp_vo.Rows[cont].Cells["id_vo"].Value.ToString();
                            }
                            catch (NullReferenceException) { }

                            if (id == mySqlDataReader["idTest_linea"].ToString())
                            {
                                index = cont;
                                salir = true;
                            }
                            else
                            {
                                cont++;
                            }
                        }
                    }

                    if (!salir)
                    {
                        index = dgvAmznMkp_vo.Rows.Add();
                    }

                    dgvAmznMkp_vo.Rows[index].Cells["id_vo"].Value = mySqlDataReader["idTest_linea"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["cmmf_vo"].Value = mySqlDataReader["cmmf"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["referencia_vo"].Value = mySqlDataReader["referenciaProductoTest"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["familia_vo"].Value = mySqlDataReader["idFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["fechaCompra_vo"].Value = mySqlDataReader["fechaCompra"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["fechaFabricacion_vo"].Value = mySqlDataReader["fechaFabricacion"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["garantia_vo"].Value = mySqlDataReader["garantia"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["conclusion_vo"].Value = mySqlDataReader["conclusion"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["observaciones_vo"].Value = mySqlDataReader["observaciones"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["codigoIris_vo"].Value = mySqlDataReader["codigoIris"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["unidades_vo"].Value = 1;
                    dgvAmznMkp_vo.Rows[index].Cells["tipoEnvio_vo"].Value = mySqlDataReader["tipoEnvio"].ToString();

                    if (numEntradas > 1)
                    {
                        dgvAmznMkp_vo.Rows[index].Cells["numEntrada_vo"].Value = mySqlDataReader["numEntrada"].ToString();
                    }

                    if (dgvAmznMkp_vo.Rows[index].Cells["conclusion_vo"].Value.ToString() != "")
                    {
                        dgvAmznMkp_vo.Rows[index].Cells["test_vo"].Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                        dgvAmznMkp_vo.Rows[index].Cells["test_vo"].Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);
                    }                        
                }
            }
            mySqlDataReader.Close();

            //Sacamos los nombres de pallet pertenecientes a los registros del identificador
            query = "SELECT idTest_linea, pallets.nombrePallet " +
                "FROM linea_test_productos " +
                "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                "WHERE rma = '" + cmbIdentificadorAmznMkp_vo.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    Boolean salir = false;
                    int cont = 0;

                    if (existente)
                    {
                        while (!salir && cont < dgvAmznMkp_vo.Rows.Count)
                        {
                            if (dgvAmznMkp_vo.Rows[cont].Cells["id_vo"].Value.ToString() == mySqlDataReader["idTest_linea"].ToString())
                            {
                                index = cont;
                                salir = true;
                            }
                            else
                            {
                                cont++;
                            }
                        }
                    }

                    if (!salir)
                    {
                        index = dgvAmznMkp_vo.Rows.Add();
                    }
                    dgvAmznMkp_vo.Rows[index].Cells["palletDestino_vo"].Value = mySqlDataReader["nombrePallet"].ToString();

                    if(mySqlDataReader["nombrePallet"].ToString() == "Eliminado")
                    {
                        //Pintar de rojo la linea eliminada.
                        foreach (DataGridViewCell cell in dgvAmznMkp_vo.Rows[index].Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                        }
                    }
                }
            }
            mySqlDataReader.Close();

            query = "SELECT idTest_linea, observaciones FROM linea_test_productos WHERE rma = '" + cmbIdentificadorAmznMkp_vo.Text + "' AND observaciones = 'SOBRANTE NO SEB'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                index = 0;

                while (mySqlDataReader.Read())
                {
                    index = dgvAmznMkp_vo.Rows.Add();

                    dgvAmznMkp_vo.Rows[index].Cells["id_vo"].Value = mySqlDataReader["idTest_linea"].ToString();
                    dgvAmznMkp_vo.Rows[index].Cells["observaciones_vo"].Value = mySqlDataReader["observaciones"].ToString();

                    foreach (DataGridViewCell cell in dgvAmznMkp_vo.Rows[index].Cells)
                    {
                        cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                        cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                    }
                }
            }
            mySqlDataReader.Close();

            String observacion = "";
            int posFilaEliminada = 0;


            for (int i = 0; i < dgvAmznMkp_vo.Rows.Count; i++)
            {
                if (dgvAmznMkp_vo.Rows[i].Cells["fechaCompra_vo"].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                {
                    posFilaEliminada = i;
                    observacion = dgvAmznMkp_vo.Rows[i].Cells["observaciones_vo"].Value.ToString();

                    if (observacion != "")
                    {
                        for (int x = 0; x < (dgvAmznMkp_vo.Rows.Count - 1); x++)
                        {
                            if (dgvAmznMkp_vo.Rows[x].Cells["id_vo"].Value.ToString() == observacion &&
                            dgvAmznMkp_vo.Rows[x].Cells["fechaCompra_vo"].Style.BackColor == Color.FromArgb(255, 210, 180, 222))
                            {
                                DataGridViewRow row = dgvAmznMkp_vo.Rows[x];
                                dgvAmznMkp_vo.Rows.RemoveAt(x);
                                dgvAmznMkp_vo.Rows.Insert(posFilaEliminada, row);
                                break;
                            }
                        }
                    }
                }
            }

            foreach (DataGridViewRow row in dgvAmznMkp_vo.Rows)
            {
                String cmmf = "EJEMPLOOOO";
                try
                {
                    cmmf = row.Cells["cmmf_vo"].Value.ToString();
                }
                catch (NullReferenceException) { }

                query = "SELECT estadoSAP FROM ref_cmmf_fam WHERE cmmf = '" + cmmf + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    //Si está relleno significa que está descatologado, ya sea con la nomenclatura que sea
                    if (mySqlDataReader["estadoSAP"].ToString() != "")
                    {
                        row.Cells["conclusion_vo"].Style.BackColor = Color.LightSkyBlue;
                    }
                }
                mySqlDataReader.Close();
            }

        finCargaVentaOnline:
            identificadorVO = cmbIdentificadorAmznMkp_vo.Text;
        }
        
        public void cargaDatosEntradaVentaOnline(String rma, String entrada, TextBox tbDescripcion_vo, TextBox tbObservacionesOficina_vo)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            int numEntrada = int.Parse(entrada.Split(' ')[2]);

            if(numEntrada == 1)
            {
                query = "SELECT numero_pallet, bultos FROM pallet_lote WHERE rma = '" + rma + "'";
            }
            else
            {
                query = "SELECT informacion FROM entradas WHERE rma = '" + rma + "' AND numEntrada = '" + numEntrada + "'";
            }

            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                if(numEntrada == 1)
                {
                    tbDescripcion_vo.Text = mySqlDataReader["numero_pallet"].ToString() + ": " + mySqlDataReader["bultos"].ToString();
                }
                else
                {
                    tbDescripcion_vo.Text = mySqlDataReader["informacion"].ToString() ;
                }
            }
            mySqlDataReader.Close();

            if (numEntrada == 1)
            {
                query = "SELECT observaciones AS observ FROM cabeceras_rma WHERE rma = '" + rma + "'";
            }
            else
            {
                query = "SELECT observacionesAbono as observ FROM entradas WHERE rma = '" + rma + "' AND numEntrada = '" + numEntrada + "'";
            }

            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                tbObservacionesOficina_vo.Text = mySqlDataReader["observ"].ToString();
            }
            else
            {
                tbObservacionesOficina_vo.Text = "";
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }
        
        public void mercanciaNoSeb(DataGridView dgv, String rma, int idUsuario, String proveedor, int tipo)
        {
            int error = 0;

            String terminacion = "vo";
            String observaciones = "observaciones_";
            if(dgv.Name == "dgvTest")
            {
                terminacion = "test";
                observaciones = "observ_";
            }

            if (dgv.SelectedRows.Count > 1)
            {
                error = 1; goto fin_insertar;
            }
            else if (dgv.RowCount == 0)
            {
                error = 2; goto fin_insertar;
            }
            else if (dgv.SelectedRows.Count == 1)
            {
                if (dgv.SelectedRows[0].Cells["id_" + terminacion].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                {
                    if(dgv.SelectedRows[0].Cells[observaciones + terminacion].Value.ToString().Contains("NO SEB"))
                    {
                        DialogResult confirm = MessageBox.Show("Has seleccionado una línea que ya está marcada como NO SEB, ¿Deseas deshacer esto?",
                        "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                        if(confirm == DialogResult.Yes)
                        {
                            deshacerNoSeb(dgv, observaciones, terminacion);
                        } 
                    }
                    else
                    {
                        error = 3; goto fin_insertar;
                    }
                }
                else
                {
                    //Se reemplaza por mercancía no SEB
                    InsertLineaTest insertLineaTest = new InsertLineaTest(dgv, DateTime.Today.ToString("yyyy-MM-dd"), proveedor, rma, idUsuario, tipo);
                    insertLineaTest.Show();
                }
            }
            else
            {
                //Mercancía no SEB sobrante
                InsertLineaTest insertLineaTest = new InsertLineaTest(dgv, DateTime.Today.ToString("yyyy-MM-dd"), proveedor, rma, idUsuario, tipo);
                insertLineaTest.Show();
            }

        fin_insertar:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No puedes seleccionar más de una línea para usar esta función.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("No se ha seleccionado ningún RMA.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("No puedes seleccionar una línea eliminada / reemplazada.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        private void deshacerNoSeb(DataGridView dgv, String obersvaciones, String terminacion)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String id = dgv.SelectedRows[0].Cells["id_" + terminacion].Value.ToString();

            query = "DELETE FROM mercancia_no_seb WHERE idLineaTest = '" + id + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            if (dgv.SelectedRows[0].Cells[obersvaciones + terminacion].Value.ToString().Contains("SOBRANTE"))
            {
                query = "DELETE FROM linea_test_productos WHERE idTest_linea = '" + id + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                dgv.Rows.RemoveAt(dgv.SelectedRows[0].Index);
            }
            else if (dgv.SelectedRows[0].Cells[obersvaciones + terminacion].Value.ToString().Contains("REEMPLAZADA"))
            {
                query = "UPDATE linea_test_productos SET observaciones = '' WHERE idTest_linea = '" + id + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "UPDATE lineas_rma SET llegada = '' WHERE idLineas_rma = '" + id + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                dgv.SelectedRows[0].Cells[obersvaciones + terminacion].Value = "";

                //Vuelve a pintar de color base la línea deshecha la remplazación por NO SEB
                int desde = 0, hasta = 4;

                if (dgv.Name == "dgvAmznMkp_vo")
                {
                    desde = -1;
                    hasta = 1;
                }

                foreach (DataGridViewCell cell in dgv.SelectedRows[0].Cells)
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

                    if (cell == dgv.SelectedRows[0].Cells["test_" + terminacion])
                    {
                        cell.Style.BackColor = Color.Red;
                        cell.Style.SelectionBackColor = Color.Salmon;
                    }
                }
            }
        }

        public void confirmaParcel(DataGridView dgvParcel, ComboBox cmbIdentificador_parcel, int idUsuario)
        {
            int error = 0;
            int unidadesTotales = 0;

            if (dgvParcel.Rows.Count == 1)
            {
                error = 1; goto finConfirmarParcel;
            }
            else if(cmbIdentificador_parcel.Text == "")
            {
                error = 2; goto finConfirmarParcel;
            }

            for(int i = 0; i < (dgvParcel.RowCount - 1); i++)
            {
                try
                {
                    if (dgvParcel.Rows[i].Cells["id_parcel"].Value.ToString() == "")
                    {
                        error = 3; goto finConfirmarParcel;
                    }
                }
                catch (NullReferenceException)
                {
                    error = 3; goto finConfirmarParcel;
                }

                try
                {
                    if (dgvParcel.Rows[i].Cells["cmmf_parcel"].Value.ToString() == "" || dgvParcel.Rows[i].Cells["referencia_parcel"].Value.ToString() == "")
                    {
                        error = 4; goto finConfirmarParcel;
                    }
                }
                catch (NullReferenceException)
                {
                    error = 4; goto finConfirmarParcel;
                }
            }

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            for (int i = 0; i < (dgvParcel.Rows.Count - 1); i++)
            {
                String[] dataCells = new string[11];
                int cont = 0;

                //Guardamos el contenido de todas las celdas de la línea en un array, comprobando que si está vacía no
                //salte la excepción NullReference.
                foreach (DataGridViewCell cell in dgvParcel.Rows[i].Cells)
                {
                    try
                    {
                        dataCells[cont] = cell.Value.ToString();
                    }
                    catch (NullReferenceException)
                    {
                        dataCells[cont] = "";
                    }
                    cont++;
                }

                String id = dataCells[0];
                String cmmf = dataCells[1];
                String referencia = dataCells[2];
                String unidades = dataCells[3];
                String cajaOriginal = dataCells[4];
                String accesorio = dataCells[5];
                String sinUsar = dataCells[6];
                String usadoSin = dataCells[7];
                String usadoCon = dataCells[8];

                if (id != "")
                {
                    String estado = "";
                    if (sinUsar == "True")
                    {
                        estado = "Sin usar";
                    }
                    else if (usadoSin == "True")
                    {
                        estado = "Usado sin daños aparentes";
                    }
                    else if (usadoCon == "True")
                    {
                        estado = "Usado con daños aparentes";
                    }
                    else
                    {
                        estado = "No es el producto comprado";
                    }

                    DateTime today = DateTime.Today;
                    String fechaRevision = today.ToString("yyyy-MM-dd");

                    query = "UPDATE mercancia_parcel SET cmmf = '" + cmmf + "', referencia = '" + referencia + "', unidades = '" + unidades + "', cajaOriginal = '" + cajaOriginal + "', " +
                        "accesorio = '" + accesorio + "', estado =  '" + estado + "', fechaRevision =  '" + fechaRevision + "' " +
                        "WHERE idProducto = '" + id + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    unidadesTotales += int.Parse(unidades);
                }
            }

            query = "UPDATE cabecera_parcel SET cerrado = 'Si', fechaCierre = '" + DateTime.Now.ToString("yyyy-MM-dd") + "' WHERE numSitelicon = '" + cmbIdentificador_parcel.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            query = "UPDATE cabeceras_rma SET udTotalesPedido = '" + unidadesTotales + "' WHERE rma = '" + cmbIdentificador_parcel.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUsuario + "', 'Confirmado el RMA de Parcel: " + cmbIdentificador_parcel.Text + "', '" + DateTime.Now + "', 'Test')";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            MessageBox.Show("Parcel confirmado con éxito.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            dgvParcel.Rows.Clear();
            
            cargaIdentificadorParcel(cmbIdentificador_parcel);
            cmbIdentificador_parcel.Text = "";

        finConfirmarParcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Es necesario introducir mínimo un registro antes de confirmar.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("Es necesario tener seleccionado un identificador.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("Es necesario realizar el test de todos los productos antes de confirmar.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 4:
                    MessageBox.Show("Es necesario especificar el cmmf y la referencia de todos los productos para confirmar.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        
        }

        public void mandaDestinoParcel(DataGridView dgvParcel, ComboBox cmbIdentificador_parcel, DataGridViewCellEventArgs e, ComboBox cmbPalletDestino_destinoParcel, ComboBox cmbConclusionFinal_destinoParcel, int idUsuario)
        {
            int error = 0;

            
            if (cmbIdentificador_parcel.Text == "")
            {
                error = 1; goto finConfirmarParcel;
            }

            String[] dataCells = new string[11];
            int cont = 0;

            //Guardamos el contenido de todas las celdas de la línea en un array, comprobando que si está vacía no
            //salte la excepción NullReference.
            foreach (DataGridViewCell cell in dgvParcel.Rows[e.RowIndex].Cells)
            {
                try
                {
                    dataCells[cont] = cell.Value.ToString();
                }
                catch (NullReferenceException)
                {
                    dataCells[cont] = "";
                }
                cont++;
            }

            String idProducto = dataCells[0];
            String cmmf = dataCells[1];
            String referencia = dataCells[2];
            String unidades = dataCells[3];
            String cajaOriginal = dataCells[4];
            String accesorio = dataCells[5];
            String sinUsar = dataCells[6];
            String usadoSin = dataCells[7];
            String usadoCon = dataCells[8];

            String estado = "";
            if (sinUsar == "True")
            {
                estado = "Sin usar";
            }
            else if (usadoSin == "True")
            {
                estado = "Usado sin daños aparentes";
            }
            else if (usadoCon == "True")
            {
                estado = "Usado con daños aparentes";
            }
            else
            {
                estado = "No es el producto comprado";
            }

            String destino = calculaDestino(cmbPalletDestino_destinoParcel.Text.Split(' ')[0].Split('-')[0], "", "");
            String destinoFinal = calculaDestino(cmbConclusionFinal_destinoParcel.Text, "", "");

            Test test = new Test();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            query = "SELECT idPallet, tipoPallet FROM pallets WHERE nombrePallet = '" + cmbPalletDestino_destinoParcel.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            String idPallet = "", tipoPallet = "";
            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                idPallet = mySqlDataReader["idPallet"].ToString();
                tipoPallet = mySqlDataReader["tipoPallet"].ToString();
            }
            mySqlDataReader.Close();

            if(idProducto != "")
            {
                query = "UPDATE mercancia_parcel SET cmmf = '" + cmmf + "', referencia = '" + referencia + "', cajaOriginal = '" + cajaOriginal + "', " +
                        "accesorio = '" + accesorio + "', estado = '" + estado + "', destino = '" + destino + "', destinoFinal = '" + destinoFinal + "', idPallet = '" + idPallet + "', " +
                        "fechaRevision = '" + DateTime.Today.ToString("yyyy-MM-dd") + "', idUser = '" + idUsuario + "' " + 
                        "WHERE idProducto = '" + idProducto + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                test.cargaNumOrden(idPallet, idProducto, 1, 0);
            }
            else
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

                query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, referencia, " +
                    "descripcion, mr, alarma, facturado, motivoRechazo, udPedido, udAnuladas, udAlbaran, codFamilia, subCodFamilia, descripcionMarca, llegada) VALUES " +
                    "('" + idProducto + "','','" + cmbIdentificador_parcel.Text + "','" + cmmf + "','" + referencia + "', " +
                    "'','','','','','" + unidades + "','0','0','0','','','')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "INSERT INTO mercancia_parcel (idProducto, rma, cmmf, referencia, unidades, " +
                    "cajaOriginal, accesorio, estado, destino, destinoFinal, idPallet, fechaRevision, idUser) VALUES " +
                    "('" + idProducto + "', '" + cmbIdentificador_parcel.Text + "','" + cmmf + "','" + referencia + "','" + unidades + "', " +
                    "'" + cajaOriginal + "','" + accesorio + "','" + estado + "','" + destino + "', '" + destinoFinal + "', '" + idPallet + "','" + DateTime.Today.ToString("yyyy-MM-dd") + "', '" + idUsuario + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                int numOrden = test.cargaNumOrden(idPallet, idProducto, 0, 0);

                query = "INSERT INTO relacion_num_orden (idArticulo, idPallet, numOrden) VALUES " +
                    "('" + idProducto + "', '" + idPallet + "', '" + numOrden + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();
            }

            insertHistorialArticulosHora(DateTime.Today, tipoPallet, idUsuario, int.Parse(unidades));

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUsuario + "', 'Realizado el test del artículo con id: " + idProducto + ", CMMF: " + cmmf + " y referencia: " + referencia + " " +
                    "en el RMA de Parcel: " + cmbIdentificador_parcel.Text + "', '" + DateTime.Now + "', 'Test')";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            if(destinoFinal != "")
            {
                dgvParcel.Rows[e.RowIndex].Cells["destino_parcel"].Value = destinoFinal;
            }
            else
            {
                dgvParcel.Rows[e.RowIndex].Cells["destino_parcel"].Value = destino;
            }
            
            dgvParcel.Rows[e.RowIndex].Cells["id_parcel"].Value = idProducto;
            dgvParcel.Rows[e.RowIndex].Cells["destino_parcel"].Style.BackColor = Color.PaleGreen;
            dgvParcel.Rows[e.RowIndex].Cells["destino_parcel"].Style.SelectionBackColor = Color.PaleGreen;

            if(!destino.Contains("PA") && !destino.Contains("PPA"))
            {
                String pallet = cmbPalletDestino_destinoParcel.Text;
                String palletEspecial = "";

                if (cmbPalletDestino_destinoParcel.Text.Contains("PBT"))
                {
                    if (cmbPalletDestino_destinoParcel.Text.Contains("Planchas"))
                    {
                        pallet = cmbPalletDestino_destinoParcel.Text.Split('.')[0] + ". P/G";
                    }
                    else
                    {
                        pallet = cmbPalletDestino_destinoParcel.Text.Split('.')[0] + "." + cmbPalletDestino_destinoParcel.Text.Split('.')[1].Substring(0, 4);
                    }
                }
                else if (cmbPalletDestino_destinoParcel.Text.Contains("Especial"))
                {
                    pallet = cmbPalletDestino_destinoParcel.Text.Split('.')[0].Replace("Especial", "ESP") + "." + cmbPalletDestino_destinoParcel.Text.Split('.')[1].Substring(0, 4);
                    palletEspecial = cmbPalletDestino_destinoParcel.Text;
                }

                Utiles utiles = new Utiles();
                utiles.imprimirEtiquetaArticulo(idProducto, referencia, cmmf, idUsuario, pallet, cmbIdentificador_parcel.Text, palletEspecial);
            }
    
        finConfirmarParcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Es necesario tener seleccionado un identificador.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

        }

        //--------------------------------------------APARTADO--------------------------------------------
        public void cargarPalletsApartados(ComboBox cmbApartado)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT idPallet FROM pallets WHERE tipoPallet = 'Especial' AND cerrado = 0";
            mySqlCommand = new MySqlCommand(query, mySqlConection);

            mySqlDataAdapter = new MySqlDataAdapter(mySqlCommand);
            dataTable = new DataTable();
            mySqlDataAdapter.Fill(dataTable);

            cmbApartado.DisplayMember = "idPallet";
            cmbApartado.DataSource = dataTable;

            /*cmbApartado.AutoCompleteMode = AutoCompleteMode.Suggest;
            cmbApartado.AutoCompleteSource = AutoCompleteSource.ListItems;*/

            cmbApartado.Text = "";

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaDgvApartado(DataGridView dgvApartado, ComboBox cmbPallet_apartado, TextBox tbArticulo_apartado)
        {
            dgvApartado.Rows.Clear();

            if (cmbPallet_apartado.Text != "")
            {
                int index = 0, contador = 1;
                String id = "", cmmf = "", referencia = "", rma = "";

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT idTest_linea, CMMF, referenciaProductoTest, rma " +
                "FROM linea_test_productos " +
                "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                "WHERE pallets.idPallet = '" + cmbPallet_apartado.Text + "' OR idPalletPNT = '" + cmbPallet_apartado.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        id = mySqlDataReader["idTest_linea"].ToString();
                        cmmf = mySqlDataReader["CMMF"].ToString();
                        referencia = mySqlDataReader["referenciaProductoTest"].ToString();
                        rma = mySqlDataReader["rma"].ToString();

                        //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                        index = dgvApartado.Rows.Add();

                        dgvApartado.Rows[index].Cells["contador_apartado"].Value = contador;
                        dgvApartado.Rows[index].Cells["id_apartado"].Value = id;
                        dgvApartado.Rows[index].Cells["cmmf_apartado"].Value = cmmf;
                        dgvApartado.Rows[index].Cells["referencia_apartado"].Value = referencia;
                        dgvApartado.Rows[index].Cells["rma_apartado"].Value = rma;

                        contador++;
                    }
                }
                mySqlDataReader.Close();

                String idPalletPNT = "";

                foreach (DataGridViewRow row in dgvApartado.Rows)
                {
                    query = "SELECT idPalletPNT FROM linea_test_productos WHERE idTest_linea = '" + row.Cells["id_apartado"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        idPalletPNT = mySqlDataReader["idPalletPNT"].ToString();

                        if (idPalletPNT != "0")
                        {
                            foreach (DataGridViewCell cell in row.Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(214, 234, 248);
                                cell.Style.ForeColor = Color.Black;
                                cell.Style.SelectionBackColor = Color.FromArgb(174, 214, 241);
                                cell.Style.SelectionForeColor = Color.Black;
                            }
                        }
                    }
                    mySqlDataReader.Close();
                }

                query = "SELECT idProducto, cmmf, referencia, rma, idPalletPNT " +
                "FROM mercancia_parcel " +
                "INNER JOIN pallets ON mercancia_parcel.idPallet = pallets.idPallet " +
                "WHERE pallets.idPallet = '" + cmbPallet_apartado.Text + "' OR idPalletPNT = '" + cmbPallet_apartado.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        id = mySqlDataReader["idProducto"].ToString();
                        cmmf = mySqlDataReader["cmmf"].ToString();
                        referencia = mySqlDataReader["referencia"].ToString();
                        rma = mySqlDataReader["rma"].ToString();

                        //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                        index = dgvApartado.Rows.Add();

                        dgvApartado.Rows[index].Cells["contador_apartado"].Value = contador;
                        dgvApartado.Rows[index].Cells["id_apartado"].Value = id;
                        dgvApartado.Rows[index].Cells["cmmf_apartado"].Value = cmmf;
                        dgvApartado.Rows[index].Cells["referencia_apartado"].Value = referencia;
                        dgvApartado.Rows[index].Cells["rma_apartado"].Value = rma;

                        if(mySqlDataReader["idPalletPNT"].ToString() != "0")
                        {
                            foreach (DataGridViewCell cell in dgvApartado.Rows[index].Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(214, 234, 248);
                                cell.Style.ForeColor = Color.Black;
                                cell.Style.SelectionBackColor = Color.FromArgb(174, 214, 241);
                                cell.Style.SelectionForeColor = Color.Black;
                            }
                        }

                        contador++;
                    }
                }
                mySqlDataReader.Close();

                tbArticulo_apartado.Focus();
            }
            else
            {
                MessageBox.Show("Es necesario introducir un identificador, o escanear un pallet.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void reintegraApartado(DataGridView dgvApartado, ComboBox cmbPallet_apartado, DataGridViewCellEventArgs eDgv, int idUsuario, ComboBox cmbPalletDestino_destinoParcel)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String destino = calculaDestino(cmbPalletDestino_destinoParcel.Text.Split(' ')[0].Split('-')[0], "", "");
            String idPallet = "", tipoPallet = "";

            query = "SELECT idPallet, tipoPallet FROM pallets WHERE nombrePallet = '" + cmbPalletDestino_destinoParcel.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                idPallet = mySqlDataReader["idPallet"].ToString();
                tipoPallet = mySqlDataReader["tipoPallet"].ToString();
            }
            mySqlDataReader.Close();

            query = "UPDATE linea_test_productos SET idPallet = '" + idPallet + "', conclusion = '" + destino + "', idPalletPNT = '" + cmbPallet_apartado.Text + "' " +
                "WHERE idTest_linea = '" + dgvApartado.Rows[eDgv.RowIndex].Cells["id_apartado"].Value + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            String idArticulo = dgvApartado.Rows[eDgv.RowIndex].Cells["id_apartado"].Value.ToString();
            String referencia = dgvApartado.Rows[eDgv.RowIndex].Cells["referencia_apartado"].Value.ToString();
            String cmmf = dgvApartado.Rows[eDgv.RowIndex].Cells["cmmf_apartado"].Value.ToString();
            String rma = dgvApartado.Rows[eDgv.RowIndex].Cells["rma_apartado"].Value.ToString();

            String nombrePallet = cmbPalletDestino_destinoParcel.Text;

            int numOrden = cargaNumOrden(idPallet, "", 0, 0);

            query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + idArticulo + "'";
            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
            mySqlCommand2.ExecuteNonQuery();

            query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) VALUES " +
                "('" + idPallet + "', '" + idArticulo + "', '" + numOrden + "')";
            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
            mySqlCommand2.ExecuteNonQuery();


            if (nombrePallet.Contains("PN"))
            {
                query = "SELECT nombreEtiquetaTest FROM tipos_pallet_pn WHERE tipoPallet = '" + tipoPallet + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    nombrePallet = nombrePallet.Split('.')[0] + ". " + mySqlDataReader["nombreEtiquetaTest"].ToString();
                }
                mySqlDataReader.Close();
            }

            if(destino != "PA" && destino != "PPA")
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

            insertHistorialArticulosHora(DateTime.Today, "reintegrado", idUsuario, 1);

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUsuario + "', 'Reintegrada la mercancía con id: " + idArticulo + ", perteneciente al RMA: " + rma + " y integrada en el pallet: " +
                    "" + cmbPalletDestino_destinoParcel.Text + "', '" + DateTime.Now + "', 'Test')";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            MessageBox.Show("Mercancia reintegrada correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            foreach (DataGridViewCell cell in dgvApartado.Rows[eDgv.RowIndex].Cells)
            {
                cell.Style.BackColor = Color.FromArgb(214, 234, 248);
                cell.Style.ForeColor = Color.Black;
                cell.Style.SelectionBackColor = Color.FromArgb(174, 214, 241);
                cell.Style.SelectionForeColor = Color.Black;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaArticuloApartado(DataGridView dgvApartado, TextBox tbArticulo_apartado, TextBox tbPalletFinal_apartado)
        {
            int error = 2;

            try
            {
                if (tbArticulo_apartado.Text == "")
                {
                    error = 1; goto finCargaArticuloApartado;
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                
                foreach (DataGridViewRow row in dgvApartado.Rows)
                {
                    if (row.Cells["id_apartado"].Value.ToString() == tbArticulo_apartado.Text)
                    {
                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            if (cell.ColumnIndex != dgvApartado.Columns["destino_apartado"].Index)
                            {
                                cell.Style.SelectionBackColor = Color.FromArgb(240, 178, 122);
                                cell.Style.SelectionForeColor = Color.Black;
                                cell.Selected = true;
                            }
                        }
                        DataGridViewRow rowAux = dgvApartado.Rows[row.Index];
                        dgvApartado.Rows.RemoveAt(row.Index);
                        dgvApartado.Rows.Insert(0, rowAux);

                        foreach (DataGridViewCell cell in dgvApartado.Rows[0].Cells)
                        {
                            if (cell.ColumnIndex != dgvApartado.Columns["destino_apartado"].Index)
                            {
                                cell.Selected = true;
                            }
                        }
                        error = 0;
                    }
                }

                for (int i = 1; i < dgvApartado.RowCount; i++)
                {
                    foreach (DataGridViewCell cell in dgvApartado.Rows[i].Cells)
                    {
                        cell.Style.SelectionBackColor = Color.FromArgb(46, 139, 200);
                    }
                    dgvApartado.Rows[i].Selected = false;
                }

                tbPalletFinal_apartado.Focus();

            finCargaArticuloApartado:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("Es necesario especificar un código de artículo.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;

                    case 2:
                        MessageBox.Show("El artículo escaneado no se encuentra dentro del pallet.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        tbArticulo_apartado.Text = "";
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar el artículo escaneado. Contacte con FTP Computers.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void reintegraApartadoAutomatico(DataGridView dgvApartado, ComboBox cmbPallet_apartado, TextBox tbArticulo_apartado, TextBox tbPalletFinal_apartado, int idUsuario)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String idPallet = tbPalletFinal_apartado.Text;
            String nombrePallet = "";
            String conclusionFinal = "";

            query = "SELECT conclusionFinal FROM linea_test_productos WHERE idTest_linea = '" + tbArticulo_apartado.Text + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                conclusionFinal = mySqlDataReader["conclusionFinal"].ToString();
            }
            mySqlDataReader.Close();

            query = "SELECT nombrePallet, tipoPallet FROM pallets WHERE idPallet = '" + idPallet + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            String tipoPallet = "";

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                nombrePallet = mySqlDataReader["nombrePallet"].ToString();
                tipoPallet = mySqlDataReader["tipoPallet"].ToString();
            }
            mySqlDataReader.Close();

            String destino = calculaDestino(nombrePallet.Split(' ')[0].Split('-')[0], "", "");

            switch (conclusionFinal)
            {
                case "CH":
                    conclusionFinal = "CH3";
                    break;
                case "R3":
                case "R4":
                    conclusionFinal = "C";
                    break;
            }

            switch (destino)
            {
                case "R3":
                case "R4":
                    destino = "C";
                    break;
            }

            if (conclusionFinal == destino) 
            {
                query = "UPDATE linea_test_productos SET idPallet = '" + idPallet + "', conclusion = conclusionFinal, idPalletPNT = '" + cmbPallet_apartado.Text + "' " +
               "WHERE idTest_linea = '" + tbArticulo_apartado.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                String idArticulo = dgvApartado.Rows[0].Cells["id_apartado"].Value.ToString();
                String referencia = dgvApartado.Rows[0].Cells["referencia_apartado"].Value.ToString();
                String cmmf = dgvApartado.Rows[0].Cells["cmmf_apartado"].Value.ToString();
                String rma = dgvApartado.Rows[0].Cells["rma_apartado"].Value.ToString();

                int numOrden = cargaNumOrden(idPallet, "", 0, 0);

                query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + idArticulo + "'";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlCommand2.ExecuteNonQuery();

                query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) VALUES " +
                    "('" + idPallet + "', '" + idArticulo + "', '" + numOrden + "')";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlCommand2.ExecuteNonQuery();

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

                if(conclusionFinal != "PA" && conclusionFinal != "PPA")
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

                insertHistorialArticulosHora(DateTime.Today, "reintegrado", idUsuario, 1);

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                        "('" + idUsuario + "', 'Reintegrada la mercancía con id: " + idArticulo + ", perteneciente al RMA: " + rma + " y integrada en el pallet: " +
                        "" + nombrePallet + "', '" + DateTime.Now + "', 'Test')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                foreach (DataGridViewCell cell in dgvApartado.Rows[0].Cells)
                {
                    cell.Style.BackColor = Color.FromArgb(214, 234, 248);
                    cell.Style.ForeColor = Color.Black;
                    cell.Style.SelectionBackColor = Color.FromArgb(174, 214, 241);
                    cell.Style.SelectionForeColor = Color.Black;
                }

                tbPalletFinal_apartado.Text = "";
                tbArticulo_apartado.Text = "";
                tbArticulo_apartado.Focus();
            }
            else
            {
                MessageBox.Show("El pallet escaneado no es del tipo apropiado asignado a este producto. Tienes que mandarlo a un pallet de " + conclusionFinal + ".",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                tbPalletFinal_apartado.Text = "";
                tbPalletFinal_apartado.Focus();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        //_____________________________________________________ACER COMPUTERS_____________________________________________-

        public void cargaCombosInicialesAcer(ComboBox cmbIdentificador_acer, ComboBox cmbPalletDestino_acer)
        {
            cmbIdentificador_acer.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            query = "SELECT rma FROM cabeceras_acer WHERE test = 0";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbIdentificador_acer.Items.Add(mySqlDataReader["rma"].ToString());
                }
            }
            mySqlDataReader.Close();

            query = "SELECT nombrePallet, color FROM pallets WHERE (tipoPallet = 'CH' OR tipoPallet = 'PNT' OR tipoPallet = 'PBT') AND cerrado = '0' ORDER BY nombrePallet";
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
                        String colorRegistro = "ff000001";

                        try
                        {
                            colorRegistro = "#" + mySqlDataReader["color"].ToString().Substring(2);
                        }
                        catch (ArgumentOutOfRangeException) { }
                       
                    }
                }

                cmbPalletDestino_acer.DataSource = pallets;
                cmbPalletDestino_acer.DisplayMember = "nombrePallet";
                cmbPalletDestino_acer.ValueMember = "colorPallet";

                cmbPalletDestino_acer.DrawMode = DrawMode.OwnerDrawVariable;
                cmbPalletDestino_acer.SelectedItem = null;
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaPalletsIdentificadorAcer(String identificador, Label lblPallet_acer, ComboBox cmbPallet_acer, Button btnBuscar_acer, TextBox tbObservaciones_acer, Label lblProcedencia_acer)
        {
            cmbPallet_acer.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            query = "SELECT pallet FROM lineas_acer WHERE rma = '" + identificador + "' GROUP BY pallet";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbPallet_acer.Items.Add(mySqlDataReader["pallet"].ToString());
                }

                lblPallet_acer.Visible = true;
                cmbPallet_acer.Visible = true;
                btnBuscar_acer.Visible = true;
            }
            else
            {
                lblPallet_acer.Visible = false;
                cmbPallet_acer.Visible = false;
                btnBuscar_acer.Visible = false;
            }
            mySqlDataReader.Close();

            query = "SELECT observaciones, tipo FROM cabeceras_acer WHERE rma = '" + identificador + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                tbObservaciones_acer.Text = mySqlDataReader["observaciones"].ToString();
                lblProcedencia_acer.Text = mySqlDataReader["tipo"].ToString();
                lblProcedencia_acer.Visible = true;
            }
            else
            {
                tbObservaciones_acer.Text = "";
                lblProcedencia_acer.Visible = false;
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaDgvAcer(String identificador, String pallet, DataGridView dgvAcer, Label lblNumPunteadas_acer)
        {
            dgvAcer.Rows.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            query = "SELECT referencia, SUM(unidades) AS unidades, SUM(unidadesPunteadas) AS unidadesPunteadas FROM lineas_acer WHERE rma = '" + identificador + "' AND pallet = '" + pallet + "' " +
                "GROUP BY referencia";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                int index, contador = 1, unidadesTotales = 0, unidadesTotalesPunteadas = 0;

                while (mySqlDataReader.Read())
                {
                    index = dgvAcer.Rows.Add();

                    dgvAcer.Rows[index].Cells["contador_acer"].Value = contador;
                    dgvAcer.Rows[index].Cells["referencia_acer"].Value = mySqlDataReader["referencia"].ToString();
                    dgvAcer.Rows[index].Cells["unidades_acer"].Value = mySqlDataReader["unidades"].ToString();
                    dgvAcer.Rows[index].Cells["unidadesPunteadas_acer"].Value = mySqlDataReader["unidadesPunteadas"].ToString();

                    unidadesTotales += int.Parse(mySqlDataReader["unidades"].ToString());
                    unidadesTotalesPunteadas += int.Parse(mySqlDataReader["unidadesPunteadas"].ToString());

                    if(mySqlDataReader["unidades"].ToString() == "0")
                    {
                        foreach(DataGridViewCell cell in dgvAcer.Rows[index].Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                        }
                    }

                    contador++;

                    query = "SELECT nombrePallet FROM pallets " +
                        "INNER JOIN lineas_acer ON pallets.idPallet = lineas_acer.palletDestino " +
                        "WHERE lineas_acer.referencia = '" + mySqlDataReader["referencia"].ToString() + "' AND " +
                        "rma = '" + identificador + "' AND lineas_acer.pallet = '" + pallet + "' GROUP BY lineas_acer.palletDestino";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        while (mySqlDataReader2.Read())
                        {
                            dgvAcer.Rows[index].Cells["palletsDestino_acer"].Value += mySqlDataReader2["nombrePallet"].ToString() + " ";
                        }
                    }
                    mySqlDataReader2.Close();
                }

                lblNumPunteadas_acer.Text = unidadesTotalesPunteadas + "/" + unidadesTotales;
            }
            mySqlDataReader.Close();

            foreach(DataGridViewRow row in dgvAcer.Rows)
            {
                query = "SELECT observaciones FROM observaciones_acer WHERE referencia = '" + row.Cells["referencia_acer"].Value.ToString() + "' " +
                    "AND rma = '" + identificador + "' AND pallet = '" + pallet + "'";
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                if (mySqlDataReader2.HasRows)
                {
                    mySqlDataReader2.Read();
                    
                    row.Cells["observaciones_acer"].Value = mySqlDataReader2["observaciones"].ToString();
                    
                }
                mySqlDataReader2.Close();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
        }

        public void realizaAcer(DataGridView dgvAcer, DataGridViewCellEventArgs e, String identificador, String pallet, String palletDestino, Panel pnlDespuntear_acer, int idUser)
        {
            int error = 0;
            String camposFaltantes = "";

            if (e.RowIndex != -1 && dgvAcer.Columns["puntear_acer"].Index == e.ColumnIndex)
            {
                
                if(pnlDespuntear_acer.BackColor == Color.LightGray)
                {
                    if (identificador == "" || pallet == "")
                    {
                        camposFaltantes = "(Identificador, Pallet)";
                        error = 1; goto finRealizarAcer;
                    }
                }
                else
                {
                    if (identificador == "" || pallet == "" || palletDestino == "")
                    {
                        camposFaltantes = "(Identificador, Pallet, Pallet Destino)";
                        error = 1; goto finRealizarAcer;
                    }
                }
                
                //Dependiendo de el modo en el que se encuentre la tabla restaremos o sumaremos
                String operacion = " + 1";

                if (pnlDespuntear_acer.BackColor == Color.LightGray)
                {
                    operacion =  " - 1";

                    if (int.Parse(dgvAcer.Rows[e.RowIndex].Cells["unidadesPunteadas_acer"].Value.ToString()) < 1)
                    {
                        error = 2; goto finRealizarAcer;
                    }
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String referencia = dgvAcer.Rows[e.RowIndex].Cells["referencia_acer"].Value.ToString();
                String idLineasAcer = "";

                //Si está insertando buscaré una línea que tenga la unidad a 0
                if (pnlDespuntear_acer.BackColor == Color.LightCoral)
                {
                    String idPalletDestino = "";

                    query = "SELECT idPallet FROM pallets " +
                        "WHERE nombrePallet = '" + palletDestino + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        idPalletDestino = mySqlDataReader["idPallet"].ToString();
                    }
                    mySqlDataReader.Close();

                    query = "SELECT idLineasAcer FROM  lineas_acer " +
                        "WHERE referencia = '" + referencia + "' AND rma = '" + identificador + "' " +
                        "AND pallet = '" + pallet + "' AND unidadesPunteadas = '0' LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    //Si tiene filas significa que todavía le quedaban por tratar, por lo que haré un update de +1
                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        idLineasAcer = mySqlDataReader["idLineasAcer"].ToString();

                        mySqlDataReader.Close();

                        //Sumo una unidad a ese registro leído
                        query = "UPDATE lineas_acer SET unidadesPunteadas = '1', " +
                            "palletDestino = '" + idPalletDestino + "', idUser = '" + idUser + "', diaTest = '" + DateTime.Now.ToString("yyyy-MM-dd") + "' " +
                            "WHERE idLineasAcer = '" + idLineasAcer + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        int numOrden = cargaNumOrden(idPalletDestino, "", 0, 0);
                        query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) VALUES " +
                                "('" + idPalletDestino + "', '" + idLineasAcer + "', '" + numOrden + "')";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        String observacion = "";

                        try
                        {
                            observacion = dgvAcer.Rows[e.RowIndex].Cells["observaciones_acer"].Value.ToString();
                        }
                        catch (NullReferenceException) { }

                        if(observacion != "")
                        {
                            query = "SELECT idObservacion FROM observaciones_acer " +
                                "WHERE referencia = '" + referencia + "' AND rma = '" + identificador + "' " +
                                "AND pallet = '" + pallet + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                int idObservacion = int.Parse(mySqlDataReader["idObservacion"].ToString());
                                mySqlDataReader.Close();

                                query = "UPDATE observaciones_acer SET observacion = '" + observacion + "' " +
                                    "WHERE idObservacion = '" + idObservacion + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                            else
                            {
                                mySqlDataReader.Close();

                                query = "INSERT INTO observaciones_acer (rma, pallet, referencia, observaciones) " +
                                    "VALUES ('" + identificador + "', '" + pallet + "', '" + referencia + "', '" + observacion + "')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                           
                        }

                        utiles.imprimirEtiquetaArticulo(idLineasAcer, referencia, "SIN CMMF", idUser, palletDestino, identificador, "");

                        DateTime ahora = DateTime.Today;

                        insertHistorialArticulosHora(ahora, palletDestino.Split('-')[0], idUser, 1);

                        try
                        {
                            if (!dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value.ToString().Contains(palletDestino))
                            {
                                if (dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value.ToString() == "")
                                {
                                    dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value = palletDestino;
                                }
                                else
                                {
                                    dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value = dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value + " " + palletDestino;
                                }
                            }
                        }
                        catch (NullReferenceException)
                        {
                            dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value = palletDestino;
                        }
                    }
                    //Si no encuentra lineas significa que ya ha tratado todos los que estaban pendientes de llegar, 
                    //por lo que ahora tendré que añadir uno nuevo en la tabla también de líneas_rma para llevar el control
                    else
                    {
                        mySqlDataReader.Close();

                        query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            utiles = new Utiles();
                            idLineasAcer = utiles.calculaUltimoDigitoCodigo(mySqlDataReader["idLineas_rma"].ToString());
                        }
                        mySqlDataReader.Close();

                        //Sacamos estos dos datos para tener la información pareja
                        String productModel = "", productBrand = "";

                        query = "SELECT productModel, productBrand FROM lineas_acer " +
                            "WHERE referencia = '" + referencia + "' AND rma = '" + identificador + "' " +
                            "AND pallet = '" + pallet + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            productModel = mySqlDataReader["productModel"].ToString();
                            productBrand = mySqlDataReader["productBrand"].ToString();
                        }
                        mySqlDataReader.Close();

                        //Insertamos en las dos tablas
                        query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, " +
                            "referencia, descripcion, mr, alarma, facturado, motivoRechazo, " +
                            "udPedido, udAnuladas, udAlbaran, codFamilia, subCodFamilia, " +
                            "descripcionMarca, llegada) " +
                            "VALUES ('" + idLineasAcer + "', '" + identificador + "', '" + identificador + "', '', " +
                            "'" + referencia + "', '" + productModel + "', '', '', '', '', " +
                            "'1', '1', '1', '0', '', '', 'Insertada')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "INSERT INTO lineas_acer (idLineasAcer, referencia, productBrand, productModel, unidades, unidadesPunteadas, pallet, rma, palletDestino, idUser, diaTest) VALUES " +
                                "('" + idLineasAcer + "', '" + referencia + "', '" + productBrand + "', '" + productModel + "', '0', '1', '" + pallet + "', '" + identificador + "', '" + idPalletDestino + "', '" + idUser + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        int numOrden = cargaNumOrden(idPalletDestino, "", 0, 0);
                        query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) VALUES " +
                                "('" + idPalletDestino + "', '" + idLineasAcer + "', '" + numOrden + "')";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        //dgvAcer.Rows[e.RowIndex].Cells["unidades_acer"].Value = (int.Parse(dgvAcer.Rows[e.RowIndex].Cells["unidades_acer"].Value.ToString()) + 1);

                        utiles.imprimirEtiquetaArticulo(idLineasAcer, referencia, "SIN CMMF (I)", idUser, palletDestino, identificador, "");

                        DateTime ahora = DateTime.Today;

                        insertHistorialArticulosHora(ahora, palletDestino.Split('-')[0], idUser, 1);

                        try
                        {
                            if (!dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value.ToString().Contains(palletDestino))
                            {
                                if (dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value.ToString() == "")
                                {
                                    dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value = palletDestino;
                                }
                                else
                                {
                                    dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value = dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value + " " + palletDestino;
                                }
                            }
                        }
                        catch (NullReferenceException)
                        {
                            dgvAcer.Rows[e.RowIndex].Cells["palletsDestino_acer"].Value = palletDestino;
                        }
                    }
                }
                //Si está eliminando unidades
                else
                {
                    //Comprobamos si de las unidades ya tratadas de la referencia dentro de ese pallet están todas
                    //en el mimso pallet o en varios pallets distintos.
                    query = "SELECT COUNT(palletDestino) AS cantidadPallets FROM lineas_acer " +
                        "WHERE referencia = '" + referencia + "' AND rma = '" + identificador + "' " +
                        "AND pallet = '" + pallet + "' AND palletDestino != '0'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        //Si la cantidad de pallets es mayor que uno mostraré una ventana emergente con todos los 
                        //posibles pallets, para que el usuario decida de cual de ellos quiere descontar las unidades.
                        if (int.Parse(mySqlDataReader["cantidadPallets"].ToString()) > 1)
                        {
                            mySqlDataReader.Close();

                            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(referencia, pallet, identificador, dgvAcer, e);
                            especificacionFamilia.Show();
                        }
                        //En caso de que solo haya un pallet descontaré la unidad automáticamente
                        else
                        {
                            mySqlDataReader.Close();

                            //Buscaremos primero si de la referencia que va a elimiar lineas hay una 
                            //insertada de más, es decir, que la habían añadido sobrepasando las unidades
                            //establecidas que iban a llegar, de ser así eliminaremos esa primero completamente
                            query = "SELECT idLineas_rma " +
                                "FROM lineas_rma " +
                                "INNER JOIN lineas_acer ON lineas_rma.idLineas_rma = lineas_acer.idLineasAcer " +
                                "WHERE lineas_rma.referencia = '" + referencia + "' AND lineas_rma.rma = '" + identificador + "' " +
                                "AND lineas_acer.pallet = '" + pallet + "' AND llegada = 'Insertada' LIMIT 1";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                idLineasAcer = mySqlDataReader["idLineas_rma"].ToString();
                                mySqlDataReader.Close();

                                query = "DELETE FROM lineas_rma " +
                                   "WHERE idLineas_rma = '" + idLineasAcer + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "DELETE FROM lineas_acer " +
                                   "WHERE idLineasAcer = '" + idLineasAcer + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + idLineasAcer + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                dgvAcer.Rows[e.RowIndex].Cells["unidades_acer"].Value = (int.Parse(dgvAcer.Rows[e.RowIndex].Cells["unidades_acer"].Value.ToString()) - 1);
                            }
                            else
                            {
                                mySqlDataReader.Close();

                                //Comprobaré cuantas unidades hay dentro de ese pallet, por si solo hay una, en vez de restarle uno
                                //eliminar directamente la línea.
                                query = "SELECT idLineasAcer FROM lineas_acer " +
                                "WHERE referencia = '" + referencia + "' AND rma = '" + identificador + "' " +
                                    "AND pallet = '" + pallet + "' AND unidadesPunteadas = '1' LIMIT 1";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();
                                    idLineasAcer = mySqlDataReader["idLineasAcer"].ToString();
                                    mySqlDataReader.Close();

                                    query = "UPDATE lineas_acer SET unidadesPunteadas = 0, palletDestino = 0 " +
                                        "WHERE idLineasAcer = '" + idLineasAcer + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + idLineasAcer + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                else
                                {
                                    mySqlDataReader.Close();
                                }
                            }
                        }
                    }
                }

                if(operacion == " + 1")
                {
                    dgvAcer.Rows[e.RowIndex].Cells["unidadesPunteadas_acer"].Value = (int.Parse(dgvAcer.Rows[e.RowIndex].Cells["unidadesPunteadas_acer"].Value.ToString()) + 1);
                }
                else
                {
                    dgvAcer.Rows[e.RowIndex].Cells["unidadesPunteadas_acer"].Value = (int.Parse(dgvAcer.Rows[e.RowIndex].Cells["unidadesPunteadas_acer"].Value.ToString()) - 1);
                }

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }

        finRealizarAcer:
            if(error == 1)
            {
                MessageBox.Show("Alguno de los tres desplegables no está relleno, por favor, selecciona todos los campos necesarios para realizar el punteo.\n\n" + camposFaltantes,
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if(error == 2)
            {
                MessageBox.Show("No puedes quitar una unidad tratada cuando todavía no has tratado ninguna.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void guardaObservacionesAcer(DataGridView dgvAcer, String identificador, String pallet)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                String observacion = "";

                foreach (DataGridViewRow row in dgvAcer.Rows)
                {
                    try
                    {
                        observacion = row.Cells["observaciones_acer"].Value.ToString();
                    }
                    catch (NullReferenceException) 
                    {
                        observacion = "";
                    }

                    if (observacion != "")
                    {
                        query = "SELECT idObservacion FROM observaciones_acer " +
                            "WHERE referencia = '" + row.Cells["referencia_acer"].Value.ToString() + "' AND rma = '" + identificador + "' " +
                            "AND pallet = '" + pallet + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            int idObservacion = int.Parse(mySqlDataReader["idObservacion"].ToString());
                            mySqlDataReader.Close();

                            query = "UPDATE observaciones_acer SET observaciones = '" + observacion + "' " +
                                "WHERE idObservacion = '" + idObservacion + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                        else
                        {
                            mySqlDataReader.Close();

                            query = "INSERT INTO observaciones_acer (rma, pallet, referencia, observaciones) " +
                                "VALUES ('" + identificador + "', '" + pallet + "', '" + row.Cells["referencia_acer"].Value.ToString() + "', '" + observacion + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al actualizar las observaciones. Contacte con FTP Computers.\n\nError: " + ex.Message,
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void guardaObservacionesAcer(String identificador, String observaciones)
        {
            if(identificador != "")
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "UPDATE cabeceras_acer SET observaciones = '" + observaciones + "' WHERE rma = '" + identificador + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                MessageBox.Show("Observación guardada correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            else
            {
                MessageBox.Show("No se ha seleccionado ningún identificador de ACER / Attento.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        } 

        public void cierraAcer(ComboBox cmbIdentificador_acer, ComboBox cmbPallet_acer, DataGridView dgvAcer, Label lblProcedencia_acer, TextBox tbObservaciones_acer, Button btnBuscar_acer, Label lblPallet_acer, Label lblNumPunteadas_acer)
        {
            if (cmbIdentificador_acer.Text != "")
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "UPDATE cabeceras_acer SET test = '1' WHERE rma = '" + cmbIdentificador_acer.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "UPDATE cabeceras_rma SET estado = 'Cerrado', fechaTest = '" + DateTime.Now.ToString("dd/MM/yyyy") + "' WHERE rma = '" + cmbIdentificador_acer.Text + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                cmbIdentificador_acer.Items.RemoveAt(cmbIdentificador_acer.SelectedIndex);
                cmbPallet_acer.Visible = false;
                dgvAcer.Rows.Clear();
                lblProcedencia_acer.Visible = false;
                btnBuscar_acer.Visible = false;
                lblPallet_acer.Visible = false;
                tbObservaciones_acer.Text = "";
                lblNumPunteadas_acer.Text = "0/0";

                MessageBox.Show("RMA cerrado correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            else
            {
                MessageBox.Show("No se ha seleccionado ningún identificador de ACER / Attento.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }


        //___________________________________________________________________ROTURAS__________________________________________________________________________
        public void cargaComboIdentificadorRoturas(ComboBox cmbIdentificador_roturas)
        {
            cmbIdentificador_roturas.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            if(cmbIdentificador_roturas.Name == "cmbIdentificador_roturas")
            {
                query = "SELECT rma FROM cabeceras_roturas WHERE test = '0' AND dtc = 'No'";
            }
            else
            {
                query = "SELECT rma FROM cabeceras_roturas WHERE test = '0' AND dtc = 'Si'";
            }
            
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbIdentificador_roturas.Items.Add(mySqlDataReader["rma"].ToString());
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaPalletsRoturas(String identificador, ComboBox cmbPallet_roturas, Button btnBuscar_roturas)
        {
            cmbPallet_roturas.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            query = "SELECT nombrePallet FROM lineas_roturas WHERE rma = '" + identificador + "' GROUP BY nombrePallet";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                cmbPallet_roturas.Visible = true;
                btnBuscar_roturas.Visible = true;

                while (mySqlDataReader.Read())
                {
                    cmbPallet_roturas.Items.Add(mySqlDataReader["nombrePallet"].ToString());
                }
            }
            else
            {
                cmbPallet_roturas.Visible = false;
                btnBuscar_roturas.Visible = false;
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaDgvRoturas(String identificador, String pallet, DataGridView dgvRoturas, Boolean agrupado, Label lblNumTests_roturas)
        {
            String sufijo = "roturas";

            if(dgvRoturas.Name == "dgvDtc")
            {
                sufijo = "dtc";
            }

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                //Guardamos las observaciones en el caso de que hayan
                foreach (DataGridViewRow row in dgvRoturas.Rows)
                {
                    try
                    {
                        if (row.Cells["observaciones_" + sufijo].Value.ToString() != "")
                        {
                            query = "UPDATE lineas_roturas SET observaciones = '" + row.Cells["observaciones_" + sufijo].Value.ToString() + "' " +
                                "WHERE idLineasRoturas = '" + row.Cells["id__" + sufijo].Value.ToString() + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                    }
                    catch (NullReferenceException) { }
                }

                int totalTests = 0, totalTestsRealizados = 0;
                dgvRoturas.Rows.Clear();

                if (agrupado)
                {
                    query = "SELECT idLineasRoturas, cmmf, referencia, descripcion, codigoIris, conclusion, observaciones, COUNT(*) AS unidadesTotales, estado " +
                        "FROM lineas_roturas " +
                    "WHERE rma = '" + identificador + "' AND nombrePallet = '" + pallet + "' " +
                    "GROUP BY cmmf, codigoIris, conclusion, observaciones, palletDestino, estado";
                }
                else
                {
                    query = "SELECT idLineasRoturas, cmmf, referencia, descripcion, codigoIris, conclusion, observaciones, estado FROM lineas_roturas " +
                    "WHERE rma = '" + identificador + "' AND nombrePallet = '" + pallet + "'";
                }

                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index, cont = 0;
                    String conclusion = "";
                    while (mySqlDataReader.Read())
                    {
                        index = dgvRoturas.Rows.Add();
                        cont++;

                        dgvRoturas.Rows[index].Cells["contador_" + sufijo].Value = cont;
                        dgvRoturas.Rows[index].Cells["id_" + sufijo].Value = mySqlDataReader["idLineasRoturas"].ToString();
                        dgvRoturas.Rows[index].Cells["cmmf_" + sufijo].Value = mySqlDataReader["cmmf"].ToString();
                        dgvRoturas.Rows[index].Cells["referencia_" + sufijo].Value = mySqlDataReader["referencia"].ToString();
                        dgvRoturas.Rows[index].Cells["descripcion_" + sufijo].Value = mySqlDataReader["descripcion"].ToString();

                        if (agrupado)
                        {
                            dgvRoturas.Columns["unidades_" + sufijo].Visible = true;
                            dgvRoturas.Columns["unidadesTotales_" + sufijo].Visible = true;

                            dgvRoturas.Rows[index].Cells["unidadesTotales_" + sufijo].Value = mySqlDataReader["unidadesTotales"].ToString();
                        }
                        else
                        {
                            dgvRoturas.Columns["unidades_" + sufijo].Visible = false;
                            dgvRoturas.Columns["unidadesTotales_" + sufijo].Visible = false;
                        }

                        conclusion = mySqlDataReader["conclusion"].ToString();
                        dgvRoturas.Rows[index].Cells["conclusion_" + sufijo].Value = conclusion;

                        if (conclusion != "")
                        {
                            dgvRoturas.Rows[index].Cells["test_" + sufijo].Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                            dgvRoturas.Rows[index].Cells["test_" + sufijo].Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);
                        }
                        else
                        {
                            dgvRoturas.Rows[index].Cells["test_" + sufijo].Style.BackColor = Color.Red;
                            dgvRoturas.Rows[index].Cells["test_" + sufijo].Style.SelectionBackColor = Color.Salmon;
                        }

                        dgvRoturas.Rows[index].Cells["observaciones_" + sufijo].Value = mySqlDataReader["observaciones"].ToString();
                        dgvRoturas.Rows[index].Cells["codigoIris_" + sufijo].Value = mySqlDataReader["codigoIris"].ToString();

                        if (agrupado)
                        {
                            totalTests += int.Parse(mySqlDataReader["unidadesTotales"].ToString());
                            if(conclusion != "")
                            {
                                totalTestsRealizados += int.Parse(mySqlDataReader["unidadesTotales"].ToString());
                            }
                        }
                        else
                        {
                            totalTests++;
                            if (conclusion != "")
                            {
                                totalTestsRealizados ++;
                            }
                        }

                        if(mySqlDataReader["estado"].ToString() == "Insertada")
                        {
                            foreach (DataGridViewCell cell in dgvRoturas.Rows[index].Cells)
                            {
                                //Si la columna es la del botón de realizar el test pondrá los colores distintos
                                if (cell != dgvRoturas.Rows[index].Cells["test_" + sufijo])
                                { 
                                    cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                                    cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                                }
                            }
                        }
                        else if(mySqlDataReader["estado"].ToString() == "Incidencia")
                        {
                            foreach (DataGridViewCell cell in dgvRoturas.Rows[index].Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                                cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                            }
                        }
                    }
                }
                mySqlDataReader.Close();

                lblNumTests_roturas.Text = totalTestsRealizados + "/" + totalTests;

                foreach(DataGridViewRow row in dgvRoturas.Rows)
                {
                    query = "SELECT pallets.nombrePallet FROM pallets " +
                        "INNER JOIN lineas_roturas ON pallets.idPallet = lineas_roturas.palletDestino " +
                    "WHERE lineas_roturas.idLineasRoturas = '" + row.Cells["id_" + sufijo].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        row.Cells["palletDestino_" + sufijo].Value = mySqlDataReader["nombrePallet"].ToString();

                        if (agrupado)
                        {
                            row.Cells["unidades_" + sufijo].Value = row.Cells["unidadesTotales_" + sufijo].Value.ToString();
                        }
                    }
                    else if(agrupado)
                    {
                        row.Cells["unidades_" + sufijo].Value = 1;
                    }
                    mySqlDataReader.Close();
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar la información de roturas.",
                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public int realizaTestRoturas(String idArticulo, DataGridView dgvRoturas, DataGridViewCellEventArgs e, String nombrePallet, int idUser, String codigoIris, String conclusionFinal, Boolean agrupado, String rma, String pallet)
        {
            int correcto = 0;

            String sufijo = "roturas";

            if(dgvRoturas.Name == "dgvDtc")
            {
                sufijo = "dtc";
            }

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                String idPallet = "";
                Boolean nuevaLinea = false;
                int edicion = 0, numOrden = 0;

                query = "SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePallet + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    idPallet = mySqlDataReader["idPallet"].ToString();
                }
                mySqlDataReader.Close();

                query = "SELECT relacion_num_orden.numOrden, relacion_num_orden.idPallet " +
                              "FROM relacion_num_orden " +
                              "WHERE idArticulo = '" + idArticulo + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    edicion = 1;
                }
                mySqlDataReader.Close();

                String conclusion = calculaDestino(nombrePallet.Split('-')[0], codigoIris, conclusionFinal);
                
                String cmmf = dgvRoturas.Rows[e.RowIndex].Cells["cmmf_" + sufijo].Value.ToString();
                String referencia = dgvRoturas.Rows[e.RowIndex].Cells["referencia_" + sufijo].Value.ToString();

                if (agrupado)
                {
                    int unidades = int.Parse(dgvRoturas.Rows[e.RowIndex].Cells["unidades_" + sufijo].Value.ToString());
                    int unidadesTotales = int.Parse(dgvRoturas.Rows[e.RowIndex].Cells["unidadesTotales_" + sufijo].Value.ToString());
                    String palletDestino = "", codigoIrisActual = "", observaciones = "";

                    try
                    {
                        palletDestino = dgvRoturas.Rows[e.RowIndex].Cells["palletDestino_" + sufijo].Value.ToString();
                        codigoIrisActual = dgvRoturas.Rows[e.RowIndex].Cells["codigoIris_" + sufijo].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    try
                    {
                        observaciones = dgvRoturas.Rows[e.RowIndex].Cells["observaciones_" + sufijo].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    query = "SELECT idPallet FROM pallets WHERE nombrePallet = '" + palletDestino + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        palletDestino = mySqlDataReader["idPallet"].ToString();
                    }
                    else
                    {
                        palletDestino = "0";
                    }
                    mySqlDataReader.Close();

                    query = "SELECT idLineasRoturas FROM lineas_roturas WHERE cmmf = '" + cmmf + "' AND " +
                        "palletDestino = '" + palletDestino + "' AND codigoIris = '" + codigoIrisActual + "' AND " +
                        "observaciones = '" + observaciones + "' AND rma = '" + rma + "' AND nombrePallet = '" + pallet + "' LIMIT " + unidades;
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        String observacionesLinea;

                        while (mySqlDataReader.Read())
                        {
                            try
                            {
                                observacionesLinea = dgvRoturas.Rows[e.RowIndex].Cells["observaciones_" + sufijo].Value.ToString();
                            }
                            catch (NullReferenceException) 
                            {
                                observacionesLinea = "";
                            }

                            //Buscamos el tiempo inicial del test, a partir del 21/11/2025 quieren tenerlo en la línea guardado
                            query = "SELECT tiempoInicio FROM tiempo_test_aux WHERE idArticulo = '" + mySqlDataReader["idLineasRoturas"].ToString() + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            DateTime tiempoFin = DateTime.Now;
                            DateTime tiempoInicio = DateTime.Now;
                            TimeSpan tiempoTardadoTS = tiempoFin - tiempoInicio;

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Read();
                                tiempoInicio = DateTime.Parse(mySqlDataReader2["tiempoInicio"].ToString());

                                tiempoTardadoTS = tiempoFin - tiempoInicio;
                            }
                            mySqlDataReader2.Close();
                            String tiempoTardado = tiempoTardadoTS.ToString().Substring(0, 8);

                            query = "DELETE FROM tiempo_test_aux WHERE idArticulo = '" + mySqlDataReader["idLineasRoturas"].ToString() + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            foreach (DataGridViewCell cell in dgvRoturas.Rows[e.RowIndex].Cells)
                            {
                                //Restablece los colores por defecto
                                if (cell != dgvRoturas.Rows[e.RowIndex].Cells["test_" + sufijo])
                                {
                                    cell.Style.BackColor = Color.White;
                                    cell.Style.SelectionBackColor = System.Drawing.SystemColors.Highlight;
                                    cell.Style.SelectionForeColor = Color.White;
                                }
                            }

                            query = "UPDATE lineas_roturas SET palletDestino = '" + idPallet + "', idUser = '" + idUser + "', diaTest = '" + DateTime.Today.ToString("yyyy-MM-dd") + "', " +
                                "tiempoTardado = '" + tiempoTardado + "', horaInicioTest = '" + tiempoInicio + "', horaTest = '" + tiempoFin + "', " +
                                "codigoIris = '" + codigoIris + "', conclusion = '" + conclusion + "', observaciones = '" + observacionesLinea + "' " +
                                "WHERE idLineasRoturas = '" + mySqlDataReader["idLineasRoturas"].ToString() + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                                "VALUES('" + idUser + "', 'Test de " + sufijo + " realizado del producto con Id: " + idArticulo + ", referencia: " + referencia + " y cmmf: " + cmmf + " en el RMA: " + rma + " " +
                                "y mandado al pallet: " + nombrePallet + " con código IRIS: " + codigoIris + "', '" + DateTime.Now + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand.ExecuteNonQuery();

                            numOrden = cargaNumOrden(idPallet, mySqlDataReader["idLineasRoturas"].ToString(), edicion, 0);

                            if(edicion == 0)
                            {
                                query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) VALUES " +
                                    "('" + idPallet + "', '" + mySqlDataReader["idLineasRoturas"].ToString() + "', '" + numOrden + "')";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlCommand2.ExecuteNonQuery();
                            }

                            utiles.imprimirEtiquetaArticulo(mySqlDataReader["idLineasRoturas"].ToString(), referencia, cmmf, idUser, nombrePallet, rma, "");
                            Thread.Sleep(1000);
                        }
                        DateTime ahora = DateTime.Today;

                        insertHistorialArticulosHora(ahora, nombrePallet.Split('-')[0], idUser, unidades);
                    }
                    mySqlDataReader.Close();

                    if(unidades != unidadesTotales)
                    {
                        int index = dgvRoturas.Rows.Add();

                        dgvRoturas.Rows[index].Cells["id_" + sufijo].Value = "0";
                        dgvRoturas.Rows[index].Cells["cmmf_" + sufijo].Value = cmmf;
                        dgvRoturas.Rows[index].Cells["referencia_" + sufijo].Value = dgvRoturas.Rows[e.RowIndex].Cells["referencia_roturas"].Value.ToString();
                        dgvRoturas.Rows[index].Cells["descripcion_" + sufijo].Value = dgvRoturas.Rows[e.RowIndex].Cells["descripcion_roturas"].Value.ToString();
                        dgvRoturas.Rows[index].Cells["unidades_" + sufijo].Value = unidades;
                        dgvRoturas.Rows[index].Cells["unidadesTotales_" + sufijo].Value = unidades;
                        dgvRoturas.Rows[index].Cells["conclusion_" + sufijo].Value = conclusion;
                        dgvRoturas.Rows[index].Cells["palletDestino_" + sufijo].Value = nombrePallet;
                        dgvRoturas.Rows[index].Cells["test_" + sufijo].Style.BackColor = Color.FromArgb(255, 40, 180, 99);
                        dgvRoturas.Rows[index].Cells["test_" + sufijo].Style.SelectionBackColor = Color.FromArgb(255, 130, 224, 170);
                        dgvRoturas.Rows[index].Cells["observaciones_" + sufijo].Value = observaciones;
                        dgvRoturas.Rows[index].Cells["codigoIris_" + sufijo].Value = codigoIris;

                        DataGridViewRow row = dgvRoturas.Rows[index];
                        dgvRoturas.Rows.RemoveAt(index);
                        dgvRoturas.Rows.Insert(e.RowIndex + 1, row);

                        dgvRoturas.Rows[e.RowIndex].Cells["unidadesTotales_" + sufijo].Value = unidadesTotales - unidades;
                        dgvRoturas.Rows[e.RowIndex].Cells["unidades_" + sufijo].Value = 1;

                        nuevaLinea = true;
                    }
                }
                else
                {
                    String obvservaciones = "";

                    try
                    {
                        obvservaciones = dgvRoturas.Rows[e.RowIndex].Cells["observaciones_" + sufijo].Value.ToString();
                    }
                    catch (Exception) { }

                    //Buscamos el tiempo inici1012al del test, a partir del 21/11/2025 quieren tenerlo en la línea guardado
                    query = "SELECT tiempoInicio FROM tiempo_test_aux WHERE idArticulo = '" + idArticulo + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    DateTime tiempoFin = DateTime.Now;
                    DateTime tiempoInicio = DateTime.Now;
                    TimeSpan tiempoTardadoTS = tiempoFin - tiempoInicio;

                    if (mySqlDataReader2.HasRows)
                    {
                        mySqlDataReader2.Read();
                        tiempoInicio = DateTime.Parse(mySqlDataReader2["tiempoInicio"].ToString());

                        tiempoTardadoTS = tiempoFin - tiempoInicio;
                    }
                    mySqlDataReader2.Close();
                    String tiempoTardado = tiempoTardadoTS.ToString().Substring(0, 8);

                    query = "DELETE FROM tiempo_test_aux WHERE idArticulo = '" + idArticulo + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlCommand2.ExecuteNonQuery();

                    foreach (DataGridViewCell cell in dgvRoturas.Rows[e.RowIndex].Cells)
                    {
                        //Restablece los colores por defecto
                        if (cell != dgvRoturas.Rows[e.RowIndex].Cells["test_" + sufijo])
                        {
                            cell.Style.BackColor = Color.White;
                            cell.Style.SelectionBackColor = System.Drawing.SystemColors.Highlight;
                            cell.Style.SelectionForeColor = Color.White;
                        }
                    }

                    query = "UPDATE lineas_roturas SET palletDestino = '" + idPallet + "', idUser = '" + idUser + "', diaTest = '" + DateTime.Today.ToString("yyyy-MM-dd") + "', " +
                        "tiempoTardado = '" + tiempoTardado + "', horaInicioTest = '" + tiempoInicio.ToString("HH:mm:ss") + "', horaTest = '" + tiempoFin.ToString("HH:mm:ss") + "', " +
                        "codigoIris = '" + codigoIris + "', conclusion = '" + conclusion + "', observaciones = '" + obvservaciones + "' " +
                        "WHERE idLineasRoturas = '" + idArticulo + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                    "VALUES('" + idUser + "', 'Test de " + sufijo + " realizado del producto con Id: " + idArticulo + ", referencia: " + referencia + " y cmmf: " + cmmf + " en el RMA: " + rma + " " +
                    "y mandado al pallet: " + nombrePallet + " con código IRIS: " + codigoIris + "', '" + DateTime.Now + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    numOrden = cargaNumOrden(idPallet, idArticulo, edicion, 0);

                    if (edicion == 0)
                    {
                        query = "INSERT INTO relacion_num_orden (idPallet, idArticulo, numOrden) VALUES " +
                            "('" + idPallet + "', '" + idArticulo + "', '" + numOrden + "')";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();
                    }

                    DateTime ahora = DateTime.Today;

                    insertHistorialArticulosHora(ahora, nombrePallet.Split('-')[0], idUser, 1);

                    utiles.imprimirEtiquetaArticulo(idArticulo, referencia, cmmf, idUser, nombrePallet, rma, "");
                }

                if (!nuevaLinea)
                {
                    dgvRoturas.Rows[e.RowIndex].Cells["test_" + sufijo].Style.BackColor = Color.Green;
                    dgvRoturas.Rows[e.RowIndex].Cells["test_" + sufijo].Style.SelectionBackColor = Color.PaleGreen;
                    dgvRoturas.Rows[e.RowIndex].Cells["conclusion_" + sufijo].Value = conclusion;
                    dgvRoturas.Rows[e.RowIndex].Cells["palletDestino_" + sufijo].Value = nombrePallet;
                    dgvRoturas.Rows[e.RowIndex].Cells["codigoIris_" + sufijo].Value = codigoIris;
                }

                correcto = 1;

                MessageBox.Show("Test concluido con éxito.",
                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex) 
            {
                MessageBox.Show("Ha ocurrido un error inesperado al realizar el test de Roturas. Contacte con FTP Computers.\n\nError: " + ex,
                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                correcto = -1;
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
            return correcto;
        }

        public void marcarCerradoAlbaranRoturas(String albaran)
        {
            try
            {
                if (albaran != "")
                {

                    DialogResult confirm = MessageBox.Show("¿Estás seguro de que deseas marcar TODO el albarán como cerrado?\n\nAVISO: TODO EL ALBARÁN, NO EL PALLET ESPECÍFICO.",
                            "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                    if(confirm == DialogResult.Yes)
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        String query = "UPDATE cabeceras_roturas SET test = 1 WHERE rma = '" + albaran + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                        MessageBox.Show("Albarán cerrado correctamente.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    } 
                }
                else
                {
                    MessageBox.Show("No se ha seleccionado ningún albarán en el desplegable para marcar como cerrado.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al marcar como cerrado el albarán seleccionado.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void guardarObservacionGeneralRoturas(String albaran, String observacion)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "UPDATE cabeceras_roturas SET observacionesTest = '" + observacion + "' WHERE rma = '" + albaran + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                MessageBox.Show("Observación guardada correctamente.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al guardar la observación.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void muestraVentanaRealizarRoturas()
        {
            
        }
    }
}
