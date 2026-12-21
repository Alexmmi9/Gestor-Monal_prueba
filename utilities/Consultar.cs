using Gestor_Monal.controller;
using Gestor_Monal.view;
using Gestor_Monal_prueba.controller;
using Gestor_Monal_prueba.view;
using MySql.Data.MySqlClient;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace Gestor_Monal_prueba.utilities
{
    class Consultar
    {
        //Variables de conexion.
        private MySqlConnection mySqlConection = null, mySqlConection2;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand, mySqlCommand2;
        private MySqlDataReader mySqlDataReader, mySqlDataReader2;
        private MySqlDataAdapter mySqlDataAdapter;
        private DataTable dataTable;

        //Metodo que carga los comboboxs de consultar lote.
        public void cargaComboBoxLote(ComboBox cmbCliente_consultar, String whereQuery)
        {
            // Rellenar combobox de clientes en consultar RMA.
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT nombre FROM clientes ";
            mySqlCommand = new MySqlCommand(query, mySqlConection);

            mySqlDataAdapter = new MySqlDataAdapter(mySqlCommand);
            dataTable = new DataTable();
            mySqlDataAdapter.Fill(dataTable);

            cmbCliente_consultar.DisplayMember = "nombre";
            cmbCliente_consultar.DataSource = dataTable;

            cmbCliente_consultar.AllowDrop = false;

            cmbCliente_consultar.AutoCompleteMode = AutoCompleteMode.Suggest;
            cmbCliente_consultar.AutoCompleteSource = AutoCompleteSource.ListItems;

            //mySqlDataReader.Close();
            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            //Para que no salga texto en el desplegable de primeras.
            cmbCliente_consultar.SelectedIndex = -1;
        }

        //Metodo que carga los combobox de consultar lote.
        public void cargaComboBoxPallet(ComboBox cmbLocalizacion_consultar, ComboBox cmbTipoPallet_consultar)
        {

            cmbLocalizacion_consultar.Items.Clear();

            cmbLocalizacion_consultar.Items.Add("Localización");
            cmbLocalizacion_consultar.Items.Add("Almacen interior");
            cmbLocalizacion_consultar.Items.Add("Almacen exterior");
            cmbLocalizacion_consultar.Items.Add("Almacen trasero");
            cmbLocalizacion_consultar.Items.Add("Almacen delantero");

            cmbTipoPallet_consultar.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'Test' OR tipoPallet = 'Limpieza' OR tipoPallet = 'Pre test' OR tipoPallet = 'PN'  " +
                "GROUP BY nombrePallet";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbTipoPallet_consultar.Items.Add(mySqlDataReader["nombrePallet"].ToString());
                }
            }
            mySqlDataReader.Close();
            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        //Metodo que carga todos los lotes en el datagriview de consultar lotes.
        public String cargaLotes(String whereQuery, String whereQueryEntradas, String innerQuery, DataGridView dgvConsultarLote)
        {
            String respuestaContador = "";
            int contadorRMAsCerrados = 0, contadorTotalRMAs = 0;

            try
            {
                dgvConsultarLote.Rows.Clear();

                String limit = "LIMIT 50";

                if (whereQuery != "")
                {
                    limit = "LIMIT 1000";
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                String query = "SELECT cabeceras_rma.rma, nDevolucion, `nombre`, `estado`, `fechaEntrega`, `udTotalesPedido`, `observaciones` , `moPed`, numAlbaran, fechaAbono, fechaTest, agencia " +
                    "FROM `cabeceras_rma` " +
                    "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " + innerQuery + " " +
                    "WHERE cabeceras_rma.rma != '' " + whereQuery + " GROUP BY rma " + limit;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                   
                    while (mySqlDataReader.Read())
                    {
                        String rma = mySqlDataReader["rma"].ToString();
                        String nDevolucion = mySqlDataReader["nDevolucion"].ToString();

                        String nombre = "";

                        if (dgvConsultarLote.Name == "dgvConsultarLote")
                        {
                            nombre = mySqlDataReader["nombre"].ToString();
                        }
                        else
                        {
                            nombre = mySqlDataReader["agencia"].ToString();

                            if(nombre == "")
                            {
                                nombre = mySqlDataReader["nombre"].ToString();
                            }
                        } 

                        String estado = mySqlDataReader["estado"].ToString();

                        int udTotales = int.Parse(mySqlDataReader["udTotalesPedido"].ToString());
                        String observaciones = mySqlDataReader["observaciones"].ToString();
                        String moPed = mySqlDataReader["moPed"].ToString();
                        String numAlbaran = mySqlDataReader["numAlbaran"].ToString();

                        String fechaEntrega = "", fechaAbono = "";

                        try
                        {
                            fechaEntrega = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                            fechaAbono = mySqlDataReader["fechaAbono"].ToString().Substring(0, 10);
                        }
                        catch (MySql.Data.Types.MySqlConversionException) { }

                        String fechaTest = mySqlDataReader["fechaTest"].ToString();

                        if (fechaTest != "")
                        {
                            contadorRMAsCerrados++;
                        }

                        if (fechaEntrega == "11/11/1111")
                        {
                            fechaEntrega = "";
                        }

                        //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                        index = dgvConsultarLote.Rows.Add();

                        if(dgvConsultarLote.Name == "dgvConsultarLote")
                        {
                            dgvConsultarLote.Rows[index].Cells["consultar_rma"].Value = rma;
                            dgvConsultarLote.Rows[index].Cells["consultar_nDevolucion"].Value = nDevolucion;
                            dgvConsultarLote.Rows[index].Cells["consultar_nombre"].Value = nombre;

                            if(numAlbaran != "")
                            {
                                dgvConsultarLote.Rows[index].Cells["consultar_estado"].Value = "Abonado";
                            }
                            else if(fechaTest != "")
                            {
                                dgvConsultarLote.Rows[index].Cells["consultar_estado"].Value = "Cerrado";
                            }
                            else
                            {
                                query = "SELECT id_pallet_lote FROM pallet_lote WHERE rma = '" + rma + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    dgvConsultarLote.Rows[index].Cells["consultar_estado"].Value = "En almacen";
                                }
                                else
                                {
                                    dgvConsultarLote.Rows[index].Cells["consultar_estado"].Value = "En proceso";
                                }
                                mySqlDataReader2.Close();
                            }

                            dgvConsultarLote.Rows[index].Cells["consultar_fechaEntrega"].Value = fechaEntrega;
                            dgvConsultarLote.Rows[index].Cells["consultar_fechaTest"].Value = fechaTest;
                            dgvConsultarLote.Rows[index].Cells["consultar_fechaAbono"].Value = fechaAbono;
                            dgvConsultarLote.Rows[index].Cells["consultar_udTotalesAlbaran"].Value = udTotales;
                            dgvConsultarLote.Rows[index].Cells["consultar_numAlbaran"].Value = numAlbaran;
                            dgvConsultarLote.Rows[index].Cells["consultar_observaciones"].Value = observaciones;
                            dgvConsultarLote.Rows[index].Cells["consultar_moPed"].Value = moPed;
                            dgvConsultarLote.Rows[index].Cells["consultar_numEntrada"].Value = 1;
                        }
                        else
                        {
                            dgvConsultarLote.Rows[index].Cells["rma_consultarVentaOnlineGeneral"].Value = rma;
                            dgvConsultarLote.Rows[index].Cells["agencia_consultarVentaOnlineGeneral"].Value = nombre;

                            if (numAlbaran != "")
                            {
                                dgvConsultarLote.Rows[index].Cells["estado_consultarVentaOnlineGeneral"].Value = "Abonado";
                            }
                            else if (fechaTest != "")
                            {
                                dgvConsultarLote.Rows[index].Cells["estado_consultarVentaOnlineGeneral"].Value = "Cerrado";
                            }
                            else
                            {
                                query = "SELECT id_pallet_lote FROM pallet_lote WHERE rma = '" + rma + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    dgvConsultarLote.Rows[index].Cells["estado_consultarVentaOnlineGeneral"].Value = "En almacen";
                                }
                                else
                                {
                                    dgvConsultarLote.Rows[index].Cells["estado_consultarVentaOnlineGeneral"].Value = "En proceso";
                                }
                                mySqlDataReader2.Close();
                            }

                            dgvConsultarLote.Rows[index].Cells["fechaEntrega_consultarVentaOnlineGeneral"].Value = fechaEntrega;
                            dgvConsultarLote.Rows[index].Cells["fechaTest_consultarVentaOnlineGeneral"].Value = fechaTest;
                            dgvConsultarLote.Rows[index].Cells["fechaAbono_consultarVentaOnlineGeneral"].Value = fechaAbono;
                            dgvConsultarLote.Rows[index].Cells["udTotales_consultarVentaOnlineGeneral"].Value = udTotales;
                            dgvConsultarLote.Rows[index].Cells["numAlbaran_consultarVentaOnlineGeneral"].Value = numAlbaran;
                            dgvConsultarLote.Rows[index].Cells["observaciones_consultarVentaOnlineGeneral"].Value = observaciones;
                            dgvConsultarLote.Rows[index].Cells["numEntrada_consultarVentaOnlineGeneral"].Value = 1;
                        }

                        contadorTotalRMAs++;
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT entradas.rma, entradas.numEntrada, cabeceras_rma.nDevolucion, clientes.nombre, cabeceras_rma.estado, entradas.fecha, cabeceras_rma.udTotalesPedido, entradas.observacionesAbono , cabeceras_rma.moPed, entradas.numAbono, entradas.fechaAbono, entradas.fechaTest, cabeceras_rma.agencia " +
                    "FROM entradas " +
                    "INNER JOIN cabeceras_rma ON entradas.rma = cabeceras_rma.rma " +
                    "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                    "WHERE entradas.rma != '' " + whereQueryEntradas + " " + limit;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;

                    while (mySqlDataReader.Read())
                    {
                        String rma = mySqlDataReader["rma"].ToString();
                        String nDevolucion = mySqlDataReader["nDevolucion"].ToString();

                        String nombre = "";

                        if (dgvConsultarLote.Name == "dgvConsultarLote")
                        {
                            nombre = mySqlDataReader["nombre"].ToString();
                        }
                        else
                        {
                            nombre = mySqlDataReader["agencia"].ToString();

                            if (nombre == "")
                            {
                                nombre = mySqlDataReader["nombre"].ToString();
                            }
                        }

                        String estado = mySqlDataReader["estado"].ToString();

                        int udTotales = int.Parse(mySqlDataReader["udTotalesPedido"].ToString());
                        int numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString());
                        String observaciones = mySqlDataReader["observacionesAbono"].ToString();
                        String moPed = mySqlDataReader["moPed"].ToString();
                        String numAlbaran = mySqlDataReader["numAbono"].ToString();

                        String fechaEntrega = "", fechaAbono = "";

                        try
                        {
                            fechaEntrega = mySqlDataReader["fecha"].ToString().Substring(0, 10);
                            fechaAbono = mySqlDataReader["fechaAbono"].ToString().Substring(0, 10);
                        }
                        catch (Exception) { }

                        String fechaTest = mySqlDataReader["fechaTest"].ToString();

                        if (fechaTest != "")
                        {
                            contadorRMAsCerrados++;
                        }

                        if (fechaEntrega == "11/11/1111")
                        {
                            fechaEntrega = "";
                        }

                        //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                        index = dgvConsultarLote.Rows.Add();

                        if (dgvConsultarLote.Name == "dgvConsultarLote")
                        {
                            dgvConsultarLote.Rows[index].Cells["consultar_rma"].Value = rma;
                            dgvConsultarLote.Rows[index].Cells["consultar_nDevolucion"].Value = nDevolucion;
                            dgvConsultarLote.Rows[index].Cells["consultar_nombre"].Value = nombre;
                            dgvConsultarLote.Rows[index].Cells["consultar_estado"].Value = estado;

                            if (numAlbaran != "")
                            {
                                dgvConsultarLote.Rows[index].Cells["consultar_estado"].Value = "Abonado";
                            }
                            else if (fechaTest != "")
                            {
                                dgvConsultarLote.Rows[index].Cells["consultar_estado"].Value = "Cerrado";
                            }
                            else
                            {
                                dgvConsultarLote.Rows[index].Cells["consultar_estado"].Value = "En almacen";
                            }

                            dgvConsultarLote.Rows[index].Cells["consultar_fechaEntrega"].Value = fechaEntrega;
                            dgvConsultarLote.Rows[index].Cells["consultar_fechaTest"].Value = fechaTest;
                            dgvConsultarLote.Rows[index].Cells["consultar_fechaAbono"].Value = fechaAbono;
                            dgvConsultarLote.Rows[index].Cells["consultar_udTotalesAlbaran"].Value = udTotales;
                            dgvConsultarLote.Rows[index].Cells["consultar_numAlbaran"].Value = numAlbaran;
                            dgvConsultarLote.Rows[index].Cells["consultar_observaciones"].Value = observaciones;
                            dgvConsultarLote.Rows[index].Cells["consultar_moPed"].Value = moPed;
                            dgvConsultarLote.Rows[index].Cells["consultar_numEntrada"].Value = numEntrada;
                        }
                        else
                        {
                            dgvConsultarLote.Rows[index].Cells["rma_consultarVentaOnlineGeneral"].Value = rma;
                            dgvConsultarLote.Rows[index].Cells["agencia_consultarVentaOnlineGeneral"].Value = nombre;

                            if (numAlbaran != "")
                            {
                                dgvConsultarLote.Rows[index].Cells["estado_consultarVentaOnlineGeneral"].Value = "Abonado";
                            }
                            else if (fechaTest != "")
                            {
                                dgvConsultarLote.Rows[index].Cells["estado_consultarVentaOnlineGeneral"].Value = "Cerrado";
                            }
                            else
                            {
                                dgvConsultarLote.Rows[index].Cells["estado_consultarVentaOnlineGeneral"].Value = "En almacen";
                            }

                            dgvConsultarLote.Rows[index].Cells["fechaEntrega_consultarVentaOnlineGeneral"].Value = fechaEntrega;
                            dgvConsultarLote.Rows[index].Cells["fechaTest_consultarVentaOnlineGeneral"].Value = fechaTest;
                            dgvConsultarLote.Rows[index].Cells["fechaAbono_consultarVentaOnlineGeneral"].Value = fechaAbono;
                            dgvConsultarLote.Rows[index].Cells["udTotales_consultarVentaOnlineGeneral"].Value = udTotales;
                            dgvConsultarLote.Rows[index].Cells["numAlbaran_consultarVentaOnlineGeneral"].Value = numAlbaran;
                            dgvConsultarLote.Rows[index].Cells["observaciones_consultarVentaOnlineGeneral"].Value = observaciones;
                            dgvConsultarLote.Rows[index].Cells["numEntrada_consultarVentaOnlineGeneral"].Value = numEntrada;
                        }

                        contadorTotalRMAs++;
                    }
                }
                mySqlDataReader.Close();

            
            respuestaContador = contadorRMAsCerrados + "/" + contadorTotalRMAs;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al consultar los datos. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            
            return respuestaContador;
        }

        public void gestionPortugal(DataGridView dgvConsultarLote)
        {
            int error = 0;
            String query = "", rma = "", fechaMailSolicitando = "", fechaMailSolucion = "";

            if (dgvConsultarLote.SelectedRows.Count == 0)
            {
                error = 1; goto finGestionPortugal;
            }

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            for(int i = 0; i < dgvConsultarLote.SelectedRows.Count; i++)
            {
                query = "SELECT idTransporte FROM cabecera_camion WHERE idCamion = (SELECT idCamion FROM linea_camion WHERE rma = '" +
                    "" + dgvConsultarLote.SelectedRows[i].Cells["consultar_rma"].Value.ToString() + "' LIMIT 1)";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    if(mySqlDataReader["idtransporte"].ToString() != "2")
                    {
                        rma = dgvConsultarLote.SelectedRows[i].Cells["consultar_rma"].Value.ToString();
                        mySqlDataReader.Close();
                        error = 2; goto finGestionPortugal;
                    }
                }
                else
                {
                    rma = dgvConsultarLote.SelectedRows[i].Cells["consultar_rma"].Value.ToString();
                    mySqlDataReader.Close();
                    error = 2; goto finGestionPortugal;
                }
                mySqlDataReader.Close();
            }

            for (int i = 0; i < dgvConsultarLote.SelectedRows.Count; i++)
            {
                query = "SELECT fechaMailSolicitando, fechaMailSolucion FROM cabeceras_rma " +
                    "WHERE rma = '" + dgvConsultarLote.SelectedRows[i].Cells["consultar_rma"].Value.ToString() + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    try
                    {
                        if (fechaMailSolicitando == "")
                        {
                            try
                            {
                                fechaMailSolicitando = mySqlDataReader["fechaMailSolicitando"].ToString().Substring(0, 10);
                            }
                            catch (Exception)
                            {
                                fechaMailSolicitando = "mal";
                            }
                        }
                        else if (fechaMailSolicitando != mySqlDataReader["fechaMailSolicitando"].ToString().Substring(0, 10))
                        {
                            mySqlDataReader.Close();
                            error = 3; goto finGestionPortugal;
                        }
                    }
                    catch (Exception) { }

                    try
                    {
                        if (fechaMailSolucion == "")
                        {
                            try
                            {
                                fechaMailSolucion = mySqlDataReader["fechaMailSolucion"].ToString().Substring(0, 10);
                            }
                            catch (Exception)
                            {
                                fechaMailSolucion = "mal";
                            }
                        }
                        else if (fechaMailSolucion != mySqlDataReader["fechaMailSolucion"].ToString().Substring(0, 10))
                        {
                            mySqlDataReader.Close();
                            error = 3; goto finGestionPortugal;
                        }
                    }
                    catch (Exception) { }
                }
                mySqlDataReader.Close();
            }

            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvConsultarLote, fechaMailSolicitando, fechaMailSolucion);
            especificacionFamilia.ShowDialog();
            

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

        finGestionPortugal:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha seleccionado ninguna línea a la cual especificar los datos de la gestión de Portugal.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("Uno de los RMA's seleccionados no es de Portugal.\n\nRMA: " + rma + ".",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("Entre los RMA's seleccionados ya hay datos registrados, y no concuerdan entre ellos. Por favor, si va a modificar " +
                        "los datos de dichos RMA's al mismo tiempo asegúrese de que tienen la misma información.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public int caluclaIdCamion(int NCamion, DataGridView dgvConsultarLote, String whereQuery, String whereQueryEntradas)
        {
            int consulta = 1;

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + NCamion + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                int cont = 0;

                while (mySqlDataReader.Read())
                {
                    cont++;
                }

                mySqlDataReader.Close();

                if (cont > 1)
                {
                    consulta = 0;

                    query = "SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + NCamion + "' " +
                        "AND fechaEntrega LIKE '%" + DateTime.Today.ToString("yyyy") + "%'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        cont = 0;

                        while (mySqlDataReader.Read())
                        {
                            cont++;
                        }

                        mySqlDataReader.Close();

                        if (cont > 1)
                        {
                            consulta = 0;

                            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(NCamion, dgvConsultarLote, whereQuery, whereQueryEntradas);
                            especificacionFamilia.Show();

                        }
                        else
                        {
                            consulta = 2;
                        }
                    }

                    /*
                    EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(NCamion, dgvConsultarLote);
                    especificacionFamilia.Show();
                    */
                }
            }
            else
            {
                mySqlDataReader.Close();
            }
            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            return consulta;
        }

        public void anularRMA(DataGridView dgvConsultarLote, int idUsuario)
        {
            int error = 0;

            if (dgvConsultarLote.SelectedRows.Count > 1)
            {
                error = 1; goto finAnular;
            }
            else if (dgvConsultarLote.SelectedRows.Count == 0)
            {
                error = 2; goto finAnular;
            }
            else if (dgvConsultarLote.SelectedRows[0].Cells["consultar_estado"].Value.ToString() == "Abonado")
            {
                error = 3; goto finAnular;
            }

            DialogResult confirm = MessageBox.Show("¿Estás seguro que deseas anular esta entrada?\n\nIMPORTANTE: Esta desaparecerá para siempre y no se podrá revertir el proceso.",
                                "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if (confirm == DialogResult.Yes)
            {
                String rma = dgvConsultarLote.SelectedRows[0].Cells["consultar_rma"].Value.ToString();
                int numEntrada = int.Parse(dgvConsultarLote.SelectedRows[0].Cells["consultar_numEntrada"].Value.ToString());

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                String query = "SELECT idTest_linea FROM linea_test_productos WHERE rma = '" + rma + "' AND numEntrada = '" + numEntrada + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                //Si la entrada a eliminar tiene datos no dejaremos eliminarla
                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Close();
                    error = 4; goto finAnular;
                }
                //En caso de que no tenga datos si que se podrá
                else
                {
                    mySqlDataReader.Close();

                    //Si quiere borrar la primera entrada sacaremos los datos de las siguientes para reordenarlas
                    if(numEntrada == 1)
                    {
                        query = "SELECT * FROM entradas WHERE rma = '" + rma + "' ORDER BY numEntrada ASC";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            while (mySqlDataReader.Read())
                            {
                                //La segunda entrada la pasaremos a la cabecera del RMA
                                if(mySqlDataReader["numEntrada"].ToString() == "2")
                                {
                                    String fechaTest, fechaAbono, fechaEntrega;

                                    try 
                                    { 
                                        fechaTest = mySqlDataReader["fechaTest"].ToString().Substring(0, 10); 
                                    }
                                    catch (Exception) { fechaTest = ""; }

                                    try 
                                    { 
                                        fechaAbono = mySqlDataReader["fechaAbono"].ToString().Substring(0, 10);
                                        fechaAbono = fechaAbono.Split('/')[2] + "-" + fechaAbono.Split('/')[1] + "-" + fechaAbono.Split('/')[0];
                                    }
                                    catch (Exception) { fechaAbono = ""; }

                                    try 
                                    { 
                                        fechaEntrega = mySqlDataReader["fecha"].ToString().Substring(0, 10);
                                        fechaEntrega = fechaEntrega.Split('/')[2] + "-" + fechaEntrega.Split('/')[1] + "-" + fechaEntrega.Split('/')[0];
                                    }
                                    catch (Exception) { fechaEntrega = ""; }

                                    //Pasamos los datos de la segunda entrada a la cabecera del rma
                                    query = "UPDATE cabeceras_rma SET fechaEntrega = '" + fechaEntrega + "', fechaTest = '" + fechaTest + "', " +
                                        "numAlbaran = '" + mySqlDataReader["numAbono"].ToString() + "', fechaAbono = '" + fechaAbono + "', numEntradas = '1', " +
                                        "observaciones = '" + mySqlDataReader["observacionesAbono"].ToString() + "' " +
                                        "WHERE rma = '" + rma + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();

                                    //Luego eliminamos la segunda entrada una vez pasada la información
                                    query = "DELETE FROM entradas WHERE rma = '" + rma + "' AND numEntrada = '2'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();

                                    query = "UPDATE linea_test_productos SET numEntrada = '1' WHERE rma = '" + rma + "' AND numEntrada = '2'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();
                                }
                                //Al resto si es que hay se les restará un 1 en el número
                                else
                                {
                                    query = "UPDATE entradas SET numEntrada = (numEntrada - 1) WHERE rma = '" + rma + "' AND numEntrada = '" + mySqlDataReader["numEntrada"].ToString() + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();

                                    query = "UPDATE linea_test_productos SET numEntrada = (numEntrada - 1) WHERE rma = '" + rma + "' AND numEntrada = '" + mySqlDataReader["numEntrada"].ToString() + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();

                                    query = "UPDATE cabeceras_rma SET numEntradas = (numEntradas - 1) WHERE rma = '" + rma + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();
                                }
                            }
                            mySqlDataReader.Close();
                        }
                        else
                        {
                            mySqlDataReader.Close();

                            error = 5; goto finAnular;
                        }
                    }
                    //Si no se trata de la primera entrada la que está borrando simplemente a partir de la borrada restaremos un 1 a las siguientes
                    else
                    {
                        query = "SELECT * FROM entradas WHERE rma = '" + rma + "' AND numEntrada >= '" + numEntrada + "' ORDER BY numEntrada ASC";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            while (mySqlDataReader.Read())
                            {
                                if (int.Parse(mySqlDataReader["numEntrada"].ToString()) == numEntrada)
                                {
                                    //Eliminamos la entrada seleccionada
                                    query = "DELETE FROM entradas WHERE rma = '" + rma + "' AND numEntrada = '" + numEntrada + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();

                                    //Restamos 1 al total de número de entradas de la cabecera del rma
                                    query = "UPDATE cabeceras_rma SET numEntradas = (numEntradas - 1) " +
                                        "WHERE rma = '" + rma + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();
                                }
                                else
                                {
                                    //Restamos 1 a las entradas superiores
                                    query = "UPDATE entradas SET numEntrada = (numEntrada - 1) WHERE rma = '" + rma + "' AND numEntrada = '" + mySqlDataReader["numEntrada"].ToString() + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();

                                    query = "UPDATE linea_test_productos SET numEntrada = (numEntrada - 1) WHERE rma = '" + rma + "' AND numEntrada = '" + mySqlDataReader["numEntrada"].ToString() + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();
                                }
                            }
                        }
                        mySqlDataReader.Close();
                    }

                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                        "('" + idUsuario + "', 'Eliminada completamente la entrada Nº: " + numEntrada + " del RMA: " + rma + "', " +
                        "'" + DateTime.Now + "', 'Oficina')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
            }

        finAnular:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Has seleccionado más de una línea, solo puedes anular una entrada al mismo tiempo.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 2:
                    MessageBox.Show("No has seleccionado ningún RMA.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 3:
                    MessageBox.Show("No puedes anular una entrada que se encuentra abonada.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 4:
                    MessageBox.Show("La entrada seleccionada tiene líneas asociadas. No puede eliminarse.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 5:
                    MessageBox.Show("El RMA seleccionado solo tiene una entrada, la que estás tratando de eliminar.\n\nSi quieres eliminar un RMA completamente usa el otro botón rojo.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
        }

        public void eliminarRMA(DataGridView dgvConsultarRMA, int idUsuario)
        {
            int error = 0;

            if (dgvConsultarRMA.SelectedRows.Count > 1)
            {
                error = 1; goto finAnular;
            }
            else if (dgvConsultarRMA.SelectedRows.Count == 0)
            {
                error = 2; goto finAnular;
            }
            else if (dgvConsultarRMA.SelectedRows[0].Cells["consultar_estado"].Value.ToString() == "Abonado")
            {
                error = 3; goto finAnular;
            }
               
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String rma = dgvConsultarRMA.SelectedRows[0].Cells["consultar_rma"].Value.ToString();

            String query = "SELECT idTest_linea FROM linea_test_productos WHERE rma = '" + rma + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Close();
                error = 4; goto finAnular;
            }
            else
            {
                mySqlDataReader.Close();

                DialogResult confirm = MessageBox.Show("¿Estás seguro que deseas anular este RMA?\n\nIMPORTANTE: Este desaparecerá para siempre y no se podrá revertir el proceso.",
                            "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if (confirm == DialogResult.Yes)
                {
                    query = "DELETE FROM cabeceras_rma WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "DELETE FROM lineas_rma WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "DELETE FROM linea_camion WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "DELETE FROM pallet_lote WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "DELETE FROM entradas WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                        "('" + idUsuario + "', 'Eliminado completamente el RMA: " + rma + "', " +
                        "'" + DateTime.Now + "', 'Oficina')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    MessageBox.Show("RMA eliminado correctamente.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    dgvConsultarRMA.Rows.RemoveAt(dgvConsultarRMA.SelectedRows[0].Index);
                }
            }
            

        finAnular:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Has seleccionado más de una línea, solo puedes eliminar un RMA al mismo tiempo.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 2:
                    MessageBox.Show("No has seleccionado ningún RMA.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 3:
                    MessageBox.Show("No puedes anular un RMA que se encuentra abonado.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 4:
                    MessageBox.Show("La entrada seleccionada tiene líneas asociadas. No puede eliminarse.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void reabrirPallet(DataGridView dgvConsultarPallet, int idUsuario)
        {
            try
            {
                int error = 0;

                if (dgvConsultarPallet.SelectedRows.Count == 0)
                {
                    error = 1; goto finReabrirPallet;
                }
                else if (dgvConsultarPallet.SelectedRows.Count > 1)
                {
                    error = 2; goto finReabrirPallet;
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "UPDATE pallets SET cerrado = 0 " +
                    "WHERE idPallet = '" + dgvConsultarPallet.SelectedRows[0].Cells["id_consultarPallet"].Value.ToString() + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUsuario + "', 'Reabierto el pallet con id: " + dgvConsultarPallet.SelectedRows[0].Cells["id_consultarPallet"].Value.ToString() + " " +
                    "y nombre: " + dgvConsultarPallet.SelectedRows[0].Cells["nombre_consultarPallet"].Value.ToString() + "', '" + DateTime.Now + "', 'Test')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                dgvConsultarPallet.SelectedRows[0].Cells["cerrado_consultarPallet"].Value = "No";

                MessageBox.Show("Pallet reabierto correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            finReabrirPallet:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("No se ha seleccionado ningún pallet para reabrir.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                    case 2:
                        MessageBox.Show("No se puede reabrir más de un pallet al mismo tiempo, por favor, seleccione solo uno.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha oucrrido un error inesperado al intentar reabrir el pallet. Por favor, contacte con FTP Computers." +
                    "\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void actualizaDatosRMAs(DataGridView dgvConsultarLote)
        {
            try
            {
                int error = 0;
                String query = "", numAlbaran = "", observaciones = "", campoRMA = "", campoNumAlbaran = "", campoFechaAbono = "", campoObservaciones = "", queryMoPed = "";

                if (dgvConsultarLote.SelectedRows.Count == 0)
                {
                    error = 1; goto finActualizarRMAs;
                }

                if(dgvConsultarLote.Name == "dgvConsultarLote")
                {
                    campoRMA = "consultar_rma";
                    campoNumAlbaran = "consultar_numAlbaran";
                    campoFechaAbono = "consultar_fechaAbono";
                    campoObservaciones = "consultar_observaciones";
                }
                else
                {
                    campoRMA = "rma_consultarVentaOnlineGeneral";
                    campoNumAlbaran = "numAlbaran_consultarVentaOnlineGeneral";
                    campoFechaAbono = "fechaAbono_consultarVentaOnlineGeneral";
                    campoObservaciones = "observaciones_consultarVentaOnlineGeneral";
                }

                /* Se comenta porque no quieren que les salga el aviso
                DialogResult confirm = MessageBox.Show("¿Estás seguro que deseas guardar la información introducido en los RMA's seleccionados?\n\n" +
                    "IMPORTANTE: Si se detecta un número de albarán se marcará como abonado el RMA.",
                                "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if(confirm != DialogResult.Yes)
                {
                    error = -1; goto finActualizarRMAs;
                }
                */

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                foreach (DataGridViewRow row in dgvConsultarLote.SelectedRows)
                {
                    numAlbaran = "";
                    observaciones = "";

                    try
                    {
                        numAlbaran = row.Cells[campoNumAlbaran].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    try
                    {
                        observaciones = row.Cells[campoObservaciones].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    try
                    {
                        if (dgvConsultarLote.Name == "dgvConsultarLote")
                        {
                            queryMoPed = ", moPed = '" + row.Cells["consultar_moPed"].Value.ToString() + "' ";
                        }
                        else
                        {
                            queryMoPed = " ";
                        }
                    }
                    catch (NullReferenceException) { }

                    if (numAlbaran != "")
                    {
                        try
                        {
                            String[] fecha = row.Cells[campoFechaAbono].Value.ToString().Split('/');
                            String fechaAbono = fecha[2] + "-" + fecha[1] + "-" + fecha[0];

                            if (row.Cells["consultar_numEntrada"].Value.ToString() == "1")
                            {
                                query = "UPDATE cabeceras_rma SET numAlbaran = '" + numAlbaran + "', " +
                                        "observaciones = '" + observaciones + "', estado = 'Abonado', fechaAbono = '" + fechaAbono + "'" + queryMoPed +
                                        "WHERE rma = '" + row.Cells[campoRMA].Value.ToString() + "'";
                            }
                            else
                            {
                                query = "UPDATE cabeceras_rma SET estado = 'Abonado' WHERE rma = '" + row.Cells[campoRMA].Value.ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "UPDATE entradas SET numAbono = '" + numAlbaran + "', " +
                                    "observacionesAbono = '" + observaciones + "', fechaAbono = '" + fechaAbono + "' " +
                                    "WHERE rma = '" + row.Cells[campoRMA].Value.ToString() + "' AND numEntrada = '" + row.Cells["consultar_numEntrada"].Value.ToString() + "'";
                            }
                            
                        }
                        catch (Exception)
                        {
                            if (row.Cells["consultar_numEntrada"].Value.ToString() == "1")
                            {
                                query = "UPDATE cabeceras_rma SET numAlbaran = '" + numAlbaran + "', " +
                                    "observaciones = '" + observaciones + "', estado = 'Abonado', fechaAbono = '" + DateTime.Today.ToString("yyyy-MM-dd") + "'" + queryMoPed +
                                    "WHERE rma = '" + row.Cells[campoRMA].Value.ToString() + "'";
                            }
                            else
                            {
                                query = "UPDATE cabeceras_rma SET estado = 'Abonado' WHERE rma = '" + row.Cells[campoRMA].Value.ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "UPDATE entradas SET numAbono = '" + numAlbaran + "', " +
                                    "observacionesAbono = '" + observaciones + "', fechaAbono = '" + DateTime.Today.ToString("yyyy-MM-dd") + "' " +
                                    "WHERE rma = '" + row.Cells[campoRMA].Value.ToString() + "' AND numEntrada = '" + row.Cells["consultar_numEntrada"].Value.ToString() + "'";
                            }

                            row.Cells[campoFechaAbono].Value = DateTime.Today.ToString("dd/MM/yyyy");
                            /*
                            confirm = MessageBox.Show("Se ha introducido un número de albarán pero no se ha introducido la fecha de abono. \n\n" +
                            "¿Quieres que se coja por defecto la fecha de hoy para el RMA: " + row.Cells["consultar_rma"].Value.ToString() + "?",
                                "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                            if(confirm == DialogResult.Yes)
                            {
                                query = "UPDATE cabeceras_rma SET numAlbaran = '" + numAlbaran + "', " +
                                    "observaciones = '" + observaciones + "', estado = 'Abonado', fechaAbono = '" + DateTime.Today.ToString("yyyy-MM-dd") + "' " +
                                    "WHERE rma = '" + row.Cells["consultar_rma"].Value.ToString() + "'";

                                row.Cells["consultar_fechaAbono"].Value = DateTime.Today.ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                MessageBox.Show("Se ha procedido a no guardar ninguna información del RMA: " + row.Cells["consultar_rma"].Value.ToString(),
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            }
                            */
                        }
                    }
                    else
                    {
                        if (row.Cells["consultar_numEntrada"].Value.ToString() == "1")
                        {
                            query = "UPDATE cabeceras_rma SET numAlbaran = '', fechaAbono = '0000-00-00', observaciones = '" + observaciones + "'" + queryMoPed + "WHERE rma = '" + row.Cells[campoRMA].Value.ToString() + "'";
                        }
                        else
                        {
                            query = "UPDATE entradas SET numAbono = '', fechaAbono = '0000-00-00', observacionesAbono = '" + observaciones + "' " +
                                "WHERE rma = '" + row.Cells[campoRMA].Value.ToString() + "' AND numEntrada = '" + row.Cells["consultar_numEntrada"].Value.ToString() + "'";
                        }
                        row.Cells[campoFechaAbono].Value = "";
                    }

                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    if (numAlbaran != "")
                    {
                        query = "UPDATE pallet_lote SET Test = '2' WHERE rma = '" + row.Cells[campoRMA].Value.ToString() + "'";
                    }
                   
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }

                MessageBox.Show("Información actualizada correctamente",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            finActualizarRMAs:
                switch (error)
                {
                    case 1:
                        MessageBox.Show("No se ha seleccionado ninguna línea para actualizar",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al guardar los datos introducidos en los RMA's seleccionados. Por favor, contacte con FTP Computers.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }

        }

        public void cargaPallets(String whereQuery, String innerQuery, DataGridView dgvConsultarPallet)
        {
            try
            {
                String idPallet = "", nombrePallet = "", nombrePalletAntiguo = "", localizacion = "", tipoPallet = "", textoCerrado = "", fechaCerrado = "", fechaAbierto = "", idCamionSalida = "", agenciaRecogida = "", fechaSalida = "";
                String cerrado = "";

                dgvConsultarPallet.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                //Le añadimos la variable innerQuery que tendrá el enlace con la tabla linea_test_producto en caso de que filtre por referencia
                String query = "SELECT pallets.idPallet, nombrePallet, nombrePalletAntiguo, localizacion, tipoPallet, cerrado, fechaCerrado, fechaAbierto, idCamionSalida, agenciaRecogida, fechaSalida " +
                    "FROM pallets " + innerQuery +
                    "WHERE  1 " + whereQuery +
                    " LIMIT 200";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {
                        idPallet = mySqlDataReader["idPallet"].ToString();
                        nombrePallet = mySqlDataReader["nombrePallet"].ToString();
                        nombrePalletAntiguo = mySqlDataReader["nombrePalletAntiguo"].ToString();
                        localizacion = mySqlDataReader["localizacion"].ToString();
                        tipoPallet = mySqlDataReader["tipoPallet"].ToString();
                        cerrado = mySqlDataReader["cerrado"].ToString();
                        fechaAbierto = ""; fechaCerrado = "";
                        idCamionSalida = mySqlDataReader["idCamionSalida"].ToString();
                        agenciaRecogida = mySqlDataReader["agenciaRecogida"].ToString();

                        try
                        {
                            fechaSalida = mySqlDataReader["fechaSalida"].ToString().Substring(0, 10);
                        }
                        catch (Exception) { }
                        

                        try
                        {
                            fechaAbierto = mySqlDataReader["fechaAbierto"].ToString().Substring(0, 10);
                            fechaCerrado = mySqlDataReader["fechaCerrado"].ToString().Substring(0, 10);
                        }
                        catch (Exception) { }

                        if (cerrado == "False")
                        {
                            textoCerrado = "No";
                        }
                        else
                        {
                            textoCerrado = "Sí";
                        }

                        //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                        index = dgvConsultarPallet.Rows.Add();

                        dgvConsultarPallet.Rows[index].Cells["id_consultarPallet"].Value = idPallet;
                        dgvConsultarPallet.Rows[index].Cells["nombre_consultarPallet"].Value = nombrePallet;
                        dgvConsultarPallet.Rows[index].Cells["nombreAntiguo_consultarPallet"].Value = nombrePalletAntiguo;
                        dgvConsultarPallet.Rows[index].Cells["localizacion_consultarPallet"].Value = localizacion;
                        dgvConsultarPallet.Rows[index].Cells["tipoPallet_consultarPallet"].Value = tipoPallet;
                        dgvConsultarPallet.Rows[index].Cells["cerrado_consultarPallet"].Value = textoCerrado;
                        dgvConsultarPallet.Rows[index].Cells["fechaCierre_consultarPallet"].Value = fechaCerrado;
                        dgvConsultarPallet.Rows[index].Cells["fechaApertura_consultarPallet"].Value = fechaAbierto;
                        dgvConsultarPallet.Rows[index].Cells["camionSalida_consultarPallet"].Value = agenciaRecogida;
                        dgvConsultarPallet.Rows[index].Cells["fechaSalida_consultarPallet"].Value = fechaSalida;

                        if(idCamionSalida != "0")
                        {
                            query = "SELECT nombreCamion, fechaSalida FROM cabecera_camion WHERE idCamion = '" + idCamionSalida + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Read();

                                dgvConsultarPallet.Rows[index].Cells["camionSalida_consultarPallet"].Value = mySqlDataReader2["nombreCamion"].ToString();

                                try
                                {
                                    dgvConsultarPallet.Rows[index].Cells["fechaSalida_consultarPallet"].Value = mySqlDataReader2["fechaSalida"].ToString().Substring(0, 10);
                                }
                                catch (Exception)
                                {
                                    dgvConsultarPallet.Rows[index].Cells["fechaSalida_consultarPallet"].Value = "";
                                }
                                
                            }
                            mySqlDataReader2.Close();
                        }
                    }
                }

                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al consultar los datos. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                mySqlDataReader.Close();
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }

        }

        public void cargaCamiones(String whereQUery, DataGridView dgvConsultarCamion, String innerQuery)
        {
            try
            {
                dgvConsultarCamion.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT cabecera_camion.idCamion, cabecera_camion.NCamion, cabecera_camion.fechaEntrega, transporte.nombreEmpresa, cabecera_camion.bultosTotales, cabecera_camion.tipoCamion, cabecera_camion.tipoEnvio, cabecera_camion.nombreCamion " +
                    "FROM cabecera_camion " +
                    "INNER JOIN transporte ON cabecera_camion.idTransporte = transporte.idTransporte " + innerQuery +
                    "WHERE 1" + whereQUery;
                MySqlCommand mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {
                        int idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                        int nCamion = int.Parse(mySqlDataReader["NCamion"].ToString());
                        String fechaEntrega = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                        String nombreEmpresa = mySqlDataReader["nombreEmpresa"].ToString();
                        int bultosTotales = int.Parse(mySqlDataReader["bultosTotales"].ToString());
                        String tipoCamion = mySqlDataReader["tipoCamion"].ToString();
                        String tipoEnvio = mySqlDataReader["tipoEnvio"].ToString();
                        String nombreCamion = mySqlDataReader["nombreCamion"].ToString();

                        //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                        index = dgvConsultarCamion.Rows.Add();

                        dgvConsultarCamion.Rows[index].Cells["idCamion_consultarCamion"].Value = idCamion;
                        dgvConsultarCamion.Rows[index].Cells["nCamion_consultarCamion"].Value = nCamion;
                        dgvConsultarCamion.Rows[index].Cells["fechaEntrega_consultarCamion"].Value = fechaEntrega;
                        dgvConsultarCamion.Rows[index].Cells["transporte_consultarCamion"].Value = nombreEmpresa;
                        dgvConsultarCamion.Rows[index].Cells["bultosTotales_consultarCamion"].Value = bultosTotales;
                        dgvConsultarCamion.Rows[index].Cells["tipoCamion_consultarCamion"].Value = tipoCamion;
                        dgvConsultarCamion.Rows[index].Cells["tipoEnvio_consultarCamion"].Value = tipoEnvio;
                        dgvConsultarCamion.Rows[index].Cells["nombreCamion_consultarCamion"].Value = nombreCamion;
                    }
                }
                mySqlDataReader.Close();

                foreach (DataGridViewRow row in dgvConsultarCamion.Rows)
                {
                    if (row.Cells["tipoCamion_consultarCamion"].Value.ToString() == "Salida")
                    {
                        query = "SELECT COUNT(*) AS totalPallets FROM pallets WHERE idCamionSalida = '" + row.Cells["idCamion_consultarCamion"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            row.Cells["bultosTotales_consultarCamion"].Value = mySqlDataReader["totalPallets"].ToString();
                        }

                        mySqlDataReader.Close();
                    }
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al consultar los datos. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                mySqlDataReader.Close();
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void inicializaEmpresas(ComboBox cmbEmpresaTransporte_consultarCamion)
        {
            try
            {
                cmbEmpresaTransporte_consultarCamion.Items.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT idTransporte, nombreEmpresa FROM transporte";
                MySqlCommand mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        cmbEmpresaTransporte_consultarCamion.Items.Add(mySqlDataReader["idTransporte"].ToString() + ". " + mySqlDataReader["nombreEmpresa"].ToString());
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar los datos iniciales de consultar camión. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void cambiarNombreCamionSalida(DataGridView dgvConsultarCamion, int idUsuario)
        {
            int error = 0;

            if(dgvConsultarCamion.SelectedRows.Count > 1)
            {
                error = 1; goto finCambiarNombreCamion;
            }

            if(dgvConsultarCamion.SelectedRows.Count == 0)
            {
                error = 2; goto finCambiarNombreCamion;
            }

            if (dgvConsultarCamion.SelectedRows[0].Cells["tipoCamion_consultarCamion"].Value.ToString() != "Salida")
            {
                error = 3; goto finCambiarNombreCamion;
            }

            InsertLineaTest insertLineaTest = new InsertLineaTest(dgvConsultarCamion, idUsuario);
            insertLineaTest.ShowDialog();

        finCambiarNombreCamion:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Has seleccionado más de un camión al mismo tiempo.\n\nPor favor, seleccione solo un camión.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 2:
                    MessageBox.Show("No has seleccionado ningún camión al cual cambiarle el nombre.\n\nPor favor, seleccione un camión.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 3:
                    MessageBox.Show("El camión seleccionado no es un camión de salida.\n\nPor favor, seleccione un camión de salida.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
            }
        }

        public void rellenarHistorico(String whereQuery, DataGridView dgvHistorico_consultar, ComboBox cmbUsuarios_historico, CheckBox cbFecha_consultar, DateTimePicker dtpFecha_historico, ComboBox cmbId_historico)
        {
            try
            {
                dgvHistorico_consultar.Rows.Clear();
                cmbUsuarios_historico.Items.Clear();
                cmbId_historico.Items.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT idUser, username, movimiento, fecha " +
                    "FROM historico_movimientos " +
                    "INNER JOIN `usuarios` " +
                    "ON historico_movimientos.idUsuario = usuarios.idUser " +
                    "WHERE  1 " + whereQuery +
                    " GROUP BY idMovimiento DESC LIMIT 500";
                MySqlCommand mySqlCommand = new MySqlCommand(query, mySqlConection);
                MySqlDataReader mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {
                        String nombreUsuario = mySqlDataReader["idUser"].ToString() + ". " + mySqlDataReader["username"].ToString();
                        String movimiento = mySqlDataReader["movimiento"].ToString();
                        String fecha = mySqlDataReader["fecha"].ToString();

                        //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                        index = dgvHistorico_consultar.Rows.Add();

                        dgvHistorico_consultar.Rows[index].Cells["consultar_usuario"].Value = nombreUsuario;
                        dgvHistorico_consultar.Rows[index].Cells["consultar_movimiento"].Value = movimiento;
                        dgvHistorico_consultar.Rows[index].Cells["consultar_fecha"].Value = fecha;
                    }
                }

                mySqlDataReader.Close();

                //Hace disabled o enabled el date time picker dependiendo de checkbox.
                if (cbFecha_consultar.Checked == true)
                {
                    dtpFecha_historico.Enabled = true;
                }
                else
                {
                    dtpFecha_historico.Enabled = false;
                }

                query = "SELECT username, idUser FROM usuarios";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        cmbUsuarios_historico.Items.Add(mySqlDataReader["username"].ToString());
                        cmbId_historico.Items.Add(mySqlDataReader["idUser"].ToString());
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al consultar los datos. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void mostrarInfoPallet(DataGridView dgv_consultarPallet, DataGridViewCellEventArgs e, String codigoArticulo, int idUsuario)
        {
            Utiles utiles = new Utiles();
            ArrayList arrNumPedidos = new ArrayList();

            if (dgv_consultarPallet.Rows[e.RowIndex].Cells["tipoPallet_consultarPallet"].Value.ToString() == "Pre test")
            {
                String idPallet = dgv_consultarPallet.Rows[e.RowIndex].Cells["id_consultarPallet"].Value.ToString();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                String query = "SELECT rma FROM pallet_lote WHERE idPallet = '" + idPallet + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        query = "SELECT numPedido FROM cabeceras_rma WHERE rma = '" + mySqlDataReader["rma"].ToString() + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();
                        mySqlDataReader2.Read();
                        arrNumPedidos.Add(mySqlDataReader2["numPedido"].ToString());
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();
                utiles.visualizar_lineasConsultarPallet(dgv_consultarPallet, e, arrNumPedidos);
            }
            else
            {
                utiles.visualizar_lineasPallet(dgv_consultarPallet, e, 2, codigoArticulo, idUsuario);
            }
        }

        public void cargarInfo_consultarTest(ComboBox cmbRma, TextBox tbCamion, TextBox tbNombre, ComboBox cmbDiaTest, ComboBox cmbManipulador, TextBox tbMoPed, DataGridView dgvConsultarTest, TextBox tbNDevolucion_consultarTest, ComboBox cmbFechaEntrada_consultarTest, TextBox tbObservaciones_consultarTest, TextBox tbObservacionesTest_consultarTest, ComboBox cmbNumAlbaran_consultarTest, DateTimePicker dtpFechaAbono_consultarTest, Panel pnlAgora_consultarTest, int agrupar, int filtrar)
        {
            dgvConsultarTest.Rows.Clear();

            String cmmfAux = "", query = "";

            int error = 0, numEntradas = 0;
            String rmaBuscado = "", whereQuery = "";

            String nDevolucion = tbNDevolucion_consultarTest.Text;

            if (cmbRma.Text == "")
            {
                if (nDevolucion != "")
                {
                    rmaBuscado = sacaRMAPorNDevolucion(nDevolucion);
                    cmbRma.Text = rmaBuscado;
                }
            }
            else
            {
                rmaBuscado = cmbRma.Text;
            }

            if (rmaBuscado == "")
            {
                error = 1; goto finConsultarTest;
            }
            else
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if(filtrar == 0)
                {
                    tbCamion.Text = "";
                    tbNombre.Text = "";
                    tbMoPed.Text = "";
                    cmbDiaTest.Items.Clear();
                    cmbNumAlbaran_consultarTest.Items.Clear();
                    cmbNumAlbaran_consultarTest.Text = "";
                    cmbFechaEntrada_consultarTest.Items.Clear();

                    query = "SELECT clientes.nombre, cabeceras_rma.moPed, cabeceras_rma.nDevolucion, cabeceras_rma.fechaEntrega, cabeceras_rma.observacionesTest, " +
                        "cabeceras_rma.observaciones, cabeceras_rma.numAlbaran, cabeceras_rma.fechaAbono, cabeceras_rma.agora, cabeceras_rma.numEntradas " +
                        "FROM cabeceras_rma " +
                        "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                        "WHERE cabeceras_rma.rma = '" + rmaBuscado + "'";

                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    //Lo ponemos de nuevo normal por si acaso
                    tbCamion.BackColor = SystemColors.Control;

                    tbCamion.Cursor = Cursors.IBeam;

                    dgvConsultarTest.Columns["numEntrada_consultarTest"].Visible = false;

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        cmbFechaEntrada_consultarTest.Items.Add("Todas");

                        tbNombre.Text = mySqlDataReader["nombre"].ToString();
                        tbMoPed.Text = mySqlDataReader["moPed"].ToString();
                        tbNDevolucion_consultarTest.Text = mySqlDataReader["nDevolucion"].ToString();
                        cmbFechaEntrada_consultarTest.Items.Add(mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10) + " - 1");
                        tbObservaciones_consultarTest.Text = mySqlDataReader["observaciones"].ToString();
                        tbObservacionesTest_consultarTest.Text = mySqlDataReader["observacionesTest"].ToString();

                        if(mySqlDataReader["numAlbaran"].ToString() != "")
                        {
                            cmbNumAlbaran_consultarTest.Items.Add(mySqlDataReader["numAlbaran"].ToString());
                            cmbNumAlbaran_consultarTest.SelectedIndex = 0;
                        }
                        
                        numEntradas = int.Parse(mySqlDataReader["numEntradas"].ToString());

                        if (numEntradas > 1)
                        {
                            tbCamion.BackColor = Color.FromArgb(249, 231, 159);
                            tbCamion.Cursor = Cursors.Help;

                            dgvConsultarTest.Columns["numEntrada_consultarTest"].Visible = true;
                            cmbFechaEntrada_consultarTest.Enabled = true;
                            cmbFechaEntrada_consultarTest.SelectedIndex = 0;
                        }
                        else
                        {
                            cmbFechaEntrada_consultarTest.Items.RemoveAt(0);
                            dgvConsultarTest.Columns["numEntrada_consultarTest"].Visible = false;

                            try
                            {
                                cmbNumAlbaran_consultarTest.SelectedIndex = 0;
                            }
                            catch (ArgumentOutOfRangeException) { }

                            try
                            {
                                cmbFechaEntrada_consultarTest.SelectedIndex = 0;
                            }
                            catch (ArgumentOutOfRangeException) { }
                            
                            cmbFechaEntrada_consultarTest.Enabled = false;
                        }

                        try
                        {
                            dtpFechaAbono_consultarTest.Text = mySqlDataReader["fechaAbono"].ToString();
                        }
                        catch (MySql.Data.Types.MySqlConversionException)
                        {
                            dtpFechaAbono_consultarTest.Text = DateTime.Today.ToString("dd/MM/yyyy");
                        }

                        if (mySqlDataReader["agora"].ToString() == "1")
                        {
                            pnlAgora_consultarTest.BackColor = Color.LightGreen;
                        }
                        else
                        {
                            pnlAgora_consultarTest.BackColor = Color.LightCoral;
                        }
                    }
                    else
                    {
                        tbNombre.Text = "";
                        tbMoPed.Text = "";
                        tbNDevolucion_consultarTest.Text = "";
                        cmbFechaEntrada_consultarTest.Items.Clear();
                        tbObservaciones_consultarTest.Text = "";
                        tbObservacionesTest_consultarTest.Text = "";
                        cmbNumAlbaran_consultarTest.Items.Clear();
                        dtpFechaAbono_consultarTest.Text = "";
                    }
                    mySqlDataReader.Close();

                    //Sacamos por separado el número del camión por si viene por agencia, que no cargaba la cabecera
                    //debido a que por el INNER JOIN no sacaba ningún registro.
                    query = "SELECT cabecera_camion.NCamion, transporte.nombreEmpresa " +
                             "FROM cabecera_camion " +
                             "INNER JOIN transporte ON transporte.idTransporte = cabecera_camion.idTransporte " +
                             "INNER JOIN linea_Camion ON cabecera_camion.idCamion = linea_camion.idCamion " +
                             "WHERE linea_camion.rma = '" + rmaBuscado + "' AND (linea_camion.numEntrada = 0 OR linea_camion.numEntrada = 1)";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        tbCamion.Text = mySqlDataReader["NCamion"].ToString() + ". " + mySqlDataReader["nombreEmpresa"].ToString();
                    }
                    else
                    {
                        tbCamion.Text = "Agencia";
                    }
                    mySqlDataReader.Close();

                    cmbManipulador.Items.Clear();

                    query = "SELECT usuarios.username " +
                        "FROM linea_test_productos " +
                        "INNER JOIN usuarios ON linea_test_productos.idUser = usuarios.idUser " +
                        "WHERE linea_test_productos.rma = '" + rmaBuscado + "' GROUP BY linea_test_productos.idUser";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            cmbManipulador.Items.Add(mySqlDataReader["username"].ToString());
                        }

                        if (cmbManipulador.Items.Count > 1)
                        {
                            cmbManipulador.Items.Insert(0, "Todos");
                        }
                    }
                    mySqlDataReader.Close();

                    try
                    {
                        cmbManipulador.SelectedIndex = 0;

                        if(cmbManipulador.Items.Count < 2)
                        {
                            cmbManipulador.Enabled = false;
                        }
                        else
                        {
                            cmbManipulador.Enabled = true;
                        }
                    }
                    catch (Exception) { }
                    

                    query = "SELECT linea_test_productos.diaTest " +
                        "FROM linea_test_productos " +
                        "INNER JOIN usuarios ON linea_test_productos.idUser = usuarios.idUser " +
                        "WHERE linea_test_productos.rma = '" + rmaBuscado + "' GROUP BY linea_test_productos.diaTest";

                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            if (mySqlDataReader["diaTest"].ToString() != "")
                            {
                                cmbDiaTest.Items.Add(mySqlDataReader["diaTest"].ToString());
                            }
                        }
                    }
                    mySqlDataReader.Close();

                    if (cmbDiaTest.Items.Count == 1)
                    {
                        cmbDiaTest.Enabled = false;
                    }
                    else
                    {
                        cmbDiaTest.Enabled = true;
                        cmbDiaTest.Items.Insert(0, "Todos");
                    }

                    try
                    {
                        cmbDiaTest.SelectedIndex = 0;
                    }
                    catch (ArgumentOutOfRangeException) { }
                }

                //Si tiene más de un número de entrada buscaremos la última entrada para mostrarla de primeras
                if (numEntradas > 1)
                {
                    query = "SELECT fecha, numCamion, numAbono, numEntrada FROM entradas WHERE rma = '" + rmaBuscado + "' ORDER BY numEntrada ASC";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        cmbFechaEntrada_consultarTest.SelectedIndex = 0;

                        while (mySqlDataReader.Read())
                        {
                            if(mySqlDataReader["numAbono"].ToString() != "")
                            {
                                cmbNumAlbaran_consultarTest.Items.Add(mySqlDataReader["numAbono"].ToString());
                            }

                            try
                            {
                                cmbFechaEntrada_consultarTest.Items.Add(mySqlDataReader["fecha"].ToString().Substring(0, 10) + " - " + mySqlDataReader["numEntrada"].ToString());
                            }
                            catch (MySql.Data.Types.MySqlConversionException) { }
                        }

                        tbCamion.Text = mySqlDataReader["numCamion"].ToString();
                    }
                    mySqlDataReader.Close();
                }

                if(filtrar == 1)
                {
                    if (cmbDiaTest.Text != "Todos")
                    {
                        whereQuery += "AND linea_test_productos.diaTest = '" + cmbDiaTest.Text + "' ";
                    }
                    
                    if (cmbManipulador.Text != "Todos")
                    {
                        whereQuery += "AND linea_test_productos.idUser = (SELECT idUser FROM usuarios WHERE username = '" + cmbManipulador.Text + "') ";
                    }

                    if(cmbFechaEntrada_consultarTest.Text != "Todas")
                    {
                        whereQuery += "AND linea_test_productos.numEntrada = '" + cmbFechaEntrada_consultarTest.Text.Split(' ')[2] + "' ";
                    }
                }

                //Query con los artículos agrupados
                if (agrupar == 1)
                {
                    query = "SELECT lineas_rma.idLineas_rma, lineas_rma.CMMF, lineas_rma.referencia, lineas_rma.noAbono, linea_test_productos.codigoIris, " +
                    "linea_test_productos.fechaCompra, linea_test_productos.fechaFabricacion, linea_test_productos.garantia, " +
                    "linea_test_productos.conclusion, familias.nombreFamilia, familias.idFamilia, linea_test_productos.observaciones, " +
                    "pallets.nombrePallet, lineas_rma.llegada, COUNT(*) as Unidades, linea_test_productos.observaciones, linea_test_productos.numEntrada  " +
                    "FROM lineas_rma " +
                    "INNER JOIN linea_test_productos ON lineas_rma.idLineas_rma = linea_test_productos.idTest_linea " +
                    "INNER JOIN familias ON linea_test_productos.idFamilia = familias.idFamilia " +
                    "INNER JOIN cabeceras_rma ON linea_test_productos.rma = cabeceras_rma.rma " +
                    "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                    "WHERE linea_test_productos.rma = '" + rmaBuscado + "' " + whereQuery +
                    "GROUP BY linea_test_productos.referenciaProductoTest, linea_test_productos.CMMF, lineas_rma.llegada " +
                    "ORDER BY linea_test_productos.idTest_linea";

                    //Se ha cambiado el último GROUP BY, de linea_test_productos.idPallet a lineas_rma.llegada 24/05/2022
                }
                //Query con agrupación para Ágora.
                else if (agrupar == 2)
                {
                    query = "SELECT lineas_rma.idLineas_rma, lineas_rma.CMMF, lineas_rma.referencia, lineas_rma.noAbono, linea_test_productos.codigoIris, " +
                            "linea_test_productos.fechaCompra, linea_test_productos.fechaFabricacion, linea_test_productos.garantia, " +
                            "linea_test_productos.conclusion, familias.nombreFamilia, familias.idFamilia, linea_test_productos.observaciones, " +
                            "pallets.nombrePallet, lineas_rma.llegada, COUNT(*) as Unidades, linea_test_productos.observaciones, linea_test_productos.numEntrada " +
                            "FROM lineas_rma " +
                            "INNER JOIN linea_test_productos ON lineas_rma.idLineas_rma = linea_test_productos.idTest_linea " +
                            "INNER JOIN familias ON linea_test_productos.idFamilia = familias.idFamilia " +
                            "INNER JOIN cabeceras_rma ON linea_test_productos.rma = cabeceras_rma.rma " +
                            "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                            "WHERE linea_test_productos.rma = '" + rmaBuscado + "' AND lineas_rma.llegada != 'Incidencia' " + whereQuery +
                            "GROUP BY linea_test_productos.referenciaProductoTest, linea_test_productos.CMMF, linea_test_productos.idPallet, linea_test_productos.codigoIris, linea_test_productos.fechaFabricacion, linea_test_productos.numEntrada " +
                            "ORDER BY linea_test_productos.idTest_linea";
                }
                //Query con los artículos desagrupados
                else
                {
                    /* Antes
                    query = "SELECT linea_test_productos.CMMF, linea_test_productos.referenciaProductoTest, linea_test_productos.codigoIris, " +
                    "linea_test_productos.fechaCompra, linea_test_productos.fechaFabricacion, linea_test_productos.garantia, " +
                    "linea_test_productos.conclusion, familias.nombreFamilia, familias.idFamilia, linea_test_productos.observaciones, " +
                    "pallets.nombrePallet, lineas_rma.llegada " +
                    "FROM linea_test_productos " +
                    "INNER JOIN familias ON linea_test_productos.idFamilia = familias.idFamilia " +
                    "INNER JOIN lineas_rma ON linea_test_productos.idTest_linea = lineas_rma.idLineas_rma " +
                    "INNER JOIN cabeceras_rma ON linea_test_productos.rma = cabeceras_rma.rma " +
                    "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                    "WHERE linea_test_productos.rma = '" + rmaBuscado + "'";*/

                    /*
                    query = "SELECT idLineas_rma, lineas_rma.CMMF, referencia, familias.nombreFamilia, familias.idFamilia, " +
                        "lineas_rma.llegada, linea_test_productos.fechaCompra, linea_test_productos.fechaFabricacion, " +
                        "linea_test_productos.garantia, linea_test_productos.codigoIris, linea_test_productos.conclusion, " +
                        "linea_test_productos.observaciones, pallets.nombrePallet " +
                        "FROM lineas_rma " +
                        "INNER JOIN ref_cmmf_fam ON lineas_rma.referencia = ref_cmmf_fam.referenciaProducto " +
                        "INNER JOIN familias ON ref_cmmf_fam.codigoFamilia = familias.idFamilia " +
                        "INNER JOIN linea_test_productos ON lineas_rma.idLineas_rma = linea_test_productos.idTest_linea " +
                        "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                        "WHERE lineas_rma.rma = '" + rmaBuscado + "' " +
                        "GROUP BY idLineas_rma";
                    */
                    query = "SELECT idLineas_rma, lineas_rma.CMMF, referencia, lineas_rma.woPortugal, lineas_rma.noAbono, lineas_rma.llegada, familias.nombreFamilia, familias.idFamilia " +
                    "FROM lineas_rma " +
                    "INNER JOIN ref_cmmf_fam ON lineas_rma.referencia = ref_cmmf_fam.referenciaProducto " +
                    "INNER JOIN familias ON ref_cmmf_fam.codigoFamilia = familias.idFamilia " +
                    "WHERE lineas_rma.rma = '" + rmaBuscado + "' GROUP BY idLineas_rma";
                }

                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    int orden = 0;
                    while (mySqlDataReader.Read())
                    {
                        String unidades = "";
                        String id = mySqlDataReader["idLineas_rma"].ToString();

                        if (agrupar != 0)
                        {
                            unidades = mySqlDataReader["Unidades"].ToString();
                        }
                        else
                        {
                            unidades = "1";
                        }

                        String cmmf = mySqlDataReader["CMMF"].ToString();
                        String referenciaProductoTest = mySqlDataReader["referencia"].ToString();
                        String familia = mySqlDataReader["idFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString();
                        String llegada = mySqlDataReader["llegada"].ToString();

                        //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                        index = dgvConsultarTest.Rows.Add();

                        if (llegada != "Insertada" && cmmf != cmmfAux)
                        {
                            orden += 10;
                            dgvConsultarTest.Rows[index].Cells["orden_consultarTest"].Value = orden;
                            cmmfAux = cmmf;
                        }

                        dgvConsultarTest.Rows[index].Cells["id_consultarTest"].Value = id;
                        dgvConsultarTest.Rows[index].Cells["cmmf_consultarTest"].Value = cmmf;
                        dgvConsultarTest.Rows[index].Cells["referencia_consultarTest"].Value = referenciaProductoTest;
                        dgvConsultarTest.Rows[index].Cells["familia_consultarTest"].Value = familia;
                        dgvConsultarTest.Rows[index].Cells["unidades_consultarTest"].Value = unidades;

                        if(agrupar == 0)
                        {
                            String woPortugal = mySqlDataReader["woPortugal"].ToString();

                            if (woPortugal != "")
                            {
                                dgvConsultarTest.Rows[index].Cells["woPortugal_consultarTest"].Value = woPortugal;
                                dgvConsultarTest.Columns["woPortugal_consultarTest"].Visible = true;
                            }
                        }

                        if (llegada == "Incidencia")
                        {
                            foreach (DataGridViewCell cell in dgvConsultarTest.Rows[index].Cells)
                            {
                                if (cell.ColumnIndex != dgvConsultarTest.Columns["numEntrada_consultarTest"].Index)
                                {
                                    cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                                    cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                                }
                            }
                        }
                        else if (llegada == "Insertada")
                        {
                            foreach (DataGridViewCell cell in dgvConsultarTest.Rows[index].Cells)
                            {
                                if (cell.ColumnIndex != dgvConsultarTest.Columns["numEntrada_consultarTest"].Index)
                                {
                                    cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                                    cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                                }
                            }
                        }

                        if(mySqlDataReader["noAbono"].ToString() != "")
                        {
                            dgvConsultarTest.Rows[index].Cells["cmmf_consultarTest"].Style.BackColor = Color.Violet;
                            dgvConsultarTest.Rows[index].Cells["cmmf_consultarTest"].Style.SelectionBackColor = Color.Violet;
                        }
                    }
                }
                mySqlDataReader.Close();

                if (agrupar == 0)
                {
                    foreach (DataGridViewColumn column in dgvConsultarTest.Columns)
                    {
                        if (column.Index != dgvConsultarTest.Columns["id_consultarTest"].Index && column.Index != dgvConsultarTest.Columns["numEntrada_consultarTest"].Index)
                        {
                            column.Visible = true;
                        }
                    }
                }
                else if (agrupar == 1)
                {
                    dgvConsultarTest.Columns["garantia_consultarTest"].Visible = false;
                    dgvConsultarTest.Columns["fechaFabrik_consultarTest"].Visible = false;
                    dgvConsultarTest.Columns["fechaCompra_consultarTest"].Visible = false;
                    dgvConsultarTest.Columns["testIris_consultarTest"].Visible = false;
                    dgvConsultarTest.Columns["palletDestino_consultarTest"].Visible = true;
                    dgvConsultarTest.Columns["conclusion_consultarTest"].Visible = false;
                }
                else if (agrupar == 2)
                {
                    dgvConsultarTest.Columns["garantia_consultarTest"].Visible = false;
                    dgvConsultarTest.Columns["fechaFabrik_consultarTest"].Visible = true;
                    dgvConsultarTest.Columns["fechaCompra_consultarTest"].Visible = false;
                    dgvConsultarTest.Columns["testIris_consultarTest"].Visible = true;
                    dgvConsultarTest.Columns["palletDestino_consultarTest"].Visible = false;
                    dgvConsultarTest.Columns["conclusion_consultarTest"].Visible = true;
                }

                List<int> filasEliminar = new List<int>();
                foreach (DataGridViewRow row in dgvConsultarTest.Rows)
                {
                    String observaciones = "";
                    String campoPallet = "idPallet";
                    String idPallet = "", idPalletPNT = "";

                    query = "SELECT idPallet, idPalletPNT FROM linea_test_productos " +
                        "WHERE idTest_linea = '" + row.Cells["id_consultarTest"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();
                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        idPallet = mySqlDataReader["idPallet"].ToString();
                        idPalletPNT = mySqlDataReader["idPalletPNT"].ToString();

                        if (mySqlDataReader["idPalletPNT"].ToString() != "0")
                        {
                            campoPallet = "idPalletPNT";
                        }
                    }
                    mySqlDataReader.Close();

                    if(cmbManipulador.Text != "Todos")
                    {
                        query = "SELECT linea_test_productos.fechaCompra, linea_test_productos.fechaFabricacion, " +
                            "linea_test_productos.garantia, linea_test_productos.codigoIris, linea_test_productos.conclusion, linea_test_productos.conclusionFinal, " +
                            "linea_test_productos.observaciones, linea_test_productos.numEntrada, linea_test_productos.agora, linea_test_productos.diaTest, pallets.nombrePallet " +
                            "FROM linea_test_productos " +
                            "INNER JOIN pallets ON linea_test_productos." + campoPallet + " = pallets.idPallet " +
                            "INNER JOIN usuarios ON linea_test_productos.idUser = usuarios.idUser " +
                            "WHERE idTest_linea = '" + row.Cells["id_consultarTest"].Value.ToString() + "' AND username = '" + cmbManipulador.Text + "'";
                    }
                    else
                    {
                        query = "SELECT linea_test_productos.fechaCompra, linea_test_productos.fechaFabricacion, " +
                            "linea_test_productos.garantia, linea_test_productos.codigoIris, linea_test_productos.conclusion, linea_test_productos.conclusionFinal, " +
                            "linea_test_productos.observaciones, linea_test_productos.numEntrada, linea_test_productos.agora, linea_test_productos.diaTest, pallets.nombrePallet " +
                            "FROM linea_test_productos " +
                            "INNER JOIN pallets ON linea_test_productos." + campoPallet + " = pallets.idPallet " +
                            "WHERE idTest_linea = '" + row.Cells["id_consultarTest"].Value.ToString() + "'";
                    }
                    
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        if(agrupar == 0 && filtrar == 1)
                        {
                            if(cmbDiaTest.Text != "Todos" && cmbDiaTest.Text != mySqlDataReader["diaTest"].ToString())
                            {
                                mySqlDataReader.Close();
                                filasEliminar.Add(row.Index);
                                goto finBucle;
                            }

                            if(cmbFechaEntrada_consultarTest.Text != "Todas" && cmbFechaEntrada_consultarTest.Text.Split(' ')[2] != mySqlDataReader["numEntrada"].ToString())
                            {
                                mySqlDataReader.Close();
                                filasEliminar.Add(row.Index);
                                goto finBucle;
                            }
                        }

                        observaciones = mySqlDataReader["observaciones"].ToString();
                        String codigoIris = mySqlDataReader["codigoIris"].ToString();
                        String fechaCompra = mySqlDataReader["fechaCompra"].ToString();
                        String fechaFabricacion = mySqlDataReader["fechaFabricacion"].ToString();
                        String garantia = mySqlDataReader["garantia"].ToString();
                        String conclusion = mySqlDataReader["conclusion"].ToString();
                        String conclusionFinal = mySqlDataReader["conclusionFinal"].ToString();
                        String nombrePallet = mySqlDataReader["nombrePallet"].ToString();
                        int numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString());
                        String agora = mySqlDataReader["agora"].ToString();

                        if (nombrePallet == "Eliminado")
                        {
                            row.Cells["palletDestino_consultarTest"].Value = nombrePallet;
                        }

                        if (agrupar == 0)
                        {
                            row.Cells["garantia_consultarTest"].Value = garantia;
                            row.Cells["palletDestino_consultarTest"].Value = nombrePallet;
                        }

                        if (agrupar == 2 && agora == "S")
                        {
                            foreach (DataGridViewCell cell in row.Cells)
                            {
                                if (cell.ColumnIndex != dgvConsultarTest.Columns["numEntrada_consultarTest"].Index && 
                                    cell.Style.BackColor != Color.Violet)
                                {
                                    cell.Style.BackColor = Color.PaleGreen;
                                    cell.Style.SelectionBackColor = Color.LightGreen;
                                }
                            }
                        }

                        if (agrupar != 1)
                        {
                            row.Cells["fechaFabrik_consultarTest"].Value = fechaFabricacion;
                            row.Cells["testIris_consultarTest"].Value = codigoIris;
                            row.Cells["fechaCompra_consultarTest"].Value = fechaCompra;
                        }

                        if(conclusionFinal != "")
                        {
                            row.Cells["conclusion_consultarTest"].Value = conclusionFinal + ", " + conclusion;
                        }
                        else
                        {
                            row.Cells["conclusion_consultarTest"].Value = conclusion;
                        }
                        
                        row.Cells["numEntrada_consultarTest"].Value = numEntrada;

                        mySqlDataReader.Close();
                    }
                    else 
                    {
                        mySqlDataReader.Close();

                        if (cmbManipulador.Text != "Todos" || cmbDiaTest.Text != "Todos")
                        {
                            filasEliminar.Add(row.Index);
                            goto finBucle;
                        }
                    }
                    
                    row.Cells["observaciones_consultarTest"].Value = observaciones;

                    if (idPallet != "0" && idPalletPNT != "0")
                    {
                        String nombrePalletQuery = "", nombrePalletPNTQuery = "";

                        query = "SELECT nombrePallet FROM pallets " +
                        "WHERE idPallet = '" + idPallet + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            nombrePalletQuery = mySqlDataReader["nombrePallet"].ToString();
                        }
                        mySqlDataReader.Close();

                        query = "SELECT nombrePallet FROM pallets " +
                        "WHERE idPallet = '" + idPalletPNT + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            nombrePalletPNTQuery = mySqlDataReader["nombrePallet"].ToString();
                        }
                        mySqlDataReader.Close();

                        row.Cells["palletDestino_consultarTest"].Value = nombrePalletPNTQuery + ", " + nombrePalletQuery;
                    }

                    finBucle:
                    observaciones = "";
                }

                for (int i = (filasEliminar.Count-1); i >= 0; i--)
                {
                    dgvConsultarTest.Rows.RemoveAt(filasEliminar[i]);
                }

                //Se recolocan las filas si se ha buscado para "Ágora", debido a que se agrupan 
                if (agrupar == 2)
                {
                    List<String> cmmfList = new List<string>();
                    String cmmfAuxiliar = "";

                    foreach (DataGridViewRow row in dgvConsultarTest.Rows)
                    {
                        if (!cmmfList.Contains(cmmfAuxiliar))
                        {
                            cmmfAuxiliar = row.Cells["cmmf_consultarTest"].Value.ToString();
                            int posicion = row.Index;

                            if (row.Index < dgvConsultarTest.RowCount - 1)
                            {
                                for (int i = (row.Index + 1); i < dgvConsultarTest.RowCount; i++)
                                {
                                    if (cmmfAuxiliar == dgvConsultarTest.Rows[i].Cells["cmmf_consultarTest"].Value.ToString())
                                    {
                                        DataGridViewRow row2 = dgvConsultarTest.Rows[i];
                                        dgvConsultarTest.Rows.RemoveAt(i);
                                        dgvConsultarTest.Rows.Insert(posicion, row2);
                                    }
                                }
                            }
                            cmmfList.Add(cmmfAuxiliar);
                        }
                    }
                }

                int posFilaEliminada = 0;
                String observacion = "";

                //Recorremos el dgv.
                for (int i = 0; i < dgvConsultarTest.Rows.Count; i++)
                {
                    //Se guarda la posición de la línea eliminada.
                    if (dgvConsultarTest.Rows[i].Cells["fechaFabrik_consultarTest"].Style.BackColor == Color.FromArgb(255, 245, 183, 177) && dgvConsultarTest.Rows[i].Cells["observaciones_consultarTest"].Value.ToString().Contains("841"))
                    {
                        posFilaEliminada = i;
                        observacion = dgvConsultarTest.Rows[i].Cells["observaciones_consultarTest"].Value.ToString();

                        for (int x = 0; x < dgvConsultarTest.Rows.Count; x++)
                        {
                            if (dgvConsultarTest.Rows[x].Cells["id_consultarTest"].Value.ToString() == observacion)
                            {
                                //dgvConsultarTest.Rows[i].Cells["observaciones_consultarTest"].Value = dgvConsultarTest.Rows[x].Cells["cmmf_consultarTest"].Value.ToString();
                                DataGridViewRow row = dgvConsultarTest.Rows[x];
                                dgvConsultarTest.Rows.RemoveAt(x);
                                dgvConsultarTest.Rows.Insert(posFilaEliminada, row);
                                break;
                            }
                        }
                    }
                }


                for (int i = 0; i < dgvConsultarTest.Rows.Count; i++)
                {
                    if (dgvConsultarTest.Rows[i].Cells["fechaFabrik_consultarTest"].Style.BackColor == Color.FromArgb(255, 245, 183, 177) && dgvConsultarTest.Rows[i].Cells["observaciones_consultarTest"].Value.ToString().Contains("841"))
                    {
                        query = "SELECT CMMF FROM lineas_rma WHERE idLineas_rma = '" + dgvConsultarTest.Rows[i].Cells["observaciones_consultarTest"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            dgvConsultarTest.Rows[i].Cells["observaciones_consultarTest"].Value = mySqlDataReader["CMMF"].ToString();
                        }

                        mySqlDataReader.Close();
                    }
                }

                if (agrupar == 1)
                {
                    //En el caso de colocar la remplazadas juntas, cuando está agrupado, hay a veces que el id de la línea no coincide con la el id de la observación,
                    //debido a que al agrupar, se puede quedar cualquier línea como la visible, así que buscaremos por CMMF.
                    foreach (DataGridViewRow row in dgvConsultarTest.Rows)
                    {
                        if (row.Cells["fechaFabrik_consultarTest"].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                        {
                            String cmmfRemplazada = row.Cells["observaciones_consultarTest"].Value.ToString();
                            int udEliminadas = int.Parse(row.Cells["unidades_consultarTest"].Value.ToString());
                            for (int i = 0; i < dgvConsultarTest.RowCount; i++)
                            {
                                //Si el cmmf de las observaciones de la eliminada coincide con el cmmf de la insertada, además las unidades eliminadas que insertadas son las mismas y la línea que vamos a recolocar
                                //es malva, por lo que es insertada, debería ser la línea que estamos buscando para recolocar.
                                if (cmmfRemplazada == dgvConsultarTest.Rows[i].Cells["cmmf_consultarTest"].Value.ToString() && udEliminadas == int.Parse(dgvConsultarTest.Rows[i].Cells["unidades_consultarTest"].Value.ToString())
                                    && dgvConsultarTest.Rows[i].Cells["fechaFabrik_consultarTest"].Style.BackColor == Color.FromArgb(255, 210, 180, 222))
                                {
                                    DataGridViewRow row2 = dgvConsultarTest.Rows[i];
                                    dgvConsultarTest.Rows.RemoveAt(i);

                                    /*
                                    foreach (DataGridViewCell cell in row2.Cells)
                                    {
                                        cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                                        cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                                    }
                                    */

                                    dgvConsultarTest.Rows.Insert((row.Index + 1), row2);
                                }
                            }
                        }
                    }
                }

                foreach (DataGridViewRow row in dgvConsultarTest.Rows)
                {
                    String cmmf = "EJEMPLOOOO";
                    try
                    {
                        cmmf = row.Cells["cmmf_consultarTest"].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    query = "SELECT estadoSAP FROM ref_cmmf_fam WHERE cmmf = '" + cmmf + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        if (mySqlDataReader["estadoSAP"].ToString() != "")
                        {
                            row.Cells["referencia_consultarTest"].Style.BackColor = Color.LightSkyBlue;
                        }
                    }
                    mySqlDataReader.Close();
                }

                query = "SELECT idTest_linea, observaciones, diaTest FROM linea_test_productos " +
                       "WHERE idTest_linea LIKE '100%' AND rma = '" + rmaBuscado + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();
                if (mySqlDataReader.HasRows)
                {
                    int index = 0;

                    while (mySqlDataReader.Read())
                    {
                        index = dgvConsultarTest.Rows.Add();
                        dgvConsultarTest.Rows[index].Cells["id_consultarTest"].Value = mySqlDataReader["idTest_linea"].ToString();
                        dgvConsultarTest.Rows[index].Cells["cmmf_consultarTest"].Value = mySqlDataReader["observaciones"].ToString();

                        foreach (DataGridViewCell cell in dgvConsultarTest.Rows[index].Cells)
                        {
                            if (cell.ColumnIndex != dgvConsultarTest.Columns["numEntrada_consultarTest"].Index)
                            {
                                cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                                cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                            }
                        }
                    }
                }
                mySqlDataReader.Close();
            }

        finConsultarTest:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Debe de introducir el dato pertinente.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    cmbNumAlbaran_consultarTest.Items.Clear();
                    tbObservaciones_consultarTest.Text = "";
                    break;
            }

            //A veces no se cierra el Reader, lo ponemos aquí para asegurarnos que siempre se cierra
            mySqlDataReader.Close();
            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void confirmaLineaAgora(DataGridView dgvConsultarTest, DataGridViewCellEventArgs e, String rma, Panel pnlAgora_consultarTest)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "UPDATE linea_test_productos SET agora = 'S' WHERE idTest_linea = '" + dgvConsultarTest.Rows[e.RowIndex].Cells["id_consultarTest"].Value.ToString() + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            foreach (DataGridViewCell cell in dgvConsultarTest.Rows[e.RowIndex].Cells)
            {
                if (cell.ColumnIndex != dgvConsultarTest.Columns["numEntrada_consultarTest"].Index && 
                    cell.Style.BackColor != Color.Violet)
                {
                    cell.Style.BackColor = Color.PaleGreen;
                    cell.Style.SelectionBackColor = Color.LightGreen;
                }
            }

            int contAgora = 0;

            foreach (DataGridViewRow row in dgvConsultarTest.Rows)
            {
                if (row.Cells["cmmf_consultarTest"].Style.BackColor == Color.PaleGreen)
                {
                    contAgora++;
                }
            }

            if (contAgora == dgvConsultarTest.RowCount)
            {
                query = "UPDATE cabeceras_rma SET agora = '1' WHERE rma = '" + rma + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                pnlAgora_consultarTest.BackColor = Color.LightGreen;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaComboTest(ComboBox cmbRMA, String whereQuery)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT rma FROM pallet_lote INNER JOIN pallets ON pallet_lote.idPallet = pallets.idPallet WHERE tipoPallet = 'Pre test' AND Test = 1 " + whereQuery + " GROUP BY rma";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                cmbRMA.Items.Clear();

                while (mySqlDataReader.Read())
                {
                    cmbRMA.Items.Add(mySqlDataReader["rma"]);
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public String sacaRMAPorNDevolucion(String nDevolucion)
        {
            try
            {
                String rma = "";

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT rma FROM cabeceras_rma WHERE nDevolucion = '" + nDevolucion + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    rma = mySqlDataReader["rma"].ToString();
                }

                mySqlDataReader.Close();

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                return rma;
            }
            catch (Exception)
            {
                mySqlDataReader.Close();
                MessageBox.Show("Ha ocurrido un error inesperado al sacar el RMA asociado a este número de devolución.\n" +
                "Por favor, contacte con FTP Computers.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return null;
            }
        }

        public void abonaConsultarTest(TextBox tbObservaciones_consultarTest, ComboBox cmbNumAlbaran_consultarTest, ComboBox cmbRMA_consultarTest, DateTimePicker dtpFechaAbono_consultarTest, String datosEntrada, int idUsuario)
        {
            int error = 0;
            String query = "";

            if (cmbRMA_consultarTest.Text == "")
            {
                error = 1; goto finAbono;
            }
            else if (tbObservaciones_consultarTest.Text == "" && cmbNumAlbaran_consultarTest.Text == "")
            {
                error = 2; goto finAbono;
            }

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String fechaAbono = dtpFechaAbono_consultarTest.Text.Split('/')[2] + "-" + dtpFechaAbono_consultarTest.Text.Split('/')[1] + "-" + dtpFechaAbono_consultarTest.Text.Split('/')[0];

            try
            {
                if (datosEntrada.Split(' ')[2] == "1")
                {
                    query = "UPDATE cabeceras_rma SET numAlbaran = '" + cmbNumAlbaran_consultarTest.Text + "', " +
                        "observaciones = '" + tbObservaciones_consultarTest.Text + "'";


                    if (cmbNumAlbaran_consultarTest.Text != "")
                    {
                        query += ", estado = 'Abonado', fechaAbono = '" + fechaAbono + "'";

                        String query2 = "UPDATE pallet_lote SET Test = '2' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                        mySqlCommand = new MySqlCommand(query2, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        error = 3;
                    }

                    query += " WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                }
                else
                {
                    query = "UPDATE cabeceras_rma SET estado = 'Abonado' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    query = "UPDATE entradas SET numAbono = '" + cmbNumAlbaran_consultarTest.Text + "', observacionesAbono = '" + tbObservaciones_consultarTest.Text + "'";

                    if (cmbNumAlbaran_consultarTest.Text != "")
                    {
                        query += ", fechaAbono = '" + fechaAbono + "'";

                        error = 3;
                    }

                    query += " WHERE rma = '" + cmbRMA_consultarTest.Text + "' AND numEntrada = '" + datosEntrada.Split(' ')[2] + "'";
                }
            }
            catch (Exception)
            {
                error = 4; goto finAbono;
            }
           
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                "('" + idUsuario + "', 'Abonado el RMA: " + cmbRMA_consultarTest.Text + " para la entrada Nº " + datosEntrada.Split(' ')[2]  + " " +
                "con numero de abono: " + cmbNumAlbaran_consultarTest.Text + ", observaciones: " + tbObservaciones_consultarTest.Text + " " +
                "y fecha: " + fechaAbono + "', '" + DateTime.Now + "', 'Oficina')";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

        finAbono:
            switch (error)
            {
                case 0:
                    MessageBox.Show("Mercancía modificada correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;

                case 1:
                    MessageBox.Show("Es necesario especificar el RMA del cual se quiere hacer el abono.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 2:
                    MessageBox.Show("Es necesario introducir o número de albarán o observaciones para abonar la mercancía.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 3:
                    MessageBox.Show("Mercancía abonada correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
                case 4:
                    MessageBox.Show("Este RMA tiene más de una entrada.\n\nPor favor, si va a abonar selecciona una entrada.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
            mySqlDataReader.Close();
            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void quitarEstadoAbonadoTest(String rma, int idUsuario)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "UPDATE cabeceras_rma SET estado = 'En almacen' WHERE rma = '" + rma + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                "('" + idUsuario + "', 'Quitado el estado de Abonado para que test pueda volver a tratar en el RMA: " + rma +"', '" + DateTime.Now + "', 'Oficina')";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            MessageBox.Show("Se ha quitado el estado de \"Abonado\" y se ha puesto \"En almacén\" para que las chicas puedan volver a tratar el RMA.\n\n(Aviso, esto no quita el número de abono, que lo sigáis viendo no significa que no haya funcionado)",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaDatosAbono(String numAbono, TextBox tbObservaciones_consultarTest, DateTimePicker dtpFechaAbono_consultarTest)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT observaciones, fechaAbono FROM cabeceras_rma WHERE numAlbaran = '" + numAbono + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    tbObservaciones_consultarTest.Text = mySqlDataReader["observaciones"].ToString();

                    try
                    {
                        dtpFechaAbono_consultarTest.Value = DateTime.Parse(mySqlDataReader["fechaAbono"].ToString());
                    }
                    catch (Exception) { }
                    
                    mySqlDataReader.Close();
                }
                else
                {
                    mySqlDataReader.Close();

                    query = "SELECT observacionesAbono, fechaAbono FROM entradas WHERE numAbono = '" + numAbono + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        tbObservaciones_consultarTest.Text = mySqlDataReader["observacionesAbono"].ToString();

                        try
                        {
                            dtpFechaAbono_consultarTest.Value = DateTime.Parse(mySqlDataReader["fechaAbono"].ToString());
                        }
                        catch (Exception) { }
                    }
                    mySqlDataReader.Close();
                }
            }
            catch (Exception ex)
            {
                mySqlDataReader.Close();
                MessageBox.Show("Ha ocurrido un error inesperado al cargar la información del número de abono seleccionado. Por favor, contacte con FTP Computers.\n\n" +
                    "Error: " + ex,
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void introduceAgora(ComboBox cmbRMA_consultarTest, Panel pnlAgora_consultarTest)
        {
            /*
            int error = 0;

            if(pnlAgora_consultarTest.BackColor == Color.LightGreen)
            {
                error = 1; goto finIntroduceAgora;
            }

            DialogResult confirm = MessageBox.Show("¿Estás segura que deseas marcar este RMA como tratado por Ágora?",
                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if(confirm == DialogResult.Yes)
            {
                try
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    String query = "UPDATE cabeceras_rma SET agora = '1' WHERE rma = '" + cmbRMA_consultarTest.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
                catch (Exception)
                {
                    error = 2; goto finIntroduceAgora;
                }

                pnlAgora_consultarTest.BackColor = Color.LightGreen;
                error = 11;
            }
            mySqlDataReader.Close();
        finIntroduceAgora:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Este RMA ya ha sido introducido en Ágora.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("Ha ocurrido un error inesperado al intentar marcar este RMA como tratado por Ágora.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 11:
                    MessageBox.Show("RMA marcado correctamente como tratado por Ágora.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
            }
            */
        }

        //_____________________________________________________________CONSULTAR LIMPIEZA___________________________________________________________________________________________

        public void cargaComboBoxConsultarLimpieza(ComboBox cmbConclusion_consultarLimpieza, ComboBox cmbUsuario_consultarLimpieza)
        {
            try
            {
                cmbConclusion_consultarLimpieza.Items.Clear();
                cmbUsuario_consultarLimpieza.Items.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT idUser, username FROM usuarios";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        cmbUsuario_consultarLimpieza.Items.Add(mySqlDataReader["idUser"].ToString() + ". " + mySqlDataReader["username"].ToString());
                    }
                }

                mySqlDataReader.Close();

                cmbConclusion_consultarLimpieza.Items.Add("");
                cmbConclusion_consultarLimpieza.Items.Add("C");
                cmbConclusion_consultarLimpieza.Items.Add("B");
            }
            catch (Exception ex)
            {
                mySqlDataReader.Close();
                MessageBox.Show("Ha ocurrido un error inesperado al cargar los desplegables de consultar limpieza. Por favor, contacte con FTP Computers.\n\n" +
                    "Error: " + ex,
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void revisaFiltrosConsultarLimpieza(DataGridView dgvConsultarLimpieza, TextBox tbIdArticulo_consultarLimpieza, TextBox tbRMA_consultarLimpieza,
            ComboBox cmbConclusion_consultarLimpieza, ComboBox cmbUsuario_consultarLimpieza, TextBox tbNombrePallet_consultarLimpieza,
            DateTimePicker dtpFechaDesde_consultarLimpieza, DateTimePicker dtpFechaHasta_consultarLimpieza)
        {
            String whereQueryTest = "";
            String whereQueryParcel = "";

            if (tbIdArticulo_consultarLimpieza.Text != "")
            {
                whereQueryTest += " AND idTest_linea = '" + tbIdArticulo_consultarLimpieza.Text + "'";
                whereQueryParcel += " AND idProducto = '" + tbIdArticulo_consultarLimpieza.Text + "'";
            }

            if (tbRMA_consultarLimpieza.Text != "")
            {
                whereQueryTest += " AND rma = '" + tbRMA_consultarLimpieza.Text + "'";
                whereQueryParcel += " AND rma = '" + tbRMA_consultarLimpieza.Text + "'";
            }

            if (cmbConclusion_consultarLimpieza.Text != "")
            {
                whereQueryTest += " AND conclusion = '" + cmbConclusion_consultarLimpieza.Text + "'";
                whereQueryParcel += " AND destino = '" + cmbConclusion_consultarLimpieza.Text + "'";
            }

            if (cmbUsuario_consultarLimpieza.Text != "")
            {
                whereQueryTest += " AND linea_test_productos.idUserLimpieza = '" + cmbUsuario_consultarLimpieza.Text.Split('.')[0] + "'";
                whereQueryParcel += " AND mercancia_parcel.idUserLimpieza = '" + cmbUsuario_consultarLimpieza.Text.Split('.')[0] + "'";
            }

            if (tbNombrePallet_consultarLimpieza.Text != "")
            {
                whereQueryTest += " AND pallets.nombrePallet LIKE '%" + tbNombrePallet_consultarLimpieza.Text + "%'";
                whereQueryParcel += " AND pallets.nombrePallet LIKE '%" + tbNombrePallet_consultarLimpieza.Text + "%'";
            }

            if (dtpFechaDesde_consultarLimpieza.Enabled == true)
            {
                whereQueryTest += " AND (fechaLimpieza >= '" + dtpFechaDesde_consultarLimpieza.Text + "' AND fechaLimpieza <= '" + dtpFechaHasta_consultarLimpieza.Text + "')";
                whereQueryParcel += " AND (fechaLimpieza >= '" + dtpFechaDesde_consultarLimpieza.Text + "' AND fechaLimpieza <= '" + dtpFechaHasta_consultarLimpieza.Text + "')";
            }

            cargarDgvConsultarLimpieza(dgvConsultarLimpieza, whereQueryTest, whereQueryParcel);
        }

        private void cargarDgvConsultarLimpieza(DataGridView dgvConsultarLimpieza, String whereQueryTest, String whereQueryParcel)
        {
            try
            {
                dgvConsultarLimpieza.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT idTest_linea, CMMF, referenciaProductoTest, rma, nombrePallet, conclusion, usuarios.idUser, username, fechaLimpieza, observacionesLimpieza " +
                    "FROM linea_test_productos " +
                    "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                    "INNER JOIN usuarios ON linea_test_productos.idUserLimpieza = usuarios.idUser " +
                    "WHERE 1=1" + whereQueryTest;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {
                        index = dgvConsultarLimpieza.Rows.Add();

                        dgvConsultarLimpieza.Rows[index].Cells["id_consultarLimpieza"].Value = mySqlDataReader["idTest_linea"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["cmmf_consultarLimpieza"].Value = mySqlDataReader["CMMF"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["referencia_consultarLimpieza"].Value = mySqlDataReader["referenciaProductoTest"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["rma_consultarLimpieza"].Value = mySqlDataReader["rma"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["palletDestino_consultarLimpieza"].Value = mySqlDataReader["nombrePallet"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["conclusion_consultarLimpieza"].Value = mySqlDataReader["conclusion"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["usuario_consultarLimpieza"].Value = mySqlDataReader["idUser"].ToString() + ". " + mySqlDataReader["username"].ToString();

                        if (mySqlDataReader["fechaLimpieza"].ToString().Substring(0, 10) != "11/11/1111")
                        {
                            dgvConsultarLimpieza.Rows[index].Cells["fechaLimpieza_consultarLimpieza"].Value = mySqlDataReader["fechaLimpieza"].ToString().Substring(0, 10);
                        }

                        dgvConsultarLimpieza.Rows[index].Cells["observaciones_consultarLimpieza"].Value = mySqlDataReader["observacionesLimpieza"].ToString();
                    }
                }

                mySqlDataReader.Close();

                query = "SELECT idProducto, cmmf, referencia, rma, nombrePallet, destino, usuarios.idUser, username, fechaLimpieza, observacionesLimpieza " +
                    "FROM mercancia_parcel " +
                    "INNER JOIN pallets ON mercancia_parcel.idPallet = pallets.idPallet " +
                    "INNER JOIN usuarios ON mercancia_parcel.idUserLimpieza = usuarios.idUser " +
                    "WHERE 1=1" + whereQueryParcel;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {
                        index = dgvConsultarLimpieza.Rows.Add();

                        dgvConsultarLimpieza.Rows[index].Cells["id_consultarLimpieza"].Value = mySqlDataReader["idProducto"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["cmmf_consultarLimpieza"].Value = mySqlDataReader["cmmf"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["referencia_consultarLimpieza"].Value = mySqlDataReader["referencia"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["rma_consultarLimpieza"].Value = mySqlDataReader["rma"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["palletDestino_consultarLimpieza"].Value = mySqlDataReader["nombrePallet"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["conclusion_consultarLimpieza"].Value = mySqlDataReader["destino"].ToString();
                        dgvConsultarLimpieza.Rows[index].Cells["usuario_consultarLimpieza"].Value = mySqlDataReader["idUser"].ToString() + ". " + mySqlDataReader["username"].ToString();

                        if (mySqlDataReader["fechaLimpieza"].ToString().Substring(0, 10) != "1111-11-11")
                        {
                            dgvConsultarLimpieza.Rows[index].Cells["fechaLimpieza_consultarLimpieza"].Value = mySqlDataReader["fechaLimpieza"].ToString().Substring(0, 10);
                        }

                        dgvConsultarLimpieza.Rows[index].Cells["observaciones_consultarLimpieza"].Value = mySqlDataReader["observacionesLimpieza"].ToString();
                    }
                }

                mySqlDataReader.Close();
            }
            catch (Exception ex)
            {
                mySqlDataReader.Close();
                MessageBox.Show("Ha ocurrido un error inesperado al cargar la tabla de consultar limpieza. Por favor, contacte con FTP Computers.\n\nError: " + ex,
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        //--------------------------------------------------CONSULTAR NO SEB-----------------------------------------------------------------
        public void cargaMercanciaNoSeb(DataGridView dgvConsultarNoSeb, String whereQuery)
        {
            dgvConsultarNoSeb.Rows.Clear();
            String terminacion = "";

            if (dgvConsultarNoSeb.Name == "dgvNoSebAlmacen")
            {
                terminacion = "_noSebAlmacen";
            }
            else
            {
                terminacion = "_consultarNoSeb";
            }

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            String query = "SELECT idMercancia, fecha, cliente, rma, mercancia, estado, fechaNotificacionSeb, fechaResolucionSeb, resolucion, fechaInstruccionAlmacen, conclusionFinal " +
                "FROM mercancia_no_seb WHERE 1" + whereQuery;
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    int index = 0;

                    String idMercancia = mySqlDataReader["idMercancia"].ToString();
                    String fecha = "";
                    try
                    {
                        fecha = mySqlDataReader["fecha"].ToString().Substring(0, 10);
                    }
                    catch (MySql.Data.Types.MySqlConversionException) { }

                    String cliente = mySqlDataReader["cliente"].ToString();
                    String rma = mySqlDataReader["rma"].ToString();
                    String mercancia = mySqlDataReader["mercancia"].ToString();
                    String estado = mySqlDataReader["estado"].ToString();
                    String fechaNotificacionSeb = mySqlDataReader["fechaNotificacionSeb"].ToString();
                    String fechaResolucionSeb = mySqlDataReader["fechaResolucionSeb"].ToString();
                    String resolucion = mySqlDataReader["resolucion"].ToString();
                    String fechaInstruccionAlmacen = mySqlDataReader["fechaInstruccionAlmacen"].ToString();
                    String conclusionFinal = mySqlDataReader["conclusionFinal"].ToString();

                    if (estado.Contains("EN LUGAR DE"))
                    {
                        String[] idEstado = estado.Split(' ');
                        query = "SELECT CMMF, referencia FROM lineas_rma WHERE idLineas_rma = '" + idEstado[3] + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            estado = "EN LUGAR DE " + mySqlDataReader2["referencia"].ToString() + ", " + mySqlDataReader2["cmmf"].ToString();
                        }
                        else
                        {
                            estado = "EN LUGAR DE MERCANCÍA NO SEB";
                        }

                        mySqlDataReader2.Close();
                    }

                    index = dgvConsultarNoSeb.Rows.Add();

                    dgvConsultarNoSeb.Rows[index].Cells["id" + terminacion].Value = idMercancia;
                    dgvConsultarNoSeb.Rows[index].Cells["fecha" + terminacion].Value = fecha;
                    dgvConsultarNoSeb.Rows[index].Cells["cliente" + terminacion].Value = cliente;
                    dgvConsultarNoSeb.Rows[index].Cells["rma" + terminacion].Value = rma;
                    dgvConsultarNoSeb.Rows[index].Cells["mercancia" + terminacion].Value = mercancia;
                    dgvConsultarNoSeb.Rows[index].Cells["estado" + terminacion].Value = estado;
                    dgvConsultarNoSeb.Rows[index].Cells["fechaNotificacionSeb" + terminacion].Value = fechaNotificacionSeb;
                    dgvConsultarNoSeb.Rows[index].Cells["fechaResolucionSeb" + terminacion].Value = fechaResolucionSeb;
                    dgvConsultarNoSeb.Rows[index].Cells["resolucion" + terminacion].Value = resolucion;
                    dgvConsultarNoSeb.Rows[index].Cells["fechaInstruccionAlmacen" + terminacion].Value = fechaInstruccionAlmacen;

                    if (conclusionFinal != "")
                    {
                        foreach (DataGridViewCell cell in dgvConsultarNoSeb.Rows[index].Cells)
                        {
                            cell.Style.BackColor = Color.LightGray;
                            cell.Style.SelectionBackColor = Color.Silver;
                        }
                    }
                }
            }
            mySqlDataReader.Close();
            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
        }

        public void editarNoSeb(DataGridView dgvConsultarNoSeb)
        {
            int error = 0;
            String query = "";

            if (dgvConsultarNoSeb.SelectedRows.Count == 0)
            {
                error = 1; goto finEditarNoSeb;
            }

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                foreach (DataGridViewRow row in dgvConsultarNoSeb.SelectedRows)
                {
                    query = "UPDATE mercancia_no_seb SET fechaNotificacionSeb = '" + row.Cells["fechaNotificacionSeb_consultarNoSeb"].Value.ToString() + "', " +
                        "fechaResolucionSeb = '" + row.Cells["fechaResolucionSeb_consultarNoSeb"].Value.ToString() + "', " +
                        "resolucion = '" + row.Cells["resolucion_consultarNoSeb"].Value.ToString() + "', " +
                        "fechaInstruccionAlmacen = '" + row.Cells["fechaInstruccionAlmacen_consultarNoSeb"].Value.ToString() + "', tratado = 'Oficina' " +
                        "WHERE idMercancia = '" + row.Cells["id_consultarNoSeb"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            catch (Exception)
            {
                error = 2;
            }

        finEditarNoSeb:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha seleccionado ninguna línea para modificar.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;

                case 2:
                    MessageBox.Show("Ha ocurrido un error inesperado al editar la información de la mercancía no Seb.\n\nPor favor, contacte con FTP Computers.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 0:
                    MessageBox.Show("Mercancía modificada correctamente.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
            }
        }


        //--------------------------------------------------CONSULTAR PARCEL-----------------------------------------------------------------

        public void cargarComboParcel(ComboBox cmbParcel)
        {
            cmbParcel.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT numSitelicon FROM cabecera_parcel " +
                                "WHERE llegada = 'Si' AND cerrado = 'Si'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                String numSitelicon = "";

                while (mySqlDataReader.Read())
                {
                    numSitelicon = mySqlDataReader["numSitelicon"].ToString();
                    cmbParcel.Items.Add(numSitelicon);
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaCabecerasParcel(DataGridView dgvConsultarCabecerasParcel, String whereQuery)
        {
            dgvConsultarCabecerasParcel.Rows.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT numSitelicon, albaran, nombreCliente, referencia, fechaEmail, fechaEntrada, fechaCierre, fechaAbono, llegada, cerrado, abonado, autorizado, observaciones " +
                "FROM cabecera_parcel " +
                "WHERE 1=1" + whereQuery + " " +
                "ORDER BY idParcel DESC " +
                "LIMIT 250";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                int index = 0;

                while (mySqlDataReader.Read())
                {
                    index = dgvConsultarCabecerasParcel.Rows.Add();

                    dgvConsultarCabecerasParcel.Rows[index].Cells["numSitelicon_consultarParcel"].Value = mySqlDataReader["numSitelicon"].ToString();
                    dgvConsultarCabecerasParcel.Rows[index].Cells["albaran_consultarParcel"].Value = mySqlDataReader["albaran"].ToString();
                    dgvConsultarCabecerasParcel.Rows[index].Cells["cliente_consultarParcel"].Value = mySqlDataReader["nombreCliente"].ToString();
                    dgvConsultarCabecerasParcel.Rows[index].Cells["referenciaCabecera_consultarParcel"].Value = mySqlDataReader["referencia"].ToString();
                    dgvConsultarCabecerasParcel.Rows[index].Cells["fechaEmail_consultarParcel"].Value = mySqlDataReader["fechaEmail"].ToString();
                    dgvConsultarCabecerasParcel.Rows[index].Cells["autorizado_consultarParcel"].Value = mySqlDataReader["autorizado"].ToString();
                    dgvConsultarCabecerasParcel.Rows[index].Cells["observaciones_consultarParcel"].Value = mySqlDataReader["observaciones"].ToString();

                    try
                    {
                        dgvConsultarCabecerasParcel.Rows[index].Cells["fechaEntrada_consultarParcel"].Value = mySqlDataReader["fechaEntrada"].ToString().Substring(0, 10);
                    }
                    catch (Exception) { }

                    try
                    {
                        dgvConsultarCabecerasParcel.Rows[index].Cells["fechaTest_consultarParcel"].Value = mySqlDataReader["fechaCierre"].ToString().Substring(0, 10);
                    }
                    catch (Exception) { }

                    try
                    {
                        dgvConsultarCabecerasParcel.Rows[index].Cells["fechaAbono_consultarParcel"].Value = mySqlDataReader["fechaAbono"].ToString().Substring(0, 10);
                    }
                    catch (Exception) { }

                    if (mySqlDataReader["llegada"].ToString() == "No" && mySqlDataReader["cerrado"].ToString() == "No")
                    {
                        dgvConsultarCabecerasParcel.Rows[index].Cells["estadoCabecera_consultarParcel"].Value = "Pendiente";
                    }
                    else if (mySqlDataReader["llegada"].ToString() == "Si" && mySqlDataReader["cerrado"].ToString() == "Si" && (mySqlDataReader["abonado"].ToString() == "No" || mySqlDataReader["abonado"].ToString() == ""))
                    {
                        dgvConsultarCabecerasParcel.Rows[index].Cells["estadoCabecera_consultarParcel"].Value = "Cerrado";
                    }
                    else if (mySqlDataReader["llegada"].ToString() == "Si" && mySqlDataReader["cerrado"].ToString() == "No")
                    {
                        dgvConsultarCabecerasParcel.Rows[index].Cells["estadoCabecera_consultarParcel"].Value = "En almacen";
                    }
                    else if (mySqlDataReader["abonado"].ToString() == "Si")
                    {
                        dgvConsultarCabecerasParcel.Rows[index].Cells["estadoCabecera_consultarParcel"].Value = "Abonado";
                    }
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaParcel(DataGridView dgvConsultarParcel, TextBox tbObservaciones_consultarParcel, TextBox tbFechaEntrada_consultarParcel, String numSitelicon, TextBox tbManipulador_consultarParcel)
        {
            dgvConsultarParcel.Rows.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT observaciones, fechaEntrada " +
                "FROM cabecera_parcel " +
                "WHERE numSitelicon = '" + numSitelicon + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                tbObservaciones_consultarParcel.Text = mySqlDataReader["observaciones"].ToString();

                try
                {
                    tbFechaEntrada_consultarParcel.Text = mySqlDataReader["fechaEntrada"].ToString().Substring(0, 10);
                }
                catch (MySql.Data.Types.MySqlConversionException) { }
            }
            mySqlDataReader.Close();

            query = "SELECT usuarios.idUser, username " +
                "FROM usuarios " +
                 "INNER JOIN mercancia_parcel ON usuarios.idUser = mercancia_parcel.idUser " +
                "WHERE mercancia_parcel.rma = '" + numSitelicon + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                tbManipulador_consultarParcel.Text = mySqlDataReader["idUser"].ToString() + ". " + mySqlDataReader["username"].ToString();
            }
            mySqlDataReader.Close();

            query = "SELECT idProducto, rma, cmmf, mercancia_parcel.referencia, unidades, cajaOriginal, accesorio, estado, destino, fechaRevision " +
                "FROM mercancia_parcel " +
                "INNER JOIN cabecera_parcel ON mercancia_parcel.rma = cabecera_parcel.numSitelicon " +
                "WHERE rma = '" + numSitelicon + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                String idProducto, cmmf, referencia, unidades, cajaOriginal, accesorio, estado, destino;
                while (mySqlDataReader.Read())
                {
                    int index = 0;

                    idProducto = mySqlDataReader["idProducto"].ToString();
                    cmmf = mySqlDataReader["cmmf"].ToString();
                    referencia = mySqlDataReader["referencia"].ToString();
                    unidades = mySqlDataReader["unidades"].ToString();
                    cajaOriginal = mySqlDataReader["cajaOriginal"].ToString();
                    accesorio = mySqlDataReader["accesorio"].ToString();
                    estado = mySqlDataReader["estado"].ToString();
                    destino = mySqlDataReader["destino"].ToString();

                    index = dgvConsultarParcel.Rows.Add();

                    dgvConsultarParcel.Rows[index].Cells["id_consultarParcel"].Value = idProducto;
                    dgvConsultarParcel.Rows[index].Cells["cmmf_consultarParcel"].Value = cmmf;
                    dgvConsultarParcel.Rows[index].Cells["referencia_consultarParcel"].Value = referencia;
                    dgvConsultarParcel.Rows[index].Cells["unidades_consultarParcel"].Value = unidades;
                    dgvConsultarParcel.Rows[index].Cells["cajaOriginal_consultarParcel"].Value = cajaOriginal;
                    dgvConsultarParcel.Rows[index].Cells["accesorio_consultarParcel"].Value = accesorio;
                    dgvConsultarParcel.Rows[index].Cells["estado_consultarParcel"].Value = estado;
                    dgvConsultarParcel.Rows[index].Cells["destino_consultarParcel"].Value = destino;
                }

                
            }
            mySqlDataReader.Close();
            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void abonarMercanciaParcel(String numSitelicon, int idUsuario)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "UPDATE cabecera_parcel SET abonado = 'Si', fechaAbono = '" + DateTime.Now.ToString("yyyy-MM-dd") + "' WHERE numSitelicon = '" + numSitelicon + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUsuario + "', 'Abonada la mercancía de Parcel con numero de Sitelicon: " + numSitelicon + "', '" + DateTime.Now + "', 'Oficina')";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            MessageBox.Show("Parcel abonado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        //_______________________________________________________CONSULTAR ACER_____________________________________________________________________

        public void cargaCabecerasAcer(DataGridView dgvCabeceras_consultarAcer, String whereQuery)
        {
            dgvCabeceras_consultarAcer.Rows.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT idCabeceraAcer, rma, fechaCreacion, fechaEntrega, fechaAbono, numPallets, tipo, test, observaciones " +
                "FROM cabeceras_acer WHERE 1=1" + whereQuery;
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                int index = 0;

                while (mySqlDataReader.Read())
                {
                    String fechaCreacion = "", fechaEntrega = "", fechaAbono = "", estado = "";

                    String id = mySqlDataReader["idCabeceraAcer"].ToString();
                    String rma = mySqlDataReader["rma"].ToString();

                    try
                    {
                        fechaCreacion = mySqlDataReader["fechaCreacion"].ToString().Substring(0, 10);
                        fechaEntrega = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                    }
                    catch (MySql.Data.Types.MySqlConversionException) { }

                    try
                    {
                        fechaAbono = mySqlDataReader["fechaAbono"].ToString().Substring(0, 10);
                    }
                    catch (Exception) { }

                    int numPallets = int.Parse(mySqlDataReader["numPallets"].ToString());
                    String tipo = mySqlDataReader["tipo"].ToString();
                    int test = int.Parse(mySqlDataReader["test"].ToString());
                    if (test == 0)
                    {
                        estado = "Pendiente";
                    }
                    else
                    {
                        estado = "Cerrado";
                    }

                    String observaciones = mySqlDataReader["observaciones"].ToString();

                    index = dgvCabeceras_consultarAcer.Rows.Add();

                    dgvCabeceras_consultarAcer.Rows[index].Cells["id_consultarAcer"].Value = id;
                    dgvCabeceras_consultarAcer.Rows[index].Cells["rma_consultarAcer"].Value = rma;
                    dgvCabeceras_consultarAcer.Rows[index].Cells["fechaCreacion_consultarAcer"].Value = fechaCreacion;
                    dgvCabeceras_consultarAcer.Rows[index].Cells["fechaEntrega_consultarAcer"].Value = fechaEntrega;
                    dgvCabeceras_consultarAcer.Rows[index].Cells["fechaAbono_consultarAcer"].Value = fechaAbono;
                    dgvCabeceras_consultarAcer.Rows[index].Cells["numPallets_consultarAcer"].Value = numPallets;
                    dgvCabeceras_consultarAcer.Rows[index].Cells["tipo_consultarAcer"].Value = tipo;
                    dgvCabeceras_consultarAcer.Rows[index].Cells["estado_consultarAcer"].Value = estado;
                    dgvCabeceras_consultarAcer.Rows[index].Cells["observaciones_consultarAcer"].Value = observaciones;
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargarLineasConsultarAcer(String rma, DataGridView dgvLineas_consultarAcer, TextBox tbRMALineas_consultarAcer, ComboBox cmbPalletLineas_consultarAcer, Label lblTipo_consultarAcer)
        {
            dgvLineas_consultarAcer.Rows.Clear();
            cmbPalletLineas_consultarAcer.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            tbRMALineas_consultarAcer.Text = rma;

            String query = "SELECT tipo FROM cabeceras_acer WHERE rma = '" + rma + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                lblTipo_consultarAcer.Text = mySqlDataReader["tipo"].ToString();

            }
            mySqlDataReader.Close();

            query = "SELECT pallet FROM lineas_acer WHERE rma = '" + rma + "' GROUP BY pallet";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                cmbPalletLineas_consultarAcer.Items.Add("");
                while (mySqlDataReader.Read())
                {
                    cmbPalletLineas_consultarAcer.Items.Add(mySqlDataReader["pallet"].ToString());
                }
            }
            mySqlDataReader.Close();

            buscarLineasConsultarAcer(rma, dgvLineas_consultarAcer, "");

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void buscarLineasConsultarAcer(String rma, DataGridView dgvLineas_consultarAcer, String whereQuery)
        {
            dgvLineas_consultarAcer.Rows.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

           String query = "SELECT referencia, SUM(unidades) AS unidades, SUM(unidadesPunteadas) AS unidadesPunteadas " +
                "FROM lineas_acer " +
                "WHERE rma = '" + rma + "'" + whereQuery + " " +
                "GROUP BY referencia";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                int index, contador = 1, unidadesAlbaran = 0, unidadesTratadas = 0;

                while (mySqlDataReader.Read())
                {
                    index = dgvLineas_consultarAcer.Rows.Add();

                    unidadesAlbaran = int.Parse(mySqlDataReader["unidades"].ToString());
                    unidadesTratadas = int.Parse(mySqlDataReader["unidadesPunteadas"].ToString());

                    dgvLineas_consultarAcer.Rows[index].Cells["idLinea_consultarAcer"].Value = contador;
                    dgvLineas_consultarAcer.Rows[index].Cells["referencia_consultarAcer"].Value = mySqlDataReader["referencia"].ToString();
                    dgvLineas_consultarAcer.Rows[index].Cells["udAlbaran_consultarAcer"].Value = unidadesAlbaran;
                    dgvLineas_consultarAcer.Rows[index].Cells["udTratadas_consultarAcer"].Value = unidadesTratadas;

                    Color color = Color.Wheat;

                    if (unidadesAlbaran == unidadesTratadas)
                    {
                        color = Color.PaleGreen;
                    }
                    else if (unidadesTratadas > 0 && unidadesTratadas < unidadesAlbaran)
                    {
                        color = Color.LightCoral;
                    }
                    else if (unidadesTratadas > unidadesAlbaran)
                    {
                        color = Color.Plum;
                    }

                    if (color != Color.Wheat)
                    {
                        foreach (DataGridViewCell cell in dgvLineas_consultarAcer.Rows[index].Cells)
                        {
                            cell.Style.BackColor = color;
                        }
                    }

                    contador++;

                    query = "SELECT nombrePallet FROM pallets " +
                        "INNER JOIN lineas_acer ON pallets.idPallet = lineas_acer.palletDestino " +
                        "WHERE lineas_acer.referencia = '" + mySqlDataReader["referencia"].ToString() + "' AND " +
                        "rma = '" + rma + "'" + whereQuery + " GROUP BY lineas_acer.palletDestino";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        while (mySqlDataReader2.Read())
                        {
                            dgvLineas_consultarAcer.Rows[index].Cells["palletDestino_consultarAcer"].Value += mySqlDataReader2["nombrePallet"].ToString() + " ";
                        }
                    }
                    mySqlDataReader2.Close();
                }
            }
            mySqlDataReader.Close();

            foreach (DataGridViewRow row in dgvLineas_consultarAcer.Rows)
            {
                query = "SELECT observaciones FROM observaciones_acer WHERE referencia = '" + row.Cells["referencia_consultarAcer"].Value.ToString() + "' " +
                    "AND rma = '" + rma + "'" + whereQuery.Replace("lineas_acer.", "");
                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                if (mySqlDataReader2.HasRows)
                {
                    mySqlDataReader2.Read();

                    row.Cells["observacionesLineas_consultarAcer"].Value = mySqlDataReader2["observaciones"].ToString();

                }
                mySqlDataReader2.Close();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
        }

        public void abonarAcer(String rma, int idUsuario, Button btnAbonar_consultarAcer)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "UPDATE cabeceras_acer SET fechaAbono = '" + DateTime.Now.ToString("yyyy-MM-dd") + "' WHERE rma = '" + rma + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                "('" + idUsuario + "', 'Marcado como abonado el Acer/Attento/Worten con identificador: " + rma + "', " +
                "'" + DateTime.Now + "', 'Oficina')";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            MessageBox.Show("Acer / Attento / Worten marcado como abonado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            btnAbonar_consultarAcer.Visible = false;

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        //_______________________________________________________GESTIÓN ADICIONAL_____________________________________________________________________
        public void cargaGestionAdicional(DataGridView dgvGestionAdicional, String whereQuery)
        {
            dgvGestionAdicional.Rows.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT gestion, especificacion, rma, username, campana, fechaRegistro, tiempoTotal FROM gestion_adicional_datos " +
                "INNER JOIN usuarios ON gestion_adicional_datos.idUsuario = usuarios.idUser " +
                "WHERE 1=1" + whereQuery;
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                int index = 0;

                while (mySqlDataReader.Read())
                {
                    String gestion = mySqlDataReader["gestion"].ToString();
                    String especificacion = mySqlDataReader["especificacion"].ToString();
                    String rma = mySqlDataReader["rma"].ToString();
                    String username = mySqlDataReader["username"].ToString();
                    String campana = mySqlDataReader["campana"].ToString();
                    String fechaRegistro = mySqlDataReader["fechaRegistro"].ToString();
                    String tiempoTotal = mySqlDataReader["tiempoTotal"].ToString();

                    index = dgvGestionAdicional.Rows.Add();

                    dgvGestionAdicional.Rows[index].Cells["gestion_consultarGestionAdicional"].Value = gestion;
                    dgvGestionAdicional.Rows[index].Cells["especificacion_consultarGestionAdicional"].Value = especificacion;
                    dgvGestionAdicional.Rows[index].Cells["rma_consultarGestionAdicional"].Value = rma;
                    dgvGestionAdicional.Rows[index].Cells["usuario_consultarGestionAdicional"].Value = username;
                    dgvGestionAdicional.Rows[index].Cells["campana_consultarGestionAdicional"].Value = campana;
                    dgvGestionAdicional.Rows[index].Cells["tiempoTotal_consultarGestionAdicional"].Value = tiempoTotal;
                    try
                    {
                        dgvGestionAdicional.Rows[index].Cells["fechaRegistro_consutarGestionAdicional"].Value = fechaRegistro.Substring(0, 10);
                    }
                    catch (Exception) { }
                    
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaComboBoxGestion(ComboBox cmbGestion)
        {
            cmbGestion.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT gestion FROM gestion_adicional WHERE tipoGestion = 'Gestion adicional'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbGestion.Items.Add(mySqlDataReader["gestion"].ToString());
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        //FALTA ENLAZAR CON INTERFAZ ÓSCAR
        //_____________________________________HISTORICO___________________________________________
        public void rellenarDgvHistorico(String tipo, String whereQuery, DataGridView dgv)
        {
            dgv.Rows.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT idUser, username, movimiento, fecha " +
            "FROM historico_movimientos " +
            "INNER JOIN usuarios " +
            "ON historico_movimientos.idUsuario = usuarios.idUser " +
            "WHERE tipo = '" + tipo + "' " + whereQuery;
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                int index = 0;
                while (mySqlDataReader.Read())
                {
                    String nombreUsuario = mySqlDataReader["idUser"].ToString() + ". " + mySqlDataReader["username"].ToString();
                    String movimiento = mySqlDataReader["movimiento"].ToString();
                    String fecha = mySqlDataReader["fecha"].ToString();

                    //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                    index = dgv.Rows.Add();

                    dgv.Rows[index].Cells["usuario" + tipo + "_historico"].Value = nombreUsuario;
                    dgv.Rows[index].Cells["mov" + tipo + "_historico"].Value = movimiento;
                    dgv.Rows[index].Cells["fecha" + tipo + "_historico"].Value = fecha;
                }
            }

            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void rellenarHistoricoPallet(ComboBox cmbTipoPallet, ComboBox cmbUserPallet, ComboBox cmbEstadoPallet)
        {
            // Rellenar combobox de clientes en consultar RMA.
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT concat_ws('. ', idUser, username) as usuario FROM usuarios";
            mySqlCommand = new MySqlCommand(query, mySqlConection);

            mySqlDataAdapter = new MySqlDataAdapter(mySqlCommand);
            dataTable = new DataTable();
            mySqlDataAdapter.Fill(dataTable);

            cmbUserPallet.DisplayMember = "usuario";
            cmbUserPallet.DataSource = dataTable;

            cmbUserPallet.AllowDrop = false;

            cmbUserPallet.AutoCompleteMode = AutoCompleteMode.Suggest;
            cmbUserPallet.AutoCompleteSource = AutoCompleteSource.ListItems;

            cmbTipoPallet.Items.Add("CH");
            cmbTipoPallet.Items.Add("PA");
            cmbTipoPallet.Items.Add("PPA");
            cmbTipoPallet.Items.Add("ST");
            cmbTipoPallet.Items.Add("Especial");
            cmbTipoPallet.Items.Add("PNT");
            cmbTipoPallet.Items.Add("PN");
            cmbTipoPallet.Items.Add("RE");
            cmbTipoPallet.Items.Add("PBT");
            cmbTipoPallet.AutoCompleteMode = AutoCompleteMode.Suggest;
            cmbTipoPallet.AutoCompleteSource = AutoCompleteSource.ListItems;

            cmbEstadoPallet.Items.Add("Abierto");
            cmbEstadoPallet.Items.Add("Cerrado");
            cmbEstadoPallet.AutoCompleteMode = AutoCompleteMode.Suggest;
            cmbEstadoPallet.AutoCompleteSource = AutoCompleteSource.ListItems;

            mySqlDataReader.Close();
            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            cmbUserPallet.SelectedIndex = -1;
        }

        public void rellenarHistoricoCamion(ComboBox cmbTipoPallet, ComboBox cmbUserCamion, ComboBox cmbClienteCamion)
        {
            // Rellenar combobox de clientes en consultar RMA.
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT concat_ws('. ', idUser, username) as usuario FROM usuarios";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataAdapter = new MySqlDataAdapter(mySqlCommand);
            dataTable = new DataTable();
            mySqlDataAdapter.Fill(dataTable);
            cmbUserCamion.DisplayMember = "usuario";
            cmbUserCamion.DataSource = dataTable;
            cmbUserCamion.AllowDrop = false;
            cmbUserCamion.AutoCompleteMode = AutoCompleteMode.Suggest;
            cmbUserCamion.AutoCompleteSource = AutoCompleteSource.ListItems;

            query = "SELECT nombreEmpresa FROM transporte";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataAdapter = new MySqlDataAdapter(mySqlCommand);
            dataTable = new DataTable();
            mySqlDataAdapter.Fill(dataTable);
            cmbClienteCamion.DisplayMember = "nombreEmpresa";
            cmbClienteCamion.DataSource = dataTable;
            cmbClienteCamion.AllowDrop = false;
            cmbClienteCamion.AutoCompleteMode = AutoCompleteMode.Suggest;
            cmbClienteCamion.AutoCompleteSource = AutoCompleteSource.ListItems;

            cmbTipoPallet.Items.Add("Llegada");
            cmbTipoPallet.Items.Add("Devolucion");
            cmbTipoPallet.AutoCompleteMode = AutoCompleteMode.Suggest;
            cmbTipoPallet.AutoCompleteSource = AutoCompleteSource.ListItems;

            mySqlDataReader.Close();
            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            cmbUserCamion.SelectedIndex = -1;
            cmbClienteCamion.SelectedIndex = -1;
        }

        //__________________________________FIN HISTORICO__________________________________________

        //_____________________________________________________________PRODUCCIÓN_____________________________________________________________________________________

        public void cargaComboBoxProduccion(ComboBox cmbUsuario_produccion)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT idUser, username FROM usuarios";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbUsuario_produccion.Items.Add(mySqlDataReader["idUser"].ToString() + ". " + mySqlDataReader["username"].ToString());
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }


        public void cargaProduccion(DataGridView dgvProduccion, ComboBox cmbUsuario_produccion, String fecha, TextBox tbTotalCh_produccion,
            TextBox tbTotalC_produccion, TextBox tbTotalPnt_produccion, TextBox tbTotalPbt_produccion, TextBox tbTotalPb_produccion, TextBox tbTotalPa_produccion, TextBox tbTotalPpa_produccion,
            TextBox tbTotalSt_produccion, TextBox tbTotalIst_produccion, TextBox tbTotal_produccion, TextBox tbObservaciones_produccion)
        {
            String query = "";

            dgvProduccion.Rows.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            if (cmbUsuario_produccion.Text != "")
            {
                dgvProduccion.Columns[0].HeaderText = "Hora";

                query = "SELECT hora, CH, C, PNT, PBT, PB, PA, PPA, ST, IST FROM historial_articulos_hora " +
                     "WHERE idUsuario = '" + cmbUsuario_produccion.Text.Split('.')[0] + "' AND fecha = '" + fecha + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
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
                            index = dgvProduccion.Rows.Add();
                            dgvProduccion.Rows[index].Cells["hora_usuario_produccion"].Value = hora;
                            dgvProduccion.Rows[index].Cells["ch_produccion"].Value = 0;
                            dgvProduccion.Rows[index].Cells["c_produccion"].Value = 0;
                            dgvProduccion.Rows[index].Cells["pnt_produccion"].Value = 0;
                            dgvProduccion.Rows[index].Cells["pbt_produccion"].Value = 0;
                            dgvProduccion.Rows[index].Cells["pb_produccion"].Value = 0;
                            dgvProduccion.Rows[index].Cells["pa_produccion"].Value = 0;
                            dgvProduccion.Rows[index].Cells["ppa_produccion"].Value = 0;
                            dgvProduccion.Rows[index].Cells["st_produccion"].Value = 0;
                            dgvProduccion.Rows[index].Cells["ist_produccion"].Value = 0;
                            dgvProduccion.Rows[index].Cells["totalLinea_produccion"].Value = 0;
                        }
                        else
                        {
                            index = dgvProduccion.Rows.Add();

                            dgvProduccion.Rows[index].Cells["hora_usuario_produccion"].Value = mySqlDataReader["hora"].ToString();
                            dgvProduccion.Rows[index].Cells["ch_produccion"].Value = mySqlDataReader["CH"].ToString();
                            dgvProduccion.Rows[index].Cells["c_produccion"].Value = mySqlDataReader["C"].ToString();
                            dgvProduccion.Rows[index].Cells["pnt_produccion"].Value = mySqlDataReader["PNT"].ToString();
                            dgvProduccion.Rows[index].Cells["pbt_produccion"].Value = int.Parse(mySqlDataReader["PBT"].ToString());
                            dgvProduccion.Rows[index].Cells["pb_produccion"].Value = int.Parse(mySqlDataReader["PB"].ToString());
                            dgvProduccion.Rows[index].Cells["pa_produccion"].Value = mySqlDataReader["PA"].ToString();
                            dgvProduccion.Rows[index].Cells["ppa_produccion"].Value = mySqlDataReader["PPA"].ToString();
                            dgvProduccion.Rows[index].Cells["st_produccion"].Value = mySqlDataReader["ST"].ToString();
                            dgvProduccion.Rows[index].Cells["ist_produccion"].Value = mySqlDataReader["IST"].ToString();

                            mySqlDataReader.Read();
                        }
                    }

                    mySqlDataReader.Close();

                    String fechaIngelsa = fecha.Split('/')[2] + "-" + fecha.Split('/')[1] + "-" + fecha.Split('/')[0];

                    query = "SELECT observacionDia FROM entradas_personal WHERE idUsuario = '" + cmbUsuario_produccion.Text.Split('.')[0] + "' AND fecha = '" + fechaIngelsa + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        tbObservaciones_produccion.Text = mySqlDataReader["observacionDia"].ToString();
                    }
                    else
                    {
                        tbObservaciones_produccion.Text = "";
                    }
                    mySqlDataReader.Close();
                }
            }
            else
            {
                dgvProduccion.Columns[0].HeaderText = "Usuario";

                query = "SELECT historial_articulos_hora.idUsuario, usuarios.username " +
               "FROM historial_articulos_hora " +
               "INNER JOIN usuarios ON historial_articulos_hora.idUsuario = usuarios.idUser " +
               "WHERE fecha = '" + fecha + "' GROUP BY idUsuario";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {

                        query = "SELECT SUM(CH) AS CH, SUM(C) AS C, SUM(PNT) AS PNT, SUM(PBT) AS PBT, SUM(PB) AS PB, SUM(PA) AS PA, SUM(PPA) AS PPA, SUM(ST), SUM(IST) AS IST " +
                            "FROM historial_articulos_hora " +
                            "WHERE idUsuario = '" + mySqlDataReader["idUsuario"].ToString() + "' AND fecha = '" + fecha + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            index = dgvProduccion.Rows.Add();

                            dgvProduccion.Rows[index].Cells["hora_usuario_produccion"].Value = mySqlDataReader["idUsuario"].ToString() + ". " + mySqlDataReader["username"].ToString();
                            dgvProduccion.Rows[index].Cells["ch_produccion"].Value = mySqlDataReader2["CH"].ToString();
                            dgvProduccion.Rows[index].Cells["c_produccion"].Value = mySqlDataReader2["C"].ToString();
                            dgvProduccion.Rows[index].Cells["pnt_produccion"].Value = mySqlDataReader2["PNT"].ToString();
                            dgvProduccion.Rows[index].Cells["pbt_produccion"].Value = int.Parse(mySqlDataReader2["PBT"].ToString());
                            dgvProduccion.Rows[index].Cells["pb_produccion"].Value = int.Parse(mySqlDataReader2["PB"].ToString());
                            dgvProduccion.Rows[index].Cells["pa_produccion"].Value = mySqlDataReader2["PA"].ToString();
                            dgvProduccion.Rows[index].Cells["ppa_produccion"].Value = mySqlDataReader2["PPA"].ToString();
                            dgvProduccion.Rows[index].Cells["st_produccion"].Value = mySqlDataReader2["ST"].ToString();
                            dgvProduccion.Rows[index].Cells["ist_produccion"].Value = mySqlDataReader2["IST"].ToString();
                        }
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();
            }

            foreach (DataGridViewRow row in dgvProduccion.Rows)
            {
                int total = 0;

                for (int i = 1; i < (row.Cells.Count - 1); i++)
                {
                    total += int.Parse(row.Cells[i].Value.ToString());
                }

                row.Cells["totalLinea_produccion"].Value = total;
            }

            int ch = 0, c = 0, pnt = 0, pbt = 0, pb = 0, pa = 0, ppa = 0, st = 0, ist = 0;

            foreach (DataGridViewRow row in dgvProduccion.Rows)
            {
                ch += int.Parse(row.Cells["ch_produccion"].Value.ToString());
                c += int.Parse(row.Cells["c_produccion"].Value.ToString());
                pnt += int.Parse(row.Cells["pnt_produccion"].Value.ToString());
                pbt += int.Parse(row.Cells["pbt_produccion"].Value.ToString());
                pb += int.Parse(row.Cells["pb_produccion"].Value.ToString());
                pa += int.Parse(row.Cells["pa_produccion"].Value.ToString());
                ppa += int.Parse(row.Cells["ppa_produccion"].Value.ToString());
                st += int.Parse(row.Cells["st_produccion"].Value.ToString());
                ist += int.Parse(row.Cells["ist_produccion"].Value.ToString());
            }

            tbTotalCh_produccion.Text = ch.ToString();
            tbTotalC_produccion.Text = c.ToString();
            tbTotalPnt_produccion.Text = pnt.ToString();
            tbTotalPbt_produccion.Text = pbt.ToString();
            tbTotalPb_produccion.Text = pb.ToString();
            tbTotalPa_produccion.Text = pa.ToString();
            tbTotalPpa_produccion.Text = ppa.ToString();
            tbTotalSt_produccion.Text = st.ToString();
            tbTotalIst_produccion.Text = ist.ToString();

            tbTotal_produccion.Text = (ch + c + pnt + pbt + pb + pa + ppa + st + ist).ToString();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
        }

        //______________________________________________________________________________INFORMES_______________________________________________________________________________________________

        public void cargaListaInformes(DataGridView dgvInformes)
        {
            try
            {
                dgvInformes.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT idInforme, informe FROM informes";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index;

                    while (mySqlDataReader.Read())
                    {
                        index = dgvInformes.Rows.Add();
                        dgvInformes.Rows[index].Cells["id_informes"].Value = mySqlDataReader["idInforme"].ToString();
                        dgvInformes.Rows[index].Cells["informe_informes"].Value = mySqlDataReader["informe"].ToString();
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar la lista de informes.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        //______________________________________________________CONSULTAR ROTURAS_________________________________________

        public void cargaCabecerasRoturas(DataGridView dgvConsultarCabeceraRoturas, String whereQuery)
        {
            dgvConsultarCabeceraRoturas.Rows.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT rma, fechaCreacion, fechaEntrada, fechaTest, fechaAbono, numPallets, observacionesTest, observacionesOficina FROM cabeceras_roturas WHERE 1 = 1" + whereQuery;
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                int index = 0;

                while (mySqlDataReader.Read())
                {
                    index = dgvConsultarCabeceraRoturas.Rows.Add();

                    dgvConsultarCabeceraRoturas.Rows[index].Cells["rma_cabecerasRoturas"].Value = mySqlDataReader["rma"].ToString();

                    try
                    {
                        dgvConsultarCabeceraRoturas.Rows[index].Cells["fechaCreacion_cabecerasRoturas"].Value = mySqlDataReader["fechaCreacion"].ToString().Substring(0, 10);
                        dgvConsultarCabeceraRoturas.Rows[index].Cells["fechaEntrada_cabecerasRoturas"].Value = mySqlDataReader["fechaEntrada"].ToString().Substring(0, 10);
                    }
                    catch (Exception) { }

                    try
                    {
                        dgvConsultarCabeceraRoturas.Rows[index].Cells["fechaTest_cabecerasRoturas"].Value = mySqlDataReader["fechaTest"].ToString().Substring(0, 10);
                    }
                    catch (Exception) { }

                    try
                    {
                        dgvConsultarCabeceraRoturas.Rows[index].Cells["fechaAbono_cabecerasRoturas"].Value = mySqlDataReader["fechaAbono"].ToString().Substring(0, 10);
                    }
                    catch (Exception) { }
                    
                    dgvConsultarCabeceraRoturas.Rows[index].Cells["numPallets_cabecerasRoturas"].Value = mySqlDataReader["numPallets"].ToString();
                    dgvConsultarCabeceraRoturas.Rows[index].Cells["observacionesTest_cabecerasRoturas"].Value = mySqlDataReader["observacionesTest"].ToString();
                    dgvConsultarCabeceraRoturas.Rows[index].Cells["observacionesOficina_cabecerasRoturas"].Value = mySqlDataReader["observacionesOficina"].ToString();
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }


        public void cargaRoturasInicial(ComboBox cmbAlbaranesPendientes_consultarRoturas, ComboBox cmbAlbaranesTodos_consultarRoturas)
        {
            cmbAlbaranesPendientes_consultarRoturas.Items.Clear();
            cmbAlbaranesTodos_consultarRoturas.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT rma FROM cabeceras_roturas WHERE test = 1";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbAlbaranesPendientes_consultarRoturas.Items.Add(mySqlDataReader["rma"].ToString());
                }
            }
            mySqlDataReader.Close();

            query = "SELECT rma FROM cabeceras_roturas";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbAlbaranesTodos_consultarRoturas.Items.Add(mySqlDataReader["rma"].ToString());
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaPalletsConsultarRoturas(String albaran, ComboBox cmbPallet_consultarRoturas)
        {
            cmbPallet_consultarRoturas.Items.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT nombrePallet FROM lineas_roturas WHERE rma = '" + albaran + "' GROUP BY nombrePallet";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    cmbPallet_consultarRoturas.Items.Add(mySqlDataReader["nombrePallet"].ToString());
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaInformacionRoturas(DataGridView dgvConsultarRoturas, String albaran, String whereQuery, TextBox tbObservacionesTest_consultarRoturas, TextBox tbObservaciones_consultarRoturas, TextBox tbDiaTest_consultarRoturas, DateTimePicker dtpFechaAbono_consultarRoturas)
        {
            try
            {
                dgvConsultarRoturas.Rows.Clear();
                dtpFechaAbono_consultarRoturas.Value = DateTime.Now;

                String cmmf = "";

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                String query = "SELECT observacionesTest, observacionesOficina, fechaAbono FROM cabeceras_roturas WHERE rma = '" + albaran + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    tbObservacionesTest_consultarRoturas.Text = mySqlDataReader["observacionesTest"].ToString();
                    tbObservaciones_consultarRoturas.Text = mySqlDataReader["observacionesOficina"].ToString();

                    try
                    {
                        dtpFechaAbono_consultarRoturas.Value = DateTime.Parse(mySqlDataReader["fechaAbono"].ToString());
                    }
                    catch (Exception) { }
                }
                mySqlDataReader.Close();

                query = "SELECT diaTest FROM lineas_roturas WHERE rma = '" + albaran + "' AND diaTest != '' GROUP BY diaTest ORDER BY diaTest ASC";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    String diasTest = "";

                    while (mySqlDataReader.Read())
                    {
                        try
                        {
                            diasTest += ", " + mySqlDataReader["diaTest"].ToString().Substring(0, 10);
                        }
                        catch (MySql.Data.Types.MySqlConversionException) { }
                    }

                    diasTest = diasTest.Substring(2);

                    tbDiaTest_consultarRoturas.Text = diasTest;
                }
                mySqlDataReader.Close();

                query = "SELECT idLineasRoturas, cmmf, referencia, descripcion, COUNT(*) AS totalUnidades " +
                    "FROM lineas_roturas " +
                    "WHERE rma = '" + albaran + "' " + whereQuery + " " +
                    "GROUP BY cmmf, rma";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index, cont = 1, unidadesInsertadas, totalUnidadesAlbaran;

                    while (mySqlDataReader.Read())
                    {
                        index = dgvConsultarRoturas.Rows.Add();
                        unidadesInsertadas = 0;

                        cmmf = mySqlDataReader["cmmf"].ToString();

                        query = "SELECT COUNT(*) AS unidadesInsertadas FROM lineas_roturas WHERE cmmf = '" + cmmf + "' AND rma = '" + albaran + "' AND estado = 'Insertada' " + whereQuery;
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();
                            unidadesInsertadas = int.Parse(mySqlDataReader2["unidadesInsertadas"].ToString());
                        }
                        mySqlDataReader2.Close();

                        totalUnidadesAlbaran = (int.Parse(mySqlDataReader["totalUnidades"].ToString()) - unidadesInsertadas);

                        dgvConsultarRoturas.Rows[index].Cells["contador_consultarRoturas"].Value = cont;
                        dgvConsultarRoturas.Rows[index].Cells["id_consultarRoturas"].Value = mySqlDataReader["idLineasRoturas"].ToString();
                        dgvConsultarRoturas.Rows[index].Cells["cmmf_consultarRoturas"].Value = cmmf;
                        dgvConsultarRoturas.Rows[index].Cells["referencia_consultarRoturas"].Value = mySqlDataReader["referencia"].ToString();
                        dgvConsultarRoturas.Rows[index].Cells["descripcion_consultarRoturas"].Value = mySqlDataReader["descripcion"].ToString();
                        dgvConsultarRoturas.Rows[index].Cells["unidadesAlbaran_consultarRoturas"].Value = totalUnidadesAlbaran;

                        foreach (DataGridViewCell cell in dgvConsultarRoturas.Rows[index].Cells)
                        {
                            cell.Style.BackColor = Color.Gainsboro;
                            cell.Style.SelectionBackColor = Color.LightGray;
                        }

                        query = "SELECT pallets.nombrePallet, COUNT(*) AS totalUdPallet " +
                            "FROM lineas_roturas " +
                            "INNER JOIN pallets ON lineas_roturas.palletDestino = pallets.idPallet " +
                            "WHERE rma = '" + albaran + "' AND cmmf = '" + cmmf + "' " + whereQuery + " " +
                            "GROUP BY palletDestino ORDER BY conclusion";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        int totalUdDestino = 0, indexRowCabecera = index;

                        if (mySqlDataReader2.HasRows)
                        {
                            int totalCmmfREcibidas = 0;
                            String palletAux = "";

                            while (mySqlDataReader2.Read())
                            {

                                if (palletAux != mySqlDataReader2["nombrePallet"].ToString())
                                {
                                    index = dgvConsultarRoturas.Rows.Add();
                                    
                                    dgvConsultarRoturas.Rows[index].Cells["palletDestino_consultarRoturas"].Value = mySqlDataReader2["nombrePallet"].ToString();
                                    dgvConsultarRoturas.Rows[index].Cells["unidadesRecibidas_consultarRoturas"].Value = mySqlDataReader2["totalUdPallet"].ToString();
                                    totalUdDestino += int.Parse(mySqlDataReader2["totalUdPallet"].ToString());
                                    totalCmmfREcibidas += int.Parse(mySqlDataReader2["totalUdPallet"].ToString());

                                    palletAux = mySqlDataReader2["nombrePallet"].ToString();
                                }
                            }
                        }
                        mySqlDataReader2.Close();

                        dgvConsultarRoturas.Rows[indexRowCabecera].Cells["unidadesRecibidas_consultarRoturas"].Value = totalUdDestino;

                        int diferencia = (totalUdDestino - totalUnidadesAlbaran);
                        dgvConsultarRoturas.Rows[indexRowCabecera].Cells["diferencia_consultarRoturas"].Value = diferencia;

                        if(diferencia == 0)
                        {
                            dgvConsultarRoturas.Rows[indexRowCabecera].Cells["diferencia_consultarRoturas"].Style.BackColor = Color.PaleGreen;
                            dgvConsultarRoturas.Rows[indexRowCabecera].Cells["diferencia_consultarRoturas"].Style.SelectionBackColor = Color.PaleGreen;
                        }
                        else if(diferencia < 0)
                        {
                            dgvConsultarRoturas.Rows[indexRowCabecera].Cells["diferencia_consultarRoturas"].Style.BackColor = Color.LightCoral;
                            dgvConsultarRoturas.Rows[indexRowCabecera].Cells["diferencia_consultarRoturas"].Style.SelectionBackColor = Color.LightCoral;
                        }
                        else
                        {
                            dgvConsultarRoturas.Rows[indexRowCabecera].Cells["diferencia_consultarRoturas"].Style.BackColor = Color.Plum;
                            dgvConsultarRoturas.Rows[indexRowCabecera].Cells["diferencia_consultarRoturas"].Style.SelectionBackColor = Color.Plum;
                        }

                        cont++;
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar las roturas del albarán seleccionado.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }

        public void abonarConsultarRoturas(String albaran, String fecha)
        {
            try
            {
                if (albaran != "")
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    String query = "UPDATE cabeceras_roturas SET test = 2, fechaAbono = '" + fecha + "' WHERE rma = '" + albaran + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                    MessageBox.Show("Albarán marcado como tratado por oficina correctamente.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show("No se ha seleccionado ningún albarán en el desplegable de pendientes para marcar como tratado por oficina.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al marcar como tratado el albarán seleccionado.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void guardaObservacionesOficinaRoturas(String albaran, String observacion)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "UPDATE cabeceras_roturas SET observacionesOficina = '" + observacion + "' WHERE rma = '" + albaran + "'";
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

        //____________________________________________________________________VENTA ONLINE_________________________________________________________________________

        public void cargaPendientesConsultarVentaOnline(ComboBox cmbRMAPendientes_consultarVentaOnline, String agencia)
        {
            try
            {
                cmbRMAPendientes_consultarVentaOnline.Items.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT rma FROM cabeceras_rma WHERE agencia = '" + agencia + "' AND estado = 'Cerrado'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        cmbRMAPendientes_consultarVentaOnline.Items.Add(mySqlDataReader["rma"].ToString());
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar los RMA's pendientes de " + agencia + ".",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void cargaDgvConsultarVentaOnline(DataGridView dgvConsultarVentaOnline, String rma, TextBox tbFechaEntrada_consultarVentaOnline, TextBox tbAgencia_consultarVentaOnline,
            TextBox tbObservaciones_consultarVentaOnline, TextBox tbObservacionesOficina_consultarVentaOnline, TextBox tbDiaTest_consultarVentaOnline, TextBox tbManipulador_consultarVentaOnline)
        {
            try
            {

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT clientes.nombre, cabeceras_rma.nDevolucion, cabeceras_rma.fechaEntrega, cabeceras_rma.observacionesTest, " +
                     "cabeceras_rma.observaciones, cabeceras_rma.numEntradas " +
                     "FROM cabeceras_rma " +
                     "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                     "WHERE cabeceras_rma.rma = '" + rma + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    tbFechaEntrada_consultarVentaOnline.Text = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                    tbAgencia_consultarVentaOnline.Text = mySqlDataReader["nombre"].ToString();
                    tbObservaciones_consultarVentaOnline.Text = mySqlDataReader["observacionesTest"].ToString();
                    tbObservacionesOficina_consultarVentaOnline.Text = mySqlDataReader["observaciones"].ToString();
                }
                mySqlDataReader.Close();

                query = "SELECT usuarios.username " +
                   "FROM linea_test_productos " +
                   "INNER JOIN usuarios ON linea_test_productos.idUser = usuarios.idUser " +
                   "WHERE linea_test_productos.rma = '" + rma + "' GROUP BY linea_test_productos.idUser";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    String usuarios = "";
                    while (mySqlDataReader.Read())
                    {
                        usuarios = mySqlDataReader["username"].ToString() + ", " + usuarios;
                    }
                    tbManipulador_consultarVentaOnline.Text = usuarios.Substring(0, usuarios.Length - 2);
                }
                mySqlDataReader.Close();

                query = "SELECT linea_test_productos.diaTest " +
                    "FROM linea_test_productos " +
                    "INNER JOIN usuarios ON linea_test_productos.idUser = usuarios.idUser " +
                    "WHERE linea_test_productos.rma = '" + rma + "' GROUP BY linea_test_productos.diaTest";

                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    String dias = "";
                    while (mySqlDataReader.Read())
                    {
                        if (mySqlDataReader["diaTest"].ToString() != "")
                        {
                            dias = mySqlDataReader["diaTest"].ToString() + ", " + dias;
                        }
                    }

                    try
                    {
                        tbDiaTest_consultarVentaOnline.Text = dias.Substring(0, dias.Length - 2);
                    }
                    catch (ArgumentOutOfRangeException) { }
                }
                mySqlDataReader.Close();

                int agrupar = 0;
                dgvConsultarVentaOnline.Rows.Clear();

                query = "SELECT idLineas_rma, lineas_rma.CMMF, referencia, lineas_rma.llegada, familias.nombreFamilia, familias.idFamilia " +
                        "FROM lineas_rma " +
                        "INNER JOIN ref_cmmf_fam ON lineas_rma.referencia = ref_cmmf_fam.referenciaProducto " +
                        "INNER JOIN familias ON ref_cmmf_fam.codigoFamilia = familias.idFamilia " +
                        "WHERE lineas_rma.rma = '" + rma + "' GROUP BY idLineas_rma";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                String cmmfAux = "";

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    int orden = 0;
                    while (mySqlDataReader.Read())
                    {
                        String unidades = "1";
                        String id = mySqlDataReader["idLineas_rma"].ToString();
                        String cmmf = mySqlDataReader["CMMF"].ToString();
                        String referenciaProductoTest = mySqlDataReader["referencia"].ToString();
                        String familia = mySqlDataReader["idFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString();
                        String llegada = mySqlDataReader["llegada"].ToString();

                        //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                        index = dgvConsultarVentaOnline.Rows.Add();

                        if (llegada != "Insertada" && cmmf != cmmfAux)
                        {
                            orden += 10;
                            dgvConsultarVentaOnline.Rows[index].Cells["orden_consultarVentaOnline"].Value = orden;
                            cmmfAux = cmmf;
                        }

                        dgvConsultarVentaOnline.Rows[index].Cells["id_consultarVentaOnline"].Value = id;
                        dgvConsultarVentaOnline.Rows[index].Cells["cmmf_consultarVentaOnline"].Value = cmmf;
                        dgvConsultarVentaOnline.Rows[index].Cells["referencia_consultarVentaOnline"].Value = referenciaProductoTest;
                        dgvConsultarVentaOnline.Rows[index].Cells["familia_consultarVentaOnline"].Value = familia;
                        dgvConsultarVentaOnline.Rows[index].Cells["unidades_consultarVentaOnline"].Value = unidades;

                        if (llegada == "Incidencia")
                        {
                            foreach (DataGridViewCell cell in dgvConsultarVentaOnline.Rows[index].Cells)
                            {
                                if (cell.ColumnIndex != dgvConsultarVentaOnline.Columns["numEntrada_consultarVentaOnline"].Index)
                                {
                                    cell.Style.BackColor = Color.FromArgb(255, 245, 183, 177);
                                    cell.Style.SelectionBackColor = Color.FromArgb(255, 241, 148, 138);
                                }
                            }
                        }
                        else if (llegada == "Insertada")
                        {
                            foreach (DataGridViewCell cell in dgvConsultarVentaOnline.Rows[index].Cells)
                            {
                                if (cell.ColumnIndex != dgvConsultarVentaOnline.Columns["numEntrada_consultarVentaOnline"].Index)
                                {
                                    cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                                    cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                                }
                            }
                        }
                    }
                }
                mySqlDataReader.Close();

                //____

                foreach (DataGridViewRow row in dgvConsultarVentaOnline.Rows)
                {
                    String observaciones = "";
                    String campoPallet = "idPallet";
                    String idPallet = "", idPalletPNT = "";

                    query = "SELECT idPallet, idPalletPNT FROM linea_test_productos " +
                        "WHERE idTest_linea = '" + row.Cells["id_consultarVentaOnline"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();
                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        idPallet = mySqlDataReader["idPallet"].ToString();
                        idPalletPNT = mySqlDataReader["idPalletPNT"].ToString();

                        if (mySqlDataReader["idPalletPNT"].ToString() != "0")
                        {
                            campoPallet = "idPalletPNT";
                        }
                    }
                    mySqlDataReader.Close();

                    query = "SELECT linea_test_productos.fechaCompra, linea_test_productos.fechaFabricacion, " +
                    "linea_test_productos.garantia, linea_test_productos.codigoIris, linea_test_productos.conclusion, " +
                    "linea_test_productos.observaciones, linea_test_productos.numEntrada, linea_test_productos.agora, linea_test_productos.tipoEnvio, pallets.nombrePallet " +
                    "FROM linea_test_productos " +
                    "INNER JOIN pallets ON linea_test_productos." + campoPallet + " = pallets.idPallet " +
                    "WHERE idTest_linea = '" + row.Cells["id_consultarVentaOnline"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        observaciones = mySqlDataReader["observaciones"].ToString();
                        String codigoIris = mySqlDataReader["codigoIris"].ToString();
                        String fechaCompra = mySqlDataReader["fechaCompra"].ToString();
                        String fechaFabricacion = mySqlDataReader["fechaFabricacion"].ToString();
                        String garantia = mySqlDataReader["garantia"].ToString();
                        String conclusion = mySqlDataReader["conclusion"].ToString();
                        String nombrePallet = mySqlDataReader["nombrePallet"].ToString();
                        int numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString());
                        String agora = mySqlDataReader["agora"].ToString();
                        String tipoEnvio = mySqlDataReader["tipoEnvio"].ToString();

                        if (nombrePallet == "Eliminado")
                        {
                            row.Cells["pallet_consultarVentaOnline"].Value = nombrePallet;
                        }

                        if (agrupar == 0)
                        {
                            row.Cells["garantia_consultarVentaOnline"].Value = garantia;
                            row.Cells["pallet_consultarVentaOnline"].Value = nombrePallet;
                        }

                        if (agrupar == 2 && agora == "S")
                        {
                            foreach (DataGridViewCell cell in row.Cells)
                            {
                                if (cell.ColumnIndex != dgvConsultarVentaOnline.Columns["numEntrada_consultarVentaOnline"].Index)
                                {
                                    cell.Style.BackColor = Color.PaleGreen;
                                    cell.Style.SelectionBackColor = Color.LightGreen;
                                }
                            }
                        }

                        if (agrupar != 1)
                        {
                            row.Cells["fechaFabricacion_consultarVentaOnline"].Value = fechaFabricacion;
                            row.Cells["codigoIris_consultarVentaOnline"].Value = codigoIris;
                            row.Cells["fechaCompra_consultarVentaOnline"].Value = fechaCompra;
                        }

                        row.Cells["conclusion_consultarVentaOnline"].Value = conclusion;
                        row.Cells["numEntrada_consultarVentaOnline"].Value = numEntrada;
                        row.Cells["tipoEnvio_consultarVentaOnline"].Value = tipoEnvio;
                    }

                    row.Cells["observaciones_consultarVentaOnline"].Value = observaciones;

                    mySqlDataReader.Close();

                    if (idPallet != "0" && idPalletPNT != "0")
                    {
                        String nombrePalletQuery = "", nombrePalletPNTQuery = "";

                        query = "SELECT nombrePallet FROM pallets " +
                        "WHERE idPallet = '" + idPallet + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            nombrePalletQuery = mySqlDataReader["nombrePallet"].ToString();
                        }
                        mySqlDataReader.Close();

                        query = "SELECT nombrePallet FROM pallets " +
                        "WHERE idPallet = '" + idPalletPNT + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            nombrePalletPNTQuery = mySqlDataReader["nombrePallet"].ToString();
                        }
                        mySqlDataReader.Close();

                        row.Cells["pallet_consultarVentaOnline"].Value = nombrePalletPNTQuery + ", " + nombrePalletQuery;
                    }
                }

                //Se recolocan las filas si se ha buscado para "Ágora", debido a que se agrupan 
                if (agrupar == 2)
                {
                    List<String> cmmfList = new List<string>();
                    String cmmfAuxiliar = "";

                    foreach (DataGridViewRow row in dgvConsultarVentaOnline.Rows)
                    {
                        if (!cmmfList.Contains(cmmfAuxiliar))
                        {
                            cmmfAuxiliar = row.Cells["cmmf_consultarVentaOnline"].Value.ToString();
                            int posicion = row.Index;

                            if (row.Index < dgvConsultarVentaOnline.RowCount - 1)
                            {
                                for (int i = (row.Index + 1); i < dgvConsultarVentaOnline.RowCount; i++)
                                {
                                    if (cmmfAuxiliar == dgvConsultarVentaOnline.Rows[i].Cells["cmmf_consultarVentaOnline"].Value.ToString())
                                    {
                                        DataGridViewRow row2 = dgvConsultarVentaOnline.Rows[i];
                                        dgvConsultarVentaOnline.Rows.RemoveAt(i);
                                        dgvConsultarVentaOnline.Rows.Insert(posicion, row2);
                                    }
                                }
                            }
                            cmmfList.Add(cmmfAuxiliar);
                        }
                    }
                }

                int posFilaEliminada = 0;
                String observacion = "";

                //Recorremos el dgv.
                for (int i = 0; i < dgvConsultarVentaOnline.Rows.Count; i++)
                {
                    //Se guarda la posición de la línea eliminada.
                    if (dgvConsultarVentaOnline.Rows[i].Cells["fechaFabricacion_consultarVentaOnline"].Style.BackColor == Color.FromArgb(255, 245, 183, 177) && dgvConsultarVentaOnline.Rows[i].Cells["observaciones_consultarVentaOnline"].Value.ToString().Contains("841"))
                    {
                        posFilaEliminada = i;
                        observacion = dgvConsultarVentaOnline.Rows[i].Cells["observaciones_consultarVentaOnline"].Value.ToString();

                        for (int x = 0; x < dgvConsultarVentaOnline.Rows.Count; x++)
                        {
                            if (dgvConsultarVentaOnline.Rows[x].Cells["id_consultarVentaOnline"].Value.ToString() == observacion)
                            {
                                //dgvConsultarTest.Rows[i].Cells["observaciones_consultarTest"].Value = dgvConsultarTest.Rows[x].Cells["cmmf_consultarTest"].Value.ToString();
                                DataGridViewRow row = dgvConsultarVentaOnline.Rows[x];
                                dgvConsultarVentaOnline.Rows.RemoveAt(x);
                                dgvConsultarVentaOnline.Rows.Insert(posFilaEliminada, row);
                                break;
                            }
                        }
                    }
                }

                for (int i = 0; i < dgvConsultarVentaOnline.Rows.Count; i++)
                {
                    if (dgvConsultarVentaOnline.Rows[i].Cells["fechaFabricacion_consultarVentaOnline"].Style.BackColor == Color.FromArgb(255, 245, 183, 177) && dgvConsultarVentaOnline.Rows[i].Cells["observaciones_consultarVentaOnline"].Value.ToString().Contains("841"))
                    {
                        query = "SELECT CMMF FROM lineas_rma WHERE idLineas_rma = '" + dgvConsultarVentaOnline.Rows[i].Cells["observaciones_consultarVentaOnline"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            dgvConsultarVentaOnline.Rows[i].Cells["observaciones_consultarVentaOnline"].Value = mySqlDataReader["CMMF"].ToString();
                        }

                        mySqlDataReader.Close();
                    }
                }

                if (agrupar == 1)
                {
                    //En el caso de colocar la remplazadas juntas, cuando está agrupado, hay a veces que el id de la línea no coincide con la el id de la observación,
                    //debido a que al agrupar, se puede quedar cualquier línea como la visible, así que buscaremos por CMMF.
                    foreach (DataGridViewRow row in dgvConsultarVentaOnline.Rows)
                    {
                        if (row.Cells["cmmf_consultarVentaOnline"].Style.BackColor == Color.FromArgb(255, 245, 183, 177))
                        {
                            String cmmfRemplazada = row.Cells["observaciones_consultarVentaOnline"].Value.ToString();
                            int udEliminadas = int.Parse(row.Cells["unidades_consultarVentaOnline"].Value.ToString());
                            for (int i = 0; i < dgvConsultarVentaOnline.RowCount; i++)
                            {
                                //Si el cmmf de las observaciones de la eliminada coincide con el cmmf de la insertada, además las unidades eliminadas que insertadas son las mismas y la línea que vamos a recolocar
                                //es malva, por lo que es insertada, debería ser la línea que estamos buscando para recolocar.
                                if (cmmfRemplazada == dgvConsultarVentaOnline.Rows[i].Cells["cmmf_consultarVentaOnline"].Value.ToString() && udEliminadas == int.Parse(dgvConsultarVentaOnline.Rows[i].Cells["unidades_consultarVentaOnline"].Value.ToString())
                                    && dgvConsultarVentaOnline.Rows[i].Cells["cmmf_consultarVentaOnline"].Style.BackColor == Color.FromArgb(255, 210, 180, 222))
                                {
                                    DataGridViewRow row2 = dgvConsultarVentaOnline.Rows[i];
                                    dgvConsultarVentaOnline.Rows.RemoveAt(i);

                                    /*
                                    foreach (DataGridViewCell cell in row2.Cells)
                                    {
                                        cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                                        cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                                    }
                                    */

                                    dgvConsultarVentaOnline.Rows.Insert((row.Index + 1), row2);
                                }
                            }
                        }
                    }
                }

                foreach (DataGridViewRow row in dgvConsultarVentaOnline.Rows)
                {
                    String cmmf = "EJEMPLOOOO";
                    try
                    {
                        cmmf = row.Cells["cmmf_consultarVentaOnline"].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    query = "SELECT estadoSAP FROM ref_cmmf_fam WHERE cmmf = '" + cmmf + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();

                        if (mySqlDataReader["estadoSAP"].ToString() != "")
                        {
                            row.Cells["referencia_consultarVentaOnline"].Style.BackColor = Color.LightSkyBlue;
                        }
                    }
                    mySqlDataReader.Close();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar la información del RMA seleccionado.\n\nError: " + ex,
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void abonarVentaOnline(String rma, int idUser)
        {
            try
            {
                if (rma == "")
                {
                    MessageBox.Show("No se ha seleccionado ningún RMA pendiente para abonar.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    String query = "UPDATE cabeceras_rma SET estado = 'Abonado' WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    MessageBox.Show("RMA marcado como tratado por oficina correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUser + "', 'Marcado como tratado por oficina el RMA de venta online: " + rma + "', '" + DateTime.Now + "', 'Oficina')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al intentar abonar el RMA seleccionado.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void guardaObservacionVentaOnline(String rma, String observaciones)
        {
            try
            {
                if (rma == "")
                {
                    MessageBox.Show("No se ha seleccionado ningún RMA para el cual guardar la observación.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    String query = "UPDATE cabeceras_rma SET observaciones = '" + observaciones + "' WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    MessageBox.Show("Observaciones guardadas correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al intentar guardar la pbservación en el RMA seleccionado.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        //______________________________________________________________TIEMPOS MEDIOS_________________________________________________________________________


        public void cargaTiemposMedios(DataGridView dgvTiemposMedios)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            dgvTiemposMedios.Rows.Clear();

            String query = "SELECT id, proceso, inicioReferencia, tiempoMedio FROM tiempos_medios_test";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                int index;

                while (mySqlDataReader.Read())
                {
                    index = dgvTiemposMedios.Rows.Add();

                    dgvTiemposMedios.Rows[index].Cells["id_tiemposMedios"].Value = mySqlDataReader["id"].ToString();
                    dgvTiemposMedios.Rows[index].Cells["id_tiemposMedios"].Value = mySqlDataReader["id"].ToString();
                    dgvTiemposMedios.Rows[index].Cells["referencia_tiemposMedios"].Value = mySqlDataReader["inicioReferencia"].ToString();
                    dgvTiemposMedios.Rows[index].Cells["tiempoMedio_tiemposMedios"].Value = mySqlDataReader["tiempoMedio"].ToString();

                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        //_____________________________________________________________________________________________________________________________________________________
    }
}
