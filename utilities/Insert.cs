using Gestor_Monal.controller;
using MySql.Data.MySqlClient;
using System;
using System.Data;
using System.Windows.Forms;
using System.Linq;
using System.IO;
using ExcelDataReader;
using Gestor_Monal_prueba.controller;
using Gestor_Monal.view;
using System.Threading;

namespace Gestor_Monal_prueba.utilities
{
    class Insert
    {
        //Variables de conexion.
        private MySqlConnection mySqlConection = null, mySqlConection2 = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;
        MySqlDataReader mySqlDataReader;
        private String query;

        //Muestra la informacion de todos los RMA´s en el datagridview
        public void cargarRMAcamion(DataGridView dgvInsertCamion, TextBox tbCamion)
        {
            dgvInsertCamion.Rows.Clear();

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT rma, nDevolucion, nombre, udTotalesPedido " +
                "FROM cabeceras_rma " +
                "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                "WHERE rma != '' LIMIT 200";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {
                        String rma = mySqlDataReader["rma"].ToString();
                        String nDevolucion = mySqlDataReader["nDevolucion"].ToString();
                        String cliente = mySqlDataReader["nombre"].ToString();
                        String udTotalesPedido = mySqlDataReader["udTotalesPedido"].ToString();

                        index = dgvInsertCamion.Rows.Add();

                        dgvInsertCamion.Rows[index].Cells["insertar_RMA"].Value = rma;
                        dgvInsertCamion.Rows[index].Cells["insertar_nDevolucion"].Value = nDevolucion;
                        dgvInsertCamion.Rows[index].Cells["insertar_cliente"].Value = cliente;
                        dgvInsertCamion.Rows[index].Cells["insertar_udAlbaran"].Value = udTotalesPedido;
                        dgvInsertCamion.Rows[index].Cells["numBultos_insertarCamion"].Value = 1;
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

        public void cargaCmbTransporteCamionLlegada(ComboBox cmb_transporte)
        {
            try
            {
                cmb_transporte.Items.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT NOMBREEMPRESA FROM TRANSPORTE";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        String transporte = mySqlDataReader["NOMBREEMPRESA"].ToString();
                        cmb_transporte.Items.Add(transporte);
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

        public void cargaCamionAuxiliar(DataGridView dgvInsertCamion, Panel pnlAsignaRMA_insertarCamion)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            for (int i = 0; i < dgvInsertCamion.RowCount; i++)
            {
                try
                {
                    if (dgvInsertCamion.Rows[i].Cells["insertar_llegada"].Value.ToString() == "True")
                    {
                        query = "SELECT idCamion " +
                            "FROM linea_camion " +
                            "WHERE linea_camion.rma = '" + dgvInsertCamion.Rows[i].Cells["insertar_RMA"].Value.ToString() + "' " +
                            "ORDER BY idLinea_camion DESC LIMIT 1";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        int idCamion = 1;

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                        }
                        mySqlDataReader.Close();

                        if(idCamion != 0) 
                        {
                            query = "SELECT linea_camion.numEntrada " +
                               "FROM linea_camion " +
                               "WHERE linea_camion.rma = '" + dgvInsertCamion.Rows[i].Cells["insertar_RMA"].Value.ToString() + "' " +
                               "ORDER BY linea_camion.numEntrada DESC LIMIT 1";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            int numEntrada = 1;

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString()) + 1;
                            }
                            mySqlDataReader.Close();

                            query = "INSERT INTO linea_camion (idCamion, rma, numBultos, numEntrada) VALUES (0, '" +
                                        dgvInsertCamion.Rows[i].Cells["insertar_RMA"].Value.ToString() + "', 1, '" + numEntrada + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                    }
                }
                catch (NullReferenceException) { }
            }

            dgvInsertCamion.Rows.Clear();

            query = "SELECT cabeceras_rma.rma, cabeceras_rma.nDevolucion, nombre, udTotalesPedido " +
                "FROM cabeceras_rma " +
                "INNER JOIN clientes " +
                "ON cabeceras_rma.idCliente = clientes.idCliente " +
                "INNER JOIN linea_camion " +
                "ON cabeceras_rma.rma = linea_camion.rma " +
                "WHERE idCamion = 0";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                pnlAsignaRMA_insertarCamion.Visible = true;
                int index = 0;
                while (mySqlDataReader.Read())
                {
                    String rma = mySqlDataReader["rma"].ToString();
                    String cliente = mySqlDataReader["nombre"].ToString();
                    String udTotalesPedido = mySqlDataReader["udTotalesPedido"].ToString();
                    String nDevolucion = mySqlDataReader["nDevolucion"].ToString();

                    index = dgvInsertCamion.Rows.Add();

                    dgvInsertCamion.Rows[index].Cells["insertar_RMA"].Value = rma;
                    dgvInsertCamion.Rows[index].Cells["insertar_nDevolucion"].Value = nDevolucion;
                    dgvInsertCamion.Rows[index].Cells["insertar_cliente"].Value = cliente;
                    dgvInsertCamion.Rows[index].Cells["insertar_udAlbaran"].Value = udTotalesPedido;
                    dgvInsertCamion.Rows[index].Cells["numBultos_insertarCamion"].Value = 1;
                    dgvInsertCamion.Rows[index].Cells["insertar_llegada"].Value = "True";
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void desmarcarLlegadaRma(String rma)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            query = "DELETE FROM linea_camion WHERE rma = '" + rma + "' AND idCamion = '0'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void cargaInfoGeneralCamionDevolver(ComboBox cmbTransporte_camionDev, TextBox tbNCamion_camionDev, ComboBox cmbTipoPallet_camionDev)
        {
            cmbTransporte_camionDev.Items.Clear();
            cmbTipoPallet_camionDev.Items.Clear();

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT NOMBREEMPRESA FROM TRANSPORTE";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        String transporte = mySqlDataReader["NOMBREEMPRESA"].ToString();
                        cmbTransporte_camionDev.Items.Add(transporte);
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT NCamion FROM cabecera_camion ORDER BY idCamion DESC LIMIT 1";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    int camion = int.Parse(mySqlDataReader["NCamion"].ToString());
                    int ultCamion = camion + 1;
                    tbNCamion_camionDev.Text = ultCamion.ToString();
                }
                else
                {
                    tbNCamion_camionDev.Text = "1";
                }
                mySqlDataReader.Close();

                query = "SELECT nombrePallet FROM tipo_pallet WHERE tipoPallet = 'CamionDev'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        cmbTipoPallet_camionDev.Items.Add(mySqlDataReader["nombrePallet"]).ToString();
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception) 
            {
                MessageBox.Show("Ha ocurrido un error al cargar los datos iniciales. Por favor, contacte con FTP Computers.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        //Muestra la informacion de todos los pallets cerrados en el datagridview y rellena el combobox con todas las empresa de transporte y carga el numero del siguiente camión.
        public void rellenarCamionDevolver(DataGridView dgv, String whereQuery)
        {
            dgv.Rows.Clear();

            String idPallet = "", nombrePallet = "", tipoPallet = "";

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String limit = "";
                if(whereQuery == "")
                {
                    limit = " LIMIT 250";
                }

                query = "SELECT idPallet, nombrePallet, tipoPallet FROM pallets " +
                    "WHERE tipoPallet != 'Pre test' AND cerrado = 1 AND idPallet != '1' AND localizacion != 'Fuera de Monal'" + whereQuery + " " +
                    "ORDER BY idPallet DESC" + limit;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {
                        idPallet = mySqlDataReader["idPallet"].ToString();
                        nombrePallet = mySqlDataReader["nombrePallet"].ToString();
                        tipoPallet = mySqlDataReader["tipoPallet"].ToString();

                        index = dgv.Rows.Add();

                        dgv.Rows[index].Cells["idPallet_camionDev"].Value = idPallet;
                        dgv.Rows[index].Cells["nombrePallet_camionDev"].Value = nombrePallet;
                        dgv.Rows[index].Cells["tipoPallet_camionDev"].Value = tipoPallet;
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

        public void agregaPalletsCarritoCamionDev(DataGridView dgvCamionDev)
        {
            foreach(DataGridViewRow row in dgvCamionDev.Rows)
            {
                try
                {
                    if (row.Cells["seleccionar_camionDev"].Value.ToString() == "True")
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        query = "SELECT idPallet FROM camion_pallet WHERE idPallet = '" + row.Cells["idPallet_camionDev"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (!mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Close();

                            query = "INSERT INTO camion_pallet (idCamion, idPallet) " +
                            "VALUES (0, '" + row.Cells["idPallet_camionDev"].Value.ToString() + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                        else
                        {
                            mySqlDataReader.Close();
                        }
                    }
                }
                catch (NullReferenceException) { }
                finally
                {
                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                }
            }
        }

        public void cargaCarrito(DataGridView dgvCamionDev)
        {
            try
            {
                dgvCamionDev.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT pallets.idPallet, nombrePallet, tipoPallet FROM pallets " +
                    "INNER JOIN camion_pallet ON pallets.idPallet = camion_pallet.idPallet " +
                    "WHERE camion_pallet.idCamion = '0'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;

                    while (mySqlDataReader.Read())
                    {
                        index = dgvCamionDev.Rows.Add();
                        dgvCamionDev.Rows[index].Cells["idPallet_camionDev"].Value = mySqlDataReader["idPallet"].ToString();
                        dgvCamionDev.Rows[index].Cells["nombrePallet_camionDev"].Value = mySqlDataReader["nombrePallet"].ToString();
                        dgvCamionDev.Rows[index].Cells["tipoPallet_camionDev"].Value = mySqlDataReader["tipoPallet"].ToString();
                        dgvCamionDev.Rows[index].Cells["seleccionar_camionDev"].Value = true;
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception) 
            {
                MessageBox.Show("Ha ocurrido un error al cargar el carrito de pallets agregados a este camión. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void cargaNumCamion(TextBox tbNCamion, ComboBox cmb_transporte, TextBox tbEspecificaciones_insertarCamion)
        {
            String nombreEmpresa = cmb_transporte.Text;

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            query = "SELECT NCamion FROM cabecera_camion " +
                "INNER JOIN transporte ON cabecera_camion.idTransporte = transporte.idTransporte " +
                "WHERE transporte.idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + nombreEmpresa + "') " +
                "ORDER BY idCamion DESC LIMIT 1";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                int camion = int.Parse(mySqlDataReader["NCamion"].ToString());
                int ultCamion = camion + 1;
                tbNCamion.Text = ultCamion.ToString();
            }
            else
            {
                tbNCamion.Text = "1";
            }

            mySqlDataReader.Close();

            
            if(cmb_transporte.Text == "Especial")
            {
                tbEspecificaciones_insertarCamion.Visible = true;
            }
            else
            {
                tbEspecificaciones_insertarCamion.Visible = false;
            }
            

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void filtrarPorRmaCamionLlegada(DataGridView dgvInsertCamion, String whereQuery, Panel pnlAsignaRMA_insertarCamion)
        {
            String query = "";
            pnlAsignaRMA_insertarCamion.Visible = false;

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            //Comprobaremos de todos los RMA's los que están seleccionados para añadirlos al "carrito" (idCamion = 0)
            for (int i = 0; i < dgvInsertCamion.RowCount; i++)
            {
                try
                {
                    if (dgvInsertCamion.Rows[i].Cells["insertar_llegada"].Value.ToString() == "True")
                    {
                        query = "SELECT numEntrada, idCamion " +
                            "FROM linea_camion " +
                            "WHERE rma = '" + dgvInsertCamion.Rows[i].Cells["insertar_RMA"].Value.ToString() + "' " +
                            "ORDER BY numEntrada DESC LIMIT 1";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        int numEntrada = 0;
                        int idCamion = 1;
                            
                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString());
                            idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                        }
                        mySqlDataReader.Close();

                        if(idCamion != 0)
                        {
                            query = "INSERT INTO linea_camion (idCamion, rma, numBultos, numEntrada) " +
                            "VALUES (0, '" + dgvInsertCamion.Rows[i].Cells["insertar_RMA"].Value.ToString() + "', 1, '" + (numEntrada + 1) + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            query = "UPDATE cabeceras_rma SET estado = 'En camino' " +
                                "WHERE rma = '" + dgvInsertCamion.Rows[i].Cells["insertar_RMA"].Value.ToString() + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                    }
                }
                catch (NullReferenceException) { }
            }

            dgvInsertCamion.Rows.Clear();

            query = "SELECT rma, nombre, udTotalesPedido, nDevolucion, observaciones " +
            "FROM cabeceras_rma " +
            "INNER JOIN clientes " +
            "ON cabeceras_rma.idCliente = clientes.idCliente " +
            "WHERE 1=1 AND " + whereQuery + " " +
            "LIMIT 200";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                int index = 0;

                while (mySqlDataReader.Read())
                {
                    String rmaBuscado = mySqlDataReader["rma"].ToString();
                    String cliente = mySqlDataReader["nombre"].ToString();
                    String udTotalesPedido = mySqlDataReader["udTotalesPedido"].ToString();
                    String nDevolucion = mySqlDataReader["nDevolucion"].ToString();
                    String observaciones = mySqlDataReader["observaciones"].ToString();

                    index = dgvInsertCamion.Rows.Add();

                    dgvInsertCamion.Rows[index].Cells["insertar_RMA"].Value = rmaBuscado;
                    dgvInsertCamion.Rows[index].Cells["insertar_cliente"].Value = cliente;
                    dgvInsertCamion.Rows[index].Cells["insertar_udAlbaran"].Value = udTotalesPedido;
                    dgvInsertCamion.Rows[index].Cells["insertar_nDevolucion"].Value = nDevolucion;
                    dgvInsertCamion.Rows[index].Cells["numBultos_insertarCamion"].Value = 1;
                    dgvInsertCamion.Rows[index].Cells["observaciones_insertarCamion"].Value = observaciones;
                }

            }

            mySqlDataReader.Close();
        }

        public void readExcel(int idUsuario, TabControl pnlInsert, Label lblRespuesta_insertarRMAs)
        {
            pnlInsert.Cursor = Cursors.WaitCursor;
            //Ruta del fichero Excel
            String filePath = Directory.GetCurrentDirectory() + "\\excel\\export.xlsx";

            try
            {
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Ejemplos de acceso a datos
                        DataTable table = result.Tables[0];

                        int udTotalPedido = 0;
                        int udTotalAlbaran = 0;
                        int udTotalAnuladas = 0;
                        int error = 0;
                        int cont = 0, contRMAsInsertados = 0;
                        int numFilasTotales = (table.Rows.Count) - 1;
                        String nPedido = "", rmaSaltar = "";
                        DataRow rowSiguiente = null;

                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        foreach (DataRow row in table.Rows)     
                        {
                            if(row[0].ToString() != "Creado el" && row[0].ToString() != "")
                            {
                                String[] descripcion = row[6].ToString().Split(' ');
                                String nombre = row[6].ToString().Replace(descripcion[0] + " ", "");
                                nombre = nombre.Replace("'", " ");

                                String[] unidades = row[11].ToString().Split(',');
                                String[] unidadesAnuladas = row[14].ToString().Split(',');

                                //Comprobamos que el cliente exista en la BBDD, en caso de que no se insertará, si no luego, debido a los
                                //inner join no nos muestra ninguna línea de pedido.
                                query = "SELECT idCliente, idClienteGenerico, nombreGenerico FROM clientes where idCliente = '" + row[36].ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (!mySqlDataReader.HasRows)
                                {
                                    if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                                    String nombreCliente = row[37].ToString().Replace("'", " ");
                                    String nombreClienteGenerico = row[2].ToString().Replace("'", " ");

                                    query = "INSERT INTO clientes (idCliente, idClienteGenerico, referenciaCliente, nombre, nombreGenerico) VALUES " +
                                        "('" + row[36].ToString() + "','" + row[1].ToString() + "', '', '" + nombreCliente + "', '" + nombreClienteGenerico + "')";
                                    MySqlCommand mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlCommand2.ExecuteNonQuery();

                                    if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
                                }
                                else
                                {
                                    mySqlDataReader.Read();

                                    //if(mySqlDataReader["idClienteGenerico"].ToString() == "0" || mySqlDataReader["nombreGenerico"].ToString() == "")
                                    //{
                                        if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                                        String nombreCliente = row[37].ToString().Replace("'", " ");
                                        String nombreClienteGenerico = row[2].ToString().Replace("'", " ");

                                        query = "UPDATE clientes SET idClienteGenerico = '" + row[1].ToString() + "', " +
                                        "nombre = '" + nombreCliente + "', nombreGenerico = '" + nombreClienteGenerico + "'" +
                                        "WHERE idCliente = '" + row[36].ToString() + "'";
                                        MySqlCommand mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                        mySqlCommand2.ExecuteNonQuery();

                                        if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
                                    //}
                                }

                                mySqlDataReader.Close();

                                int unidadesPedido = 1;

                                try
                                {
                                    unidadesPedido = int.Parse(row[19].ToString());
                                }
                                catch (FormatException) {}
                                  
                                if(rmaSaltar == row[3].ToString())
                                {
                                    cont++;
                                    goto finBucleInsertRMAs;
                                }
                                else
                                {
                                    rmaSaltar = "";
                                }

                                query = "SELECT rma FROM cabeceras_rma WHERE rma = '" + row[3].ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Close();

                                    EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(row[3].ToString(), lblRespuesta_insertarRMAs);
                                    especificacionFamilia.ShowDialog();

                                    switch (lblRespuesta_insertarRMAs.Text)
                                    {
                                        case "1":
                                            break;
                                        case "2":
                                            rmaSaltar = row[3].ToString();
                                            lblRespuesta_insertarRMAs.Text = "Respuesta";
                                            cont++;
                                            goto finBucleInsertRMAs;
                                        case "3":
                                            MessageBox.Show("Proceso cancelado, RMA's insertados: " + contRMAsInsertados,
                                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            goto finInsertRMAs;
                                    }
                                }
                                else
                                {
                                    mySqlDataReader.Close();
                                }
                                
                                for (int i = 0; i < unidadesPedido; i++)
                                {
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

                                    query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, referencia, descripcion, mr, " +
                                            "alarma, facturado, motivoRechazo, udPedido, udAnuladas, udAlbaran, " +
                                            "codFamilia, subCodFamilia, descripcionMarca, codBarrasSeb) VALUES " +
                                            "('" + idArticulo + "', '" + row[3].ToString() + "', '" + row[3].ToString() + "', '" + row[5].ToString() + "', '" + descripcion[0] + "', '" + nombre + "', '" + row[8].ToString() + "', " +
                                            "'" + row[9].ToString() + "', '" + row[12].ToString() + "', '" + row[15].ToString() + "', '" + row[19].ToString() + "', '" + unidadesAnuladas[0] + "', '" + unidades[0] + "', " +
                                            "'" + row[22].ToString() + "', '" + row[28].ToString() + "', '" + row[30].ToString() + "', '" + row[35].ToString() + "')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                

                                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                                "VALUES('" + idUsuario + "', 'Insrertada lá información de la línea, Ref: " + descripcion[0] + ", CMMF: " + row[5].ToString() + " con " + row[19].ToString() + " ud, perteneciente al RMA " + row[3].ToString() + " a través de la query', '" + DateTime.Now + "', 'Oficina')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                udTotalPedido += unidadesPedido;
                                udTotalAlbaran += int.Parse(unidades[0]);
                                udTotalAnuladas += int.Parse(unidadesAnuladas[0]);

                                //Realizo el insert si es el último RMA del excel y estamos en la última linea
                                if ((cont + 2) <= numFilasTotales)
                                {
                                    rowSiguiente = table.Rows[(cont + 2)];
                                }
                                else
                                {
                                    query = "SELECT rma FROM cabeceras_rma WHERE rma = '" + row[3].ToString() + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlDataReader = mySqlCommand.ExecuteReader();

                                    if (!mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Close();

                                        query = "INSERT INTO cabeceras_rma (rma, nDevolucion, idCliente, estado, estadoBulto, creadoEl, " +
                                        "numPedido, fechaEntrega, udTotalesPedido, udTotalesAnuladas, udTotalesAlbaran, " +
                                        "civt, moPed) VALUES " +
                                        "('" + row[3].ToString() + "', '" + row[4].ToString() + "', '" + row[1].ToString() + "', 'En proceso', '', STR_TO_DATE('" + row[0].ToString() + "', '%d/%m/%Y'), " +
                                        "'" + row[3].ToString() + "', STR_TO_DATE('" + row[16].ToString() + "', '%d/%m/%Y'), '" + udTotalPedido + "', '" + udTotalAnuladas + "', '" + udTotalAlbaran + "', " +
                                        "'" + row[18].ToString() + "', '" + row[25].ToString() + "')";
                                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                                        mySqlCommand.ExecuteNonQuery();
                                        contRMAsInsertados++;
                                    }
                                    else
                                    {
                                        mySqlDataReader.Close();
                                    }

                                    udTotalPedido = 0;
                                    udTotalAnuladas = 0;
                                    udTotalAlbaran = 0;
                                }

                                nPedido = row[3].ToString();

                                if (nPedido != rowSiguiente[3].ToString())
                                {
                                    query = "SELECT rma FROM cabeceras_rma WHERE rma = '" + row[3].ToString() + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlDataReader = mySqlCommand.ExecuteReader();

                                    if (!mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Close();

                                        query = "INSERT INTO cabeceras_rma (rma, nDevolucion, idCliente, estado, estadoBulto, creadoEl, " +
                                        "numPedido, fechaEntrega, udTotalesPedido, udTotalesAnuladas, udTotalesAlbaran, " +
                                        "civt, moPed) VALUES " +
                                        "('" + row[3].ToString() + "', '" + row[4].ToString() + "', '" + row[36].ToString() + "', 'En proceso', '', STR_TO_DATE('" + row[0].ToString() + "', '%d/%m/%Y'), " +
                                        "'" + row[3].ToString() + "', STR_TO_DATE('" + row[16].ToString() + "', '%d/%m/%Y'), '" + udTotalPedido + "', '" + udTotalAnuladas + "', '" + udTotalAlbaran + "', " +
                                        "'" + row[18].ToString() + "', '" + row[25].ToString() + "')";
                                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                                        mySqlCommand.ExecuteNonQuery();
                                        contRMAsInsertados++;
                                    }
                                    else
                                    {
                                        mySqlDataReader.Close();
                                    }

                                    udTotalPedido = 0;
                                    udTotalAnuladas = 0;
                                    udTotalAlbaran = 0;
                                }
                                cont++;
                            }
                            finBucleInsertRMAs:
                            //Me obliga a poner algo :')
                            int algo = 0; algo++;
                        }                   
                        
                        if(error == 0)
                        {
                            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                            DateTime ahora = DateTime.Now;

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                            "VALUES('" + idUsuario + "', 'Inserción de la información de los pedidos', '" + ahora + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            MessageBox.Show("Pedidos introducidos con éxito.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show("Ha ocurrido un error al insertar los datos leídos del fichero. Por favor, contacte con FTP Computers",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }

                        finInsertRMAs:
                        if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                        pnlInsert.Cursor = Cursors.Default;
                    }
                }
            }
            catch (System.IO.FileNotFoundException)
            {
                MessageBox.Show("No se encuentra el excel en la ubicación correspondiente.\n File Path:" + filePath,
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (System.IO.IOException)
            {
                MessageBox.Show("El fichero de inserción actualmente está en uso, cierrelo antes de realizar la función. File Path: " + filePath,
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
