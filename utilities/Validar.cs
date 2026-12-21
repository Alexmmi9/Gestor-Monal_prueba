using Gestor_Monal.controller;
using Gestor_Monal_prueba.controller;
using MySql.Data.MySqlClient;
using System;
using System.Drawing;
using System.Windows.Forms;

namespace Gestor_Monal_prueba.utilities
{
    class Validar
    {

        //Variables de conexion.
        private MySqlConnection mySqlConection = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;
        private MySqlDataReader mySqlDataReader;

        String query;

        //Rellena el combobox con los camiones que van a llegar ese mismo dia.
        public void cargaComboBoxValidar(ComboBox cmbNumCamion_validar)
        {
            String camionAntiguo = "";

            if (cmbNumCamion_validar.Text != "")
            {
                camionAntiguo = cmbNumCamion_validar.Text;
            }

            try
            {
                cmbNumCamion_validar.Items.Clear();

                cmbNumCamion_validar.Items.Add("");

                String fechaHoy = DateTime.Now.ToString("yyyy-MM-dd");

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT NCamion, nombreEmpresa " +
                    "FROM cabecera_camion " +
                    "INNER JOIN transporte ON cabecera_camion.idTransporte = transporte.idTransporte " +
                    "WHERE validado = 0 AND tipoCamion = 'Llegada'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        String nCamion = mySqlDataReader["NCamion"].ToString();
                        String nombreEmpresa = mySqlDataReader["nombreEmpresa"].ToString();
                        cmbNumCamion_validar.Items.Add((nombreEmpresa + "-" + nCamion));
                    }
                }
                mySqlDataReader.Close();

                cmbNumCamion_validar.SelectedItem = camionAntiguo.ToString();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar el ComboBox de números de camiones. Por favor, contacte con FTP Computers",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            
        }

        //Rellena el dgv con el camion introducido en el combobox
        public void rellenarDataGridView(ComboBox cmbNumCamion_validar, DataGridView dgv_validar, Label lbl_fecha, Label lbl_cliente)
        {
            try
            {
                dgv_validar.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                int nCamion = 0;
                String transporte = "";

                try
                {
                    nCamion = int.Parse(cmbNumCamion_validar.Text.Split('-')[1]);
                    transporte = cmbNumCamion_validar.Text.Split('-')[0];
                }
                catch(IndexOutOfRangeException)
                {
                    lbl_fecha.Text = "";
                }
                
                query = "SELECT cabeceras_rma.nDevolucion, cabeceras_rma.rma, cabeceras_rma.estadoBulto, transporte.nombreEmpresa, cabecera_camion.fechaEntrega, clientes.nombre, cabeceras_rma.udTotalesPedido " +
                        "FROM transporte " +
                        "INNER JOIN cabecera_camion " +
                        "ON transporte.idTransporte = cabecera_camion.idTransporte " +
                        "INNER JOIN linea_camion " +
                        "ON cabecera_camion.idCamion = linea_camion.idCamion " +
                        "INNER JOIN cabeceras_rma " +
                        "ON linea_camion.rma = cabeceras_rma.rma " +
                        "INNER JOIN clientes " +
                        "ON cabeceras_rma.idCliente = clientes.idCliente " +
                        "WHERE cabecera_camion.idCamion = (SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + nCamion + "' " +
                        "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + transporte + "') " +
                        "AND fechaEntrega LIKE '%" + DateTime.Today.ToString("yyyy") + "%') " +
                        "AND estado = 'En camino' GROUP BY rma ORDER BY numPedido ASC";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    int contador = 0;

                    while (mySqlDataReader.Read())
                    {

                        String numPedido = mySqlDataReader["nDevolucion"].ToString();
                        String rma = mySqlDataReader["rma"].ToString();
                        String nombre = mySqlDataReader["nombre"].ToString();
                        int udTotalesPedido = int.Parse(mySqlDataReader["udTotalesPedido"].ToString());
                        String estadoBulto = mySqlDataReader["estadoBulto"].ToString();

                        //Crea las nuevas lineas (rows) del datagrid dinamicamente.
                        index = dgv_validar.Rows.Add();

                        dgv_validar.Rows[index].Cells["validar_numPedido"].Value = numPedido;
                        dgv_validar.Rows[index].Cells["validar_rma"].Value = rma;
                        dgv_validar.Rows[index].Cells["validar_nombre"].Value = nombre;
                        dgv_validar.Rows[index].Cells["validar_udTotalesAlbaran"].Value = udTotalesPedido;

                        dgv_validar.Rows[index].Cells["validar_estado"].Style.BackColor = Color.FromArgb(255, 200, 230, 201);

                        //Comprueba que solo guarde el nombre del cliente y la fecha de entrega una vez y lo muestre en las labels
                        if (contador == 0)
                        {
                            String nombreEmpresa = mySqlDataReader["nombreEmpresa"].ToString();
                            String fechaEntrega = mySqlDataReader["fechaEntrega"].ToString();

                            lbl_cliente.Text = nombreEmpresa;
                            lbl_fecha.Text = fechaEntrega.Substring(0, 10);
                        }

                        //Si está introducido como 'manual significa que ha añadido las líneas como incidencia manualmente, por lo tanto cambiamos el color del fondo para notificar al usuario
                        if (estadoBulto == "Manual")
                        {
                            foreach (DataGridViewCell cell in dgv_validar.Rows[index].Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(255, 210, 180, 222);
                                cell.Style.SelectionBackColor = Color.FromArgb(255, 165, 105, 189);
                            }
                        }

                        contador++;
                    }
                }
                mySqlDataReader.Close();
            }
            catch(Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar los datos del camión seleccionado. Por favor, contacte con FTP Computers",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void buscaRMA(DataGridView dgvValidar, TextBox tbBuscar, String celdaBusqueda)
        {
            for (int i = 0; i < dgvValidar.RowCount; i++)
            {
                if (dgvValidar.Rows[i].Cells[celdaBusqueda].Value.ToString().Contains(tbBuscar.Text))
                {
                    DataGridViewRow row = dgvValidar.Rows[i];
                    dgvValidar.Rows.RemoveAt(i);
                    dgvValidar.Rows.Insert(0, row);
                    dgvValidar.Rows[0].Selected = true;
                }
            }
        }

        public void validarLineaCamion(DataGridView dgv_validar, ComboBox cmbNumCamion_validar, int idUsuario)
        {
            int error = 0, bultosTotales = 0;
            String numeroPallet = "";

            //Comprobamos primero que de las líneas seleccionadas haya introducido todos los datos correctos
            if (dgv_validar.SelectedRows.Count == 0)
            {
                error = 4; goto finValidarLinea;
            }

            try
            {
                numeroPallet = dgv_validar.SelectedRows[0].Cells["validar_numPallet"].Value.ToString();

                foreach (DataGridViewRow row in dgv_validar.SelectedRows)
                {
                    if (row.Cells["validar_numPallet"].Value.ToString() == "") { }

                    if (row.Cells["validar_numPallet"].Value.ToString() != numeroPallet)
                    {
                        error = 3; goto finValidarLinea;
                    }

                    try
                    {
                        //Compruebo que si me introduce bultos cumpla el formato correcto
                        //1. Si me pone más especificaciones a parte de los bultos, que me lo separe con un espacio
                        //2. Me haya introducido correctamente los bultos, poniéndolos así: 14b, 2b, 1p, 11p, etc.
                        String bultos = row.Cells["validar_bultos"].Value.ToString();
                        if (bultos != "")
                        {
                            int hasta = 0;

                            if (bultos.Length == 2)
                            {
                                hasta = 2;
                            }
                            else
                            {
                                hasta = 3;
                            }

                            if (bultos.Length > 3 && !bultos.Substring(2, 2).Contains(" "))
                            {
                                error = 5; goto finValidarLinea;
                            }
                            else if (!bultos.Substring(0, hasta).Contains("p") &&
                            !bultos.Substring(0, hasta).Contains("P") &&
                            !bultos.Substring(0, hasta).Contains("b") &&
                            !bultos.Substring(0, hasta).Contains("B"))
                            {
                                error = 6; goto finValidarLinea;
                            }
                        }
                    }
                    catch (NullReferenceException) { }
                }
            }
            catch (NullReferenceException)
            {
                error = 1; goto finValidarLinea;
            }

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                int idCamion = 0; String fechaEntrega = "";

                if (cmbNumCamion_validar.Text != "")
                {
                    query = "SELECT idCamion, fechaEntrega FROM cabecera_camion WHERE idCamion = (SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + cmbNumCamion_validar.Text.Split('-')[1] + "' " +
                   "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbNumCamion_validar.Text.Split('-')[0] + "') " +
                   "AND fechaEntrega LIKE '" + DateTime.Today.ToString("yyyy") + "%')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                        fechaEntrega = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                        fechaEntrega = fechaEntrega.Split('/')[2] + "-" + fechaEntrega.Split('/')[1] + "-" + fechaEntrega.Split('/')[0];
                    }
                    mySqlDataReader.Close();
                }

                //Recorremos de nuevo todas las líneas seleccionadas para ir insertando los pallets
                foreach (DataGridViewRow row in dgv_validar.SelectedRows)
                {
                    String rma = row.Cells["validar_rma"].Value.ToString();

                    if(idCamion == 0)
                    {
                        query = "SELECT numEntradas AS numEntrada FROM cabeceras_rma WHERE rma = '" + rma + "'";
                    }
                    else
                    {
                        query = "SELECT numEntrada FROM linea_camion WHERE rma = '" + rma + "' AND idCamion = '" + idCamion + "'";
                    }

                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    int numEntrada = 0;

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString());
                    }
                    mySqlDataReader.Close();

                    //Sacamos el último id del pallet
                    query = "SELECT idPallet FROM pallets ORDER BY idPallet DESC LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    String idPallet = "", nombrePallet = "";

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

                    //Sacamos el último nombre del pallet de tipo Pre test
                    query = "SELECT nombrePallet FROM pallets WHERE tipoPallet = 'Pre test' ORDER BY idPallet DESC LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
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

                    Boolean rmaValidado = false;

                    query = "SELECT idPallet, bultos FROM pallet_lote WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    String bultosQuery = "";

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        bultosQuery = mySqlDataReader["bultos"].ToString();
                        rmaValidado = true;
                    }
                    mySqlDataReader.Close();

                    if (!rmaValidado)
                    {
                        //Creamos un pallet de tipo pre test que llevara asignados todos los lotes validados.
                        query = "INSERT INTO PALLETS (idPallet, nombrePallet, localizacion, tipoPallet) VALUES ('" + idPallet + "', '" + nombrePallet + "', 'Almacen interior', 'Pre test')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }

                    //Comprobamos el color, y dependiendo del color en el que se encuentre se le asigna en que estado se encuentra.
                    String estadoBulto = "";
                    if (row.Cells["validar_estado"].Style.BackColor == Color.FromArgb(255, 200, 230, 201))
                    {
                        estadoBulto = "Perfecto";
                    }
                    else if (row.Cells["validar_estado"].Style.BackColor == Color.FromArgb(255, 255, 224, 178))
                    {
                        estadoBulto = "Manipulado";
                    }
                    else
                    {
                        estadoBulto = "Mal";
                    }

                    String bultos = row.Cells["validar_bultos"].Value.ToString();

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
                            bultosTotales = int.Parse(bultos.Split(' ')[0].Substring(0, 2));
                        }
                        else
                        {
                            bultosTotales = int.Parse(bultos.Split(' ')[0].Substring(0, 1));
                        }
                    }

                    Boolean validarCorrecto = true;

                    //Si se trata de una segunda entrada realizaremos las operaciones necesarias
                    if (numEntrada > 1)
                    {
                        String camion = "Agencia";
                        if (cmbNumCamion_validar.Text != "")
                        {
                            camion = cmbNumCamion_validar.Text.Split('-')[1] + ". " + cmbNumCamion_validar.Text.Split('-')[0];
                        }

                        query = "UPDATE entradas SET numCamion = '" + camion + "', informacion = '" + row.Cells["validar_numPallet"].Value.ToString() + ": " + row.Cells["validar_bultos"].Value.ToString() + "'" +
                            "WHERE rma = '" + rma + "' AND numEntrada = '" + numEntrada + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                        
                    }

                    if (validarCorrecto == true)
                    {
                        //Actualizamos la cabecera para establecer que el pedido ya se encuentra en el almacén
                        if (numEntrada > 1)
                        {
                            query = "UPDATE cabeceras_rma SET estado = 'En almacen' WHERE rma = '" + rma + "'";
                        }
                        else
                        {
                            if (cmbNumCamion_validar.Text == "")
                            {
                                query = "UPDATE cabeceras_rma SET estado = 'En almacen', estadoBulto = '" + estadoBulto + "' WHERE rma = '" + rma + "'";
                            }
                            else
                            {
                                query = "UPDATE cabeceras_rma SET estado = 'En almacen', estadoBulto = '" + estadoBulto + "', fechaEntrega = '" + fechaEntrega + "' WHERE rma = '" + rma + "'";
                            }
                        }

                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        String agencia = "No";

                        if (cmbNumCamion_validar.Text == "")
                        {
                            agencia = "Si";
                        }

                        if (!rmaValidado)
                        {
                            String numero_pallet = row.Cells["validar_numPallet"].Value.ToString();

                            //Si rmaValidado es false significa que es la primera vez que se valida este RMA, por lo tanto creo la relación entre el pallet y el RMA
                            query = "INSERT INTO pallet_lote (rma, idPallet, numero_pallet, bultos, Agencia) VALUES ('" + rma + "', '" + idPallet + "', '" + numero_pallet + "', '" + bultos + "', '" + agencia + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }

                        //Esto solo lo haremos si no viene por agencia, debido a que por agencia no habría que hacer un update de ningún camión
                        if (agencia == "No")
                        {
                            //Cogemos el último idCamion que nos sale por si el mismo rma se ha asociado a dos camiones (raro, pero puede pasar)
                            query = "UPDATE cabecera_camion SET bultosTotales = (bultosTotales + " + bultosTotales + ") WHERE idCamion = '" + idCamion + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }

                        if (cmbNumCamion_validar.Text != "")
                        {
                            //Actualizamos por si el RMA existe en la tabla hoja_ruta_especiales para que luego el identificador no vuelva a salir.
                            query = "UPDATE hoja_ruta_especiales SET idCamion = '" + idCamion + "' WHERE rma = '" + rma + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                           "VALUES('" + idUsuario + "', 'Validado el RMA: " + rma + " con número de entrada: " + numEntrada + " con la opción de validar líneas ";

                        if (cmbNumCamion_validar.Text == "")
                        {
                            query += "que viene por agencia ";
                        }
                        else
                        {
                            query += "perteneciente al camion: " + cmbNumCamion_validar.Text + " ";
                        }

                        query += "con la información número pallet: " + row.Cells["validar_numPallet"].Value.ToString() + " y bultos: " +
                                row.Cells["validar_bultos"].Value.ToString() + "', '" + DateTime.Now + "', 'Almacen')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        dgv_validar.Rows.RemoveAt(row.Index);
                    }
                }

                if (dgv_validar.RowCount == 0)
                {
                    cmbNumCamion_validar.Text = "";
                    cmbNumCamion_validar.Enabled = true;
                }
            }

            catch (Exception ex)
            {
                error = 2;
                MessageBox.Show("Ha ocurrido un error inesperado al validar esta línea. Por favor contacte con FTP Computers.\n\nError: " + ex.Message,
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }

            finValidarLinea:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Es necesario especificar el nombre del pallet para validarlo.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    break;
                case 3:
                    MessageBox.Show("Estás intentando validar más de un pallet al mismo tiempo, por favor, no seleccione más de un pallet.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 4:
                    MessageBox.Show("Debe de seleccionar una línea.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 5:
                    MessageBox.Show("Si vas a introducir información adicional en los bultos deja un espacio entre medias:\n" +
                                "4b 89-91, 15b Informacion, etc.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 6:
                    MessageBox.Show("El formato introducido de bultos es incorrecto, por favor, introduzca el siguiente formato:\n" +
                        "4b, 15b, 1p, 12p.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 0:
                    MessageBox.Show("Linea validada correctamente.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
            }
        }

        public void validarLinea(DataGridView dgv_validar, ComboBox cmbNumCamion_validar, int idUsuario)
        {
            int error = 0, bultosTotales = 0;
            String numeroPallet = "";

            //Comprobamos primero que de las líneas seleccionadas haya introducido todos los datos correctos
            if (dgv_validar.SelectedRows.Count == 0)
            {
                error = 4; goto finValidarLinea;
            }

            try
            {
                numeroPallet = dgv_validar.SelectedRows[0].Cells["validar_numPallet"].Value.ToString();
            
                foreach (DataGridViewRow row in dgv_validar.SelectedRows)
                {
                    if (row.Cells["validar_numPallet"].Value.ToString() == ""){}

                    if (row.Cells["validar_numPallet"].Value.ToString() != numeroPallet)
                    {
                        error = 3; goto finValidarLinea;
                    }

                    try
                    {
                        //Compruebo que si me introduce bultos cumpla el formato correcto
                        //1. Si me pone más especificaciones a parte de los bultos, que me lo separe con un espacio
                        //2. Me haya introducido correctamente los bultos, poniéndolos así: 14b, 2b, 1p, 11p, etc.
                        String bultos = row.Cells["validar_bultos"].Value.ToString();
                        if (bultos != "")
                        {
                            int hasta = 0;

                            if (bultos.Length == 2)
                            {
                                hasta = 2;
                            }
                            else
                            {
                                hasta = 3;
                            }

                            if (bultos.Length > 3 && !bultos.Substring(2, 2).Contains(" "))
                            {
                                error = 5; goto finValidarLinea;
                            }
                            else if (!bultos.Substring(0, hasta).Contains("p") &&
                            !bultos.Substring(0, hasta).Contains("P") &&
                            !bultos.Substring(0, hasta).Contains("b") &&
                            !bultos.Substring(0, hasta).Contains("B"))
                            {
                                error = 6; goto finValidarLinea;
                            }
                        }
                    }
                    catch (NullReferenceException) { }
                }
            }
            catch (NullReferenceException) 
            {
                error = 1; goto finValidarLinea;
            }
            
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                int idCamion = 0; String fechaEntrega = "";

                if (cmbNumCamion_validar.Text != "")
                {
                    query = "SELECT idCamion, fechaEntrega FROM cabecera_camion WHERE idCamion = (SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + cmbNumCamion_validar.Text.Split('-')[1] + "' " +
                   "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbNumCamion_validar.Text.Split('-')[0] + "') " +
                   "AND fechaEntrega LIKE '" + DateTime.Today.ToString("yyyy") + "%')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                        fechaEntrega = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                        fechaEntrega = fechaEntrega.Split('/')[2] + "-" + fechaEntrega.Split('/')[1] + "-" + fechaEntrega.Split('/')[0];
                    }
                    mySqlDataReader.Close();
                }

                //Recorremos de nuevo todas las líneas seleccionadas para ir insertando los pallets
                foreach (DataGridViewRow row in dgv_validar.SelectedRows)
                {
                    String rma = row.Cells["validar_rma"].Value.ToString();

                    //Comprobamos si se ha validado anteriormente el RMA para saber si se trata o no de una segunda entrada
                    query = "SELECT numEntrada FROM lineas_rma WHERE rma = '" + rma + "' AND idCamion = ";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    int numEntrada = 0;

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        numEntrada = int.Parse(mySqlDataReader["numEntradas"].ToString());
                    }
                    mySqlDataReader.Close();

                    //Sacamos el último id del pallet
                    query = "SELECT idPallet FROM pallets ORDER BY idPallet DESC LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    String idPallet = "", nombrePallet = "";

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

                    //Sacamos el último nombre del pallet de tipo Pre test
                    query = "SELECT nombrePallet FROM pallets WHERE tipoPallet = 'Pre test' ORDER BY idPallet DESC LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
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

                    Boolean rmaValidado = false;

                    query = "SELECT idPallet, bultos FROM pallet_lote WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    String bultosQuery = "";

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        bultosQuery = mySqlDataReader["bultos"].ToString();
                        rmaValidado = true;
                    }
                    mySqlDataReader.Close();

                    if (!rmaValidado)
                    {
                        //Creamos un pallet de tipo pre test que llevara asignados todos los lotes validados.
                        query = "INSERT INTO PALLETS (idPallet, nombrePallet, localizacion, tipoPallet) VALUES ('" + idPallet + "', '" + nombrePallet + "', 'Almacen interior', 'Pre test')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }

                    //Comprobamos el color, y dependiendo del color en el que se encuentre se le asigna en que estado se encuentra.
                    String estadoBulto = "";
                    if (row.Cells["validar_estado"].Style.BackColor == Color.FromArgb(255, 200, 230, 201))
                    {
                        estadoBulto = "Perfecto";
                    }
                    else if (row.Cells["validar_estado"].Style.BackColor == Color.FromArgb(255, 255, 224, 178))
                    {
                        estadoBulto = "Manipulado";
                    }
                    else
                    {
                        estadoBulto = "Mal";
                    }

                    String bultos = row.Cells["validar_bultos"].Value.ToString();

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
                            bultosTotales = int.Parse(bultos.Split(' ')[0].Substring(0, 2));
                        }
                        else
                        {
                            bultosTotales = int.Parse(bultos.Split(' ')[0].Substring(0, 1));
                        }
                    }


                    Boolean validarCorrecto = true;

                    //Si se trata de una segunda entrada realizaremos las operaciones necesarias
                    if (numEntrada > 1)
                    {
                        validarCorrecto = false;
                        DialogResult confirm = DialogResult.No;

                        //String listaEntradas = "1. " + primeraFechaEntrega + "\n", ultimaEntrada = "";

                        query = "SELECT numEntrada, fecha FROM entradas WHERE rma = '" + rma + "' ORDER BY numEntrada DESC LIMIT 1";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            /*
                            while (mySqlDataReader.Read())
                            {
                                listaEntradas += mySqlDataReader["numEntrada"].ToString() + ". " + mySqlDataReader["fecha"].ToString().Substring(0, 10) + "\n";
                                ultimaEntrada = mySqlDataReader["numEntrada"].ToString() + ". " + mySqlDataReader["fecha"].ToString().Substring(0, 10) + "\n";
                            }
                            */

                            mySqlDataReader.Read();

                            confirm = MessageBox.Show("El RMA " + rma + " tiene más de una entrada.\nVas a validar la entrada número : " + (numEntrada) + "\n\n¿Estás seguro?",
                                   "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                        }
                        mySqlDataReader.Close();

                        /*
                        listaEntradas = listaEntradas.Replace(ultimaEntrada, "");

                        
                        DialogResult confirm = MessageBox.Show("El RMA " + rma + " tiene " + (numEntradas - 1) + " entrada/s reigstrada/s:\n\n" + listaEntradas + " \n¿Deseas marcar una nueva entrada?",
                                   "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                        */

                        if (confirm == DialogResult.Yes)
                        {
                            validarCorrecto = true;

                            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                            "VALUES('" + idUsuario + "', 'Marcada una nueva entrada, la número: " + numEntrada + ", para el RMA " + rma + "', '" + DateTime.Now + "', 'Almacen')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();

                            String camion = "Agencia";
                            if (cmbNumCamion_validar.Text != "")
                            {
                                camion = cmbNumCamion_validar.Text.Split('-')[1] + ". " + cmbNumCamion_validar.Text.Split('-')[0];
                            }

                            query = "UPDATE entradas SET numCamion = '" + camion + "', informacion = '" + row.Cells["validar_numPallet"].Value.ToString() + ": " + row.Cells["validar_bultos"].Value.ToString() + "'" +
                                "WHERE rma = '" + rma + "' AND numEntrada = '" + numEntrada + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                        else
                        {
                            error = -1;
                        }
                    }

                    if(validarCorrecto == true)
                    {
                        //Actualizamos la cabecera para establecer que el pedido ya se encuentra en el almacén
                        if (numEntrada > 1)
                        {
                            query = "UPDATE cabeceras_rma SET estado = 'En almacen' WHERE rma = '" + rma + "'";
                        }
                        else if (fechaEntrega != "") 
                        {
                            query = "UPDATE cabeceras_rma SET estado = 'En almacen', estadoBulto = '" + estadoBulto + "', fechaEntrega = '" + fechaEntrega + "' WHERE rma = '" + rma + "'";
                        }
                        else
                        {
                            query = "UPDATE cabeceras_rma SET estado = 'En almacen', estadoBulto = '" + estadoBulto + "' WHERE rma = '" + rma + "'";
                        }
                        
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        String agencia = "No";

                        if (cmbNumCamion_validar.Text == "")
                        {
                            agencia = "Si";
                        }

                        if (!rmaValidado)
                        {
                            String numero_pallet = row.Cells["validar_numPallet"].Value.ToString();

                            //Si rmaValidado es false significa que es la primera vez que se valida este RMA, por lo tanto creo la relación entre el pallet y el RMA
                            query = "INSERT INTO pallet_lote (rma, idPallet, numero_pallet, bultos, Agencia) VALUES ('" + rma + "', '" + idPallet + "', '" + numero_pallet + "', '" + bultos + "', '" + agencia + "')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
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
                            mySqlCommand = new MySqlCommand(query, mySqlConection);

                            mySqlCommand.ExecuteNonQuery();
                            */
                        }

                        //Esto solo lo haremos si no viene por agencia, debido a que por agencia no habría que hacer un update de ningún camión
                        if (agencia == "No")
                        {
                            //Cogemos el último idCamion que nos sale por si el mismo rma se ha asociado a dos camiones (raro, pero puede pasar)
                            query = "UPDATE cabecera_camion SET bultosTotales = (bultosTotales + " + bultosTotales + ") WHERE idCamion = (SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + cmbNumCamion_validar.Text.Split('-')[1] + "' " +
                                "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbNumCamion_validar.Text.Split('-')[0] + "') " +
                                "AND fechaEntrega LIKE '" + DateTime.Today.ToString("yyyy") + "%')";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }

                        if (cmbNumCamion_validar.Text != "")
                        {
                            //Actualizamos por si el RMA existe en la tabla hoja_ruta_especiales para que luego el identificador no vuelva a salir.
                            query = "UPDATE hoja_ruta_especiales SET idCamion = (SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + cmbNumCamion_validar.Text.Split('-')[1] + "' " +
                                "AND idTransporte = (SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbNumCamion_validar.Text.Split('-')[0] + "') " +
                                "AND fechaEntrega LIKE '%" + DateTime.Today.ToString("yyyy") + "%') WHERE rma = '" + rma + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                           "VALUES('" + idUsuario + "', 'Validado el RMA: " + rma + " con la opción de validar líneas ";

                        if (cmbNumCamion_validar.Text == "")
                        {
                            query += "que viene por agencia ";
                        }
                        else
                        {
                            query += "perteneciente al camion: " + cmbNumCamion_validar.Text + " ";
                        }

                        query += "con la información número pallet: " + row.Cells["validar_numPallet"].Value.ToString() + " y bultos: " +
                                row.Cells["validar_bultos"].Value.ToString() + "', '" + DateTime.Now + "', 'Almacen')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        dgv_validar.Rows.RemoveAt(row.Index);
                    }
                }

                if (dgv_validar.RowCount == 0)
                {
                    cmbNumCamion_validar.Text = "";
                    cmbNumCamion_validar.Enabled = true;
                }
            }
            
            catch (Exception ex)
            {
                error = 2;
                MessageBox.Show("Ha ocurrido un error inesperado al validar esta línea. Por favor contacte con FTP Computers.\n\nError: " + ex.Message,
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            
            finValidarLinea:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Es necesario especificar el nombre del pallet para validarlo.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    break;
                case 3:
                    MessageBox.Show("Estás intentando validar más de un pallet al mismo tiempo, por favor, no seleccione más de un pallet.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 4:
                    MessageBox.Show("Debe de seleccionar una línea.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 5:
                    MessageBox.Show("Si vas a introducir información adicional en los bultos deja un espacio entre medias:\n" +
                                "4b 89-91, 15b Informacion, etc.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 6:
                    MessageBox.Show("El formato introducido de bultos es incorrecto, por favor, introduzca el siguiente formato:\n" +
                        "4b, 15b, 1p, 12p.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    break;
                case 0:
                    MessageBox.Show("Linea validada correctamente.",
                                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
            }
        }

        public void cerrarCamionDefinitivamente(DataGridView dgvValidar, int idUsuario, ComboBox cmbNumCamion_validar, Label lbl_empresa_transporte, Label lbl_fecha_llegada)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                foreach (DataGridViewRow row in dgvValidar.Rows)
                {
                    try
                    {
                        if (row.Cells["validar_confirmar"].Value.ToString() == "True"){}
                    }
                    catch (NullReferenceException)
                    {
                        query = "SELECT COUNT(*) AS totalEntradas FROM linea_camion " +
                            "WHERE rma = '" + row.Cells["validar_rma"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        int totalEntradas = 1;

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            totalEntradas = int.Parse(mySqlDataReader["totalEntradas"].ToString());
                        }
                        mySqlDataReader.Close();

                        query = "UPDATE cabeceras_rma SET estado = 'En proceso' WHERE rma = '" + row.Cells["validar_rma"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        //Eliminamos también la línea porque si no no podrá añadirse a otro camión
                        query = "DELETE FROM linea_camion WHERE rma = '" + row.Cells["validar_rma"].Value.ToString() + "' " +
                            "AND numEntrada = '" + totalEntradas + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                           "VALUES('" + idUsuario + "', 'Marcado como que no ha llegado y devuelto a \"En proceso\" el RMA: " + row.Cells["validar_rma"].Value.ToString() + 
                           " con la opción de cerrar camion, perteneciente al camion: " + cmbNumCamion_validar.Text + "', '" + DateTime.Now + "', 'Almacen')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                }

                //Cogemos el último idCamion que nos sale por si el mismo rma se ha asociado a dos camiones (raro, pero puede pasar)
                query = "UPDATE cabecera_camion SET validado = 1 WHERE idCamion = " +
                    "(SELECT idCamion FROM cabecera_camion WHERE NCamion = '" + cmbNumCamion_validar.Text.Split('-')[1] + "' AND idTransporte = " +
                    "(SELECT idTransporte FROM transporte WHERE nombreEmpresa = '" + cmbNumCamion_validar.Text.Split('-')[0] + "') AND fechaEntrega LIKE " +
                    "'" + DateTime.Today.ToString("yyyy") + "%')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) " +
                       "VALUES('" + idUsuario + "', 'Cerrado el camion con el numero de camion: " + cmbNumCamion_validar.Text + "', '" + DateTime.Now + "', 'Almacen')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                MessageBox.Show("Camión cerrado correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                cargaComboBoxValidar(cmbNumCamion_validar);
                dgvValidar.Rows.Clear();
                lbl_empresa_transporte.Text = "";
                lbl_fecha_llegada.Text = "";
                cmbNumCamion_validar.Text = "";
                cmbNumCamion_validar.Enabled = true;
                cmbNumCamion_validar.DropDownStyle = ComboBoxStyle.DropDownList;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un problema inesperado al cerrar el camión. Por favor contacte con FTP Computers",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        //____________________________________________________________GESTIÓN CAMIONES DE SALIDA______________________________________________________________________

        public void cargaCamionesSalidaEnFormacion(DataGridView dgvCamionesSalidaAlmacen)
        {
            try
            {
                dgvCamionesSalidaAlmacen.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT idCamion, NCamion, nombreCamion, fechaCreacion, tipoEnvio, cerrado " +
                    "FROM cabecera_camion WHERE tipoCamion = 'Salida' AND cerrado != 'Si'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                int index = 0;

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        index = dgvCamionesSalidaAlmacen.Rows.Add();

                        dgvCamionesSalidaAlmacen.Rows[index].Cells["idCamion_camionSalida"].Value = mySqlDataReader["idCamion"].ToString();
                        dgvCamionesSalidaAlmacen.Rows[index].Cells["camion_camionSalida"].Value = mySqlDataReader["NCamion"].ToString() + ". " + mySqlDataReader["nombreCamion"].ToString();
                        dgvCamionesSalidaAlmacen.Rows[index].Cells["tipoCamion_camionSalida"].Value = mySqlDataReader["tipoEnvio"].ToString();
                        dgvCamionesSalidaAlmacen.Rows[index].Cells["fechaCreacion_camionSalida"].Value = mySqlDataReader["fechaCreacion"].ToString().Substring(0, 10);

                        if (mySqlDataReader["cerrado"].ToString() == "PV")
                        {
                            foreach(DataGridViewCell cell in dgvCamionesSalidaAlmacen.Rows[index].Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(252, 255, 143);
                                cell.Style.SelectionBackColor = Color.FromArgb(250, 255, 69);
                                cell.Style.SelectionForeColor = Color.Black;
                            }
                        }
                        else if(mySqlDataReader["cerrado"].ToString() == "PS")
                        {
                            foreach (DataGridViewCell cell in dgvCamionesSalidaAlmacen.Rows[index].Cells)
                            {
                                cell.Style.BackColor = Color.PaleGreen;
                                cell.Style.SelectionBackColor = Color.LightGreen;
                                cell.Style.SelectionForeColor = Color.Black;
                            }
                        }
                    }
                }
                mySqlDataReader.Close();

                foreach(DataGridViewRow row in dgvCamionesSalidaAlmacen.Rows)
                {
                    query = "SELECT COUNT(*) AS totalPallets FROM pallets WHERE idCamionSalida = '" + row.Cells["idCamion_camionSalida"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        row.Cells["pallets_camionSalida"].Value = mySqlDataReader["totalPallets"].ToString();
                    }
                    mySqlDataReader.Close();
                }

            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un problema inesperado al cargar los camiones en formación de salida. Por favor contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void unificarCamionesSalida(DataGridView dgvCamionesSalidaAlmacen, int idUsuario)
        {
            int error = 0;

            if(dgvCamionesSalidaAlmacen.SelectedRows.Count == 0)
            {
                error = 1; goto finUnificarCamiones;
            }
            else if(dgvCamionesSalidaAlmacen.SelectedRows.Count > 2)
            {
                error = 2; goto finUnificarCamiones;
            }
            else if((dgvCamionesSalidaAlmacen.SelectedRows[0].Cells["tipoCamion_camionSalida"].Value.ToString() != "A" && dgvCamionesSalidaAlmacen.SelectedRows[0].Cells["tipoCamion_camionSalida"].Value.ToString() != "B") ||
                (dgvCamionesSalidaAlmacen.SelectedRows[1].Cells["tipoCamion_camionSalida"].Value.ToString() != "A" && dgvCamionesSalidaAlmacen.SelectedRows[1].Cells["tipoCamion_camionSalida"].Value.ToString() != "B"))
            {
                error = 3; goto finUnificarCamiones;
            }

            try
            {

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                int numCamion = int.Parse(dgvCamionesSalidaAlmacen.SelectedRows[1].Cells["camion_camionSalida"].Value.ToString().Split(' ')[2]);

                query = "UPDATE pallets SET idCamionSalida = '" + dgvCamionesSalidaAlmacen.SelectedRows[1].Cells["idCamion_camionSalida"].Value.ToString() + "' " +
                    "WHERE idCamionSalida = '" + dgvCamionesSalidaAlmacen.SelectedRows[0].Cells["idCamion_camionSalida"].Value.ToString() + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "UPDATE cabecera_camion SET nombreCamion = 'Envío " + numCamion + " AB', tipoEnvio = 'AB' WHERE idCamion = '" + dgvCamionesSalidaAlmacen.SelectedRows[1].Cells["idCamion_camionSalida"].Value.ToString() + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "DELETE FROM cabecera_camion WHERE idCamion = '" + dgvCamionesSalidaAlmacen.SelectedRows[0].Cells["idCamion_camionSalida"].Value.ToString() + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                cargaCamionesSalidaEnFormacion(dgvCamionesSalidaAlmacen);
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un problema inesperado al al intentar unificar los camiones de salida. Por favor contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }

        finUnificarCamiones:
            switch (error)
            {
                case 1:
                    MessageBox.Show("No se ha seleccionado ningún camión para unificar.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("Solo se pueden unificar dos camiones al mismo tiempo, no puedes unificar más de dos.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("Solo se pueden unificar camiones de tipo A y B.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        //____________________________________________________________________GESTIÓN VALIDACIÓN MERCANCÍA NO SEB____________________________________________________________________

        public void buscaRMANoSEb(DataGridView dgvNoSebAlmacen, String rma)
        {
            foreach(DataGridViewRow row in dgvNoSebAlmacen.Rows)
            {
                if(row.Cells["rma_noSebAlmacen"].Value.ToString() == rma)
                {
                    DataGridViewRow rowAux = row;
                    dgvNoSebAlmacen.Rows.RemoveAt(row.Index);
                    dgvNoSebAlmacen.Rows.Insert(0, rowAux);
                    dgvNoSebAlmacen.Rows[0].Selected = true;
                }
            }
        }
    }
}
