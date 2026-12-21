using Gestor_Monal.controller;
using MySql.Data.MySqlClient;
using System;
using System.Drawing;
using System.Windows.Forms;

namespace Gestor_Monal.view
{
    public partial class Mostrar_CabecerasPallet : Form
    {
        //Variables de conexion.
        private MySqlConnection mySqlConection = null, mySqlConection2 = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand, mySqlCommand2;
        private MySqlDataReader mySqlDataReader, mySqlDataReader2;

        private String query;
        private String idPallet, nombreCamion;

        public Mostrar_CabecerasPallet()
        {
            InitializeComponent();
        }

        public void mostrarCabecerasPallet(int idCamion)
        {
            dgv_cabecerasPallet.Rows.Clear();

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                //Carga los datos de la cabecera
                query = "SELECT idPallet, nombrePallet, tipoPallet, fechaCerrado, fechaAbierto " +
                               "FROM pallets " +
                               "WHERE idCamionSalida = '" + idCamion + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {
                        //Los añade a la tabla
                        index = dgv_cabecerasPallet.Rows.Add();

                        dgv_cabecerasPallet.Rows[index].Cells["idPallet_cabecerasPallet"].Value = mySqlDataReader["idPallet"].ToString();
                        dgv_cabecerasPallet.Rows[index].Cells["nombrePallet_cabecerasPallet"].Value = mySqlDataReader["nombrePallet"].ToString();
                        dgv_cabecerasPallet.Rows[index].Cells["tipoPallet_cabecerasPallet"].Value = mySqlDataReader["tipoPallet"].ToString();
                        dgv_cabecerasPallet.Rows[index].Cells["fechaApertura_cabecerasPallet"].Value = mySqlDataReader["fechaAbierto"].ToString().Substring(0, 10);
                        dgv_cabecerasPallet.Rows[index].Cells["fechaCierre_cabecerasPallet"].Value = mySqlDataReader["fechaCerrado"].ToString().Substring(0, 10);
                    }
                }
                mySqlDataReader.Close();

                int totalMovChManualRealizados = 0;

                foreach (DataGridViewRow row in dgv_cabecerasPallet.Rows)
                {
                    totalMovChManualRealizados = 0;

                    query = "SELECT movChManual " +
                        "FROM lineas_rma " +
                        "INNER JOIN relacion_num_orden ON lineas_rma.idLineas_rma = relacion_num_orden.idArticulo " +
                        "WHERE relacion_num_orden.idPallet = '" + row.Cells["idPallet_cabecerasPallet"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        int totalArticulos = 0;

                        while (mySqlDataReader.Read()) 
                        {
                            if (mySqlDataReader["movChManual"].ToString() != "")
                            {
                                totalMovChManualRealizados++;
                            }

                            totalArticulos++;
                        } 

                        row.Cells["unidades_cabecerasPallet"].Value = totalArticulos;
                    }
                    mySqlDataReader.Close();

                    row.Cells["unidadesTratadas_cabecerasPallet"].Value = totalMovChManualRealizados;

                    /*
                    query = "SELECT COUNT(*) AS unidadesAgoraAutomatico " +
                        "FROM lineas_rma " +
                        "INNER JOIN relacion_num_orden ON lineas_rma.idLineas_rma = relacion_num_orden.idArticulo " +
                        "INNER JOIN cabeceras_rma ON lineas_rma.rma = cabeceras_rma.rma " +
                        "WHERE relacion_num_orden.idPallet = '" + row.Cells["idPallet_cabecerasPallet"].Value.ToString() + "' " +
                        "AND (moPed = '82J' OR moPed = '840' OR moPed = '82K' OR moPed = '82I')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        
                        totalMovChManualRealizados += int.Parse(mySqlDataReader["unidadesAgoraAutomatico"].ToString());
                    }
                    mySqlDataReader.Close();
                    */

                    int totalUdMovCh = 0;

                    query = "SELECT COUNT(*) AS unidadesVarios " +
                        "FROM linea_test_productos " +
                        "INNER JOIN cabeceras_rma ON linea_test_productos.rma = cabeceras_rma.rma " +
                        "WHERE idPallet = '" + row.Cells["idPallet_cabecerasPallet"].Value.ToString() + "' AND (codigoIris = 'No' || codigoIris = '') " +
                        "AND (moPed != '82J' AND moPed != '840' AND moPed != '82K' AND moPed != '82I')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        row.Cells["unidadesVarios_cabecerasPallet"].Value = mySqlDataReader["unidadesVarios"].ToString();
                        totalUdMovCh += int.Parse(mySqlDataReader["unidadesVarios"].ToString());
                    }
                    mySqlDataReader.Close();

                    query = "SELECT COUNT(*) AS unidadesParcel " +
                        "FROM mercancia_parcel " +
                        "WHERE idPallet = '" + row.Cells["idPallet_cabecerasPallet"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        totalUdMovCh += int.Parse(mySqlDataReader["unidadesParcel"].ToString());
                    }
                    mySqlDataReader.Close();

                    query = "SELECT COUNT(*) AS unidadesAcer " +
                        "FROM lineas_acer " +
                        "WHERE palletDestino = '" + row.Cells["idPallet_cabecerasPallet"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        totalUdMovCh += int.Parse(mySqlDataReader["unidadesAcer"].ToString());
                    }
                    mySqlDataReader.Close();

                    query = "SELECT COUNT(*) AS unidadesRoturas " +
                        "FROM lineas_roturas " +
                        "WHERE palletDestino = '" + row.Cells["idPallet_cabecerasPallet"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        totalUdMovCh += int.Parse(mySqlDataReader["unidadesRoturas"].ToString());
                    }
                    mySqlDataReader.Close();

                    row.Cells["unidadesChManual_cabecerasPallet"].Value = totalUdMovCh;

                    if (totalMovChManualRealizados == totalUdMovCh && totalMovChManualRealizados != 0)
                    {
                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(174, 255, 174);
                            cell.Style.SelectionBackColor = Color.FromArgb(136, 255, 136);
                            cell.Style.SelectionForeColor = Color.Black;
                        }
                    }
                    else if (totalMovChManualRealizados == 0)
                    {
                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 157, 157);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 75, 75);
                            cell.Style.SelectionForeColor = Color.Black;
                        }
                    }
                    else
                    {
                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 240, 134);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 236, 102);
                            cell.Style.SelectionForeColor = Color.Black;
                        }
                    }
                }

                query = "SELECT nombreCamion FROM cabecera_camion WHERE idCamion = '" + idCamion + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {

                    mySqlDataReader.Read();
                    this.nombreCamion = mySqlDataReader["nombreCamion"].ToString();
                    lblNombreCamion_cabecerasPallet.Text = nombreCamion;
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al consultar los pallets asociados a este camión. Por favor, contacte con FTP Computers.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void dgv_cabecerasPallet_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            
            dgvLineasPallet.Rows.Clear();

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                string idPallet = dgv_cabecerasPallet.Rows[e.RowIndex].Cells["idPallet_cabecerasPallet"].Value.ToString(), idArticulo = "";

                //Carga los datos de la cabecera
                query = "SELECT idArticulo, numOrden " +
                    "FROM relacion_num_orden " +
                    "WHERE idPallet = '" + idPallet + "' " +
                    "ORDER BY numOrden ASC";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        idArticulo = mySqlDataReader["idArticulo"].ToString();

                        if (!devuelveInfoArticulo("Test", 1, idArticulo))
                        {
                            if (!devuelveInfoArticulo("Market Place", 1, idArticulo))
                            {
                                if (!devuelveInfoArticulo("Parcel", 1, idArticulo))
                                {
                                    if (!devuelveInfoArticulo("Acer", 1, idArticulo))
                                    {
                                        if (!devuelveInfoArticulo("Roturas", 1, idArticulo))
                                        {
                                            devuelveInfoArticulo("No Seb", 1, idArticulo);
                                        }
                                    }
                                }
                            }  
                        }
                    }
                    mySqlDataReader.Close();
                }
                //Si entra por aquí se puede tratar de un pallet de PN, dónde no se guardan los números de orden, por lo que buscaremos en cada una de las tablas
                else
                {
                    mySqlDataReader.Close();

                    devuelveInfoArticulo("Test", 2, idPallet);
                    devuelveInfoArticulo("Parcel", 2, idPallet);
                    devuelveInfoArticulo("Acer", 2, idPallet);
                    devuelveInfoArticulo("Roturas", 2, idPallet);
                }

                pnlCabecerasPallet.Visible = false;
                pnlLineasPallet.Visible = true;
                this.idPallet = idPallet;
                lblCamion_lineasPallet.Text = nombreCamion;
                lblPallet_lineasPallet.Text = dgv_cabecerasPallet.Rows[e.RowIndex].Cells["nombrePallet_cabecerasPallet"].Value.ToString();
            }
            catch (Exception ex) 
            {
                MessageBox.Show("Ha ocurrido un error al consultar las líneas del pallet seleccionado. Por favor, contacte con FTP Computers.\n\nError: " + ex.Message,
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }

        private void btnBuscar_lineasPallet_Click(object sender, EventArgs e)
        {
            String idArticulo = "";
            query = "";

            if(cmbProcedencia_lineasPallet.Text != "" && cmbProcedencia_lineasPallet.Text != "Todos")
            {
                int idTransporte = 1;

                if(cmbProcedencia_lineasPallet.Text == "Portugal")
                {
                    idTransporte = 2;
                }
                query = "SELECT idArticulo, numOrden " +
                    "FROM relacion_num_orden " +
                    "INNER JOIN lineas_rma ON relacion_num_orden.idArticulo = lineas_rma.idLineas_rma " +
                    "INNER JOIN linea_camion ON lineas_rma.rma = linea_camion.rma " +
                    "INNER JOIN cabecera_camion ON linea_camion.idCamion = cabecera_camion.idCamion " +
                    "WHERE idPallet = '" + idPallet + "' AND cabecera_camion.idTransporte = '" + idTransporte + "' remplazoLuego " +
                    "GROUP BY relacion_num_orden.idArticulo ORDER BY numOrden ASC";
            }

            if(cmbEstado_lineasPallet.Text != "" && cmbEstado_lineasPallet.Text != "Todos")
            {
                String movChQuery = "=";

                if(cmbEstado_lineasPallet.Text == "Tratados")
                {
                    movChQuery = "!=";
                }

                if (query != "")
                {
                    query = query.Replace("remplazoLuego", "AND lineas_rma.movChManual " + movChQuery + " ''");
                }
                else
                {
                    query = "SELECT idArticulo, numOrden " +
                     "FROM relacion_num_orden " +
                     "INNER JOIN lineas_rma ON relacion_num_orden.idArticulo = lineas_rma.idLineas_rma " +
                     "WHERE idPallet = '" + idPallet + "' AND lineas_rma.movChManual " + movChQuery + " '' " +
                     "ORDER BY numOrden ASC";
                }   
            }

            if(query == "")
            {
                query = "SELECT idArticulo, numOrden " +
                    "FROM relacion_num_orden " +
                    "WHERE idPallet = '" + idPallet + "' " +
                    "ORDER BY numOrden ASC";
            }
            else if(query.Contains("remplazoLuego"))
            {
                query = query.Replace("remplazoLuego", "");
            }


            dgvLineasPallet.Rows.Clear();

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        idArticulo = mySqlDataReader["idArticulo"].ToString();

                        if(cmbTipo_lineasPallet.Text != "" && cmbTipo_lineasPallet.Text != "Todos")
                        {
                            devuelveInfoArticulo(cmbTipo_lineasPallet.Text, 1, idArticulo);
                        }
                        else
                        {
                            if (!devuelveInfoArticulo("Test", 1, idArticulo))
                            {
                                if (!devuelveInfoArticulo("Parcel", 1, idArticulo))
                                {
                                    if (!devuelveInfoArticulo("Acer", 1, idArticulo))
                                    {
                                        if (!devuelveInfoArticulo("Roturas", 1, idArticulo))
                                        {
                                            devuelveInfoArticulo("No Seb", 1, idArticulo);
                                        }
                                    }
                                }
                            }
                        }
                    }
                    
                }
                mySqlDataReader.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al consultar las líneas del pallet seleccionado. Por favor, contacte con FTP Computers.\n\nError: " + ex.Message,
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }

        private void cbSeleccionarTodo_lineasPallet_CheckedChanged(object sender, EventArgs e)
        {
            foreach (DataGridViewRow row in dgvLineasPallet.Rows)
            {
                row.Selected = cbSeleccionarTodo_lineasPallet.Checked;
            }
        }

        private void btnMovCh_lineasPallet_MouseEnter(object sender, EventArgs e)
        {
            lblInfoMovCh_lineasPallet.Visible = true;
        }

        private void btnMovCh_lineasPallet_MouseLeave(object sender, EventArgs e)
        {
            lblInfoMovCh_lineasPallet.Visible = false;
        }

        private void btnMovCh_cabecerasPallet_Click(object sender, EventArgs e)
        {
            String tipo = "", procedencia = "", estado = "";

            if(cmbTipo_cabecerasPallet.Text != "" && cmbTipo_cabecerasPallet.Text != "Todos")
            {
                tipo = " de " + cmbTipo_cabecerasPallet.Text;
            }

            if(cmbProcedencia_cabecerasPallet.Text != "" && cmbProcedencia_cabecerasPallet.Text != "Todos")
            {
                procedencia = " y que provengan de " + cmbProcedencia_cabecerasPallet.Text;
            }

            if (cmbEstado_cabecerasPallet.Text != "" && cmbEstado_cabecerasPallet.Text != "Todos")
            {
                estado = " y que estén " + cmbEstado_cabecerasPallet.Text;
            }

            DialogResult confirm = MessageBox.Show("Vas a realizar el movimiento CH Manual de todos los artículos" + tipo + procedencia + estado + " contenidos dentro de los pallets seleccionados.\n\n¿Estás segura de que deseas continuar?",
                "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if(confirm == DialogResult.Yes)
            {
                EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgv_cabecerasPallet, cmbTipo_cabecerasPallet, cmbProcedencia_cabecerasPallet, cmbEstado_cabecerasPallet);
                especificacionFamilia.ShowDialog();
            }
        }

        private void btnMovCh_lineasPallet_Click(object sender, EventArgs e)
        {
            EspecificacionFamilia especificacionFamilia = new EspecificacionFamilia(dgvLineasPallet, cmbTipo_lineasPallet, cmbProcedencia_lineasPallet, cmbEstado_lineasPallet);
            especificacionFamilia.ShowDialog();
        }

        private Boolean devuelveInfoArticulo(String tipo, int tipoQuery, String idBusqueda)
        {
            String query = "", whereQuery = "";
            Boolean encontrado = false;
            int index, insertar;

            switch (tipo)
            {
                case "Test":
                case "Market Place":
                case "Agora manual":
                    if (tipoQuery == 1)
                    {
                        whereQuery = " AND linea_test_productos.idTest_linea = '" + idBusqueda + "'";
                    }
                    else
                    {
                        whereQuery = " AND linea_test_productos.idPallet = '" + idBusqueda + "'";
                    }

                    if(tipo == "Market Place")
                    {
                        whereQuery += " AND linea_test_productos.rma LIKE 'MKPAM%'";
                    }
                    else
                    {
                        whereQuery += " AND linea_test_productos.rma NOT LIKE 'MKPAM%'";
                    }

                    query = "SELECT linea_test_productos.idTest_linea, linea_test_productos.rma, linea_test_productos.CMMF, linea_test_productos.referenciaProductoTest, linea_test_productos.diaTest, linea_test_productos.codigoIris, " +
                        "cabeceras_rma.fechaEntrega, cabeceras_rma.fechaAbono, cabeceras_rma.numAlbaran, cabeceras_rma.moPed, lineas_rma.movChManual, lineas_rma.fechaMovChManual " +
                        "FROM linea_test_productos " +
                        "INNER JOIN cabeceras_rma ON linea_test_productos.rma = cabeceras_rma.rma " +
                        "INNER JOIN lineas_rma ON linea_test_productos.idTest_linea = lineas_rma.idLineas_rma " +
                        "WHERE 1=1 " + whereQuery;
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        encontrado = true;
                        while (mySqlDataReader2.Read())
                        {
                            insertar = 0;

                            if (mySqlDataReader2["moPed"].ToString() == "82J" || mySqlDataReader2["moPed"].ToString() == "840" || 
                                mySqlDataReader2["moPed"].ToString() == "82K" || mySqlDataReader2["moPed"].ToString() == "82I")
                            {
                                insertar = 2;
                            }
                            else if (mySqlDataReader2["codigoIris"].ToString().ToUpper() == "NO" || mySqlDataReader2["codigoIris"].ToString() == "")
                            {
                                if (tipo == "Test")
                                {
                                    insertar = 1;
                                }
                            }

                            if (insertar != 0)
                            {
                                index = dgvLineasPallet.Rows.Add();

                                dgvLineasPallet.Rows[index].Cells["id_lineasPallet"].Value = mySqlDataReader2["idTest_linea"].ToString();
                                dgvLineasPallet.Rows[index].Cells["contador_lineasPallet"].Value = (index + 1);
                                dgvLineasPallet.Rows[index].Cells["rma_lineasPallet"].Value = mySqlDataReader2["rma"].ToString();
                                dgvLineasPallet.Rows[index].Cells["cmmf_lineasPallet"].Value = mySqlDataReader2["CMMF"].ToString();
                                dgvLineasPallet.Rows[index].Cells["referencia_lineasPallet"].Value = mySqlDataReader2["referenciaProductoTest"].ToString();
                                dgvLineasPallet.Rows[index].Cells["fechaTest_lineasPallet"].Value = mySqlDataReader2["diaTest"].ToString();
                                dgvLineasPallet.Rows[index].Cells["numeroAbono_lineasPallet"].Value = mySqlDataReader2["numAlbaran"].ToString();

                                if(insertar == 1)
                                {
                                    dgvLineasPallet.Rows[index].Cells["movChManual_lineasPallet"].Value = mySqlDataReader2["movChManual"].ToString();
                                }
                                else
                                {
                                    dgvLineasPallet.Rows[index].Cells["movChManual_lineasPallet"].Value = "Ágora automático con motivo de pedido " + mySqlDataReader2["moPed"].ToString();

                                    foreach(DataGridViewCell cell in dgvLineasPallet.Rows[index].Cells)
                                    {
                                        cell.Style.BackColor = Color.FromArgb(192, 228, 255);
                                        cell.Style.SelectionBackColor = Color.FromArgb(171, 219, 255);
                                        cell.Style.SelectionForeColor = Color.Black;
                                    }
                                }

                                try
                                {
                                    dgvLineasPallet.Rows[index].Cells["fechaEntrada_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaEntrega"].ToString());
                                }
                                catch (Exception) { }

                                try
                                {
                                    dgvLineasPallet.Rows[index].Cells["fechaAbono_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaAbono"].ToString());
                                }
                                catch (Exception) { }

                                try
                                {
                                    dgvLineasPallet.Rows[index].Cells["fechaMovChManual_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaMovChManual"].ToString());
                                }
                                catch (Exception) { }
                            }
                        }
                    }
                    mySqlDataReader2.Close();

                    break;

                case "Parcel":

                    if (tipoQuery == 1)
                    {
                        whereQuery = "WHERE mercancia_parcel.idProducto = '" + idBusqueda + "'";
                    }
                    else
                    {
                        whereQuery = "WHERE mercancia_parcel.idPallet = '" + idBusqueda + "'";
                    }

                    query = "SELECT mercancia_parcel.idProducto, mercancia_parcel.rma, mercancia_parcel.cmmf, mercancia_parcel.referencia, mercancia_parcel.fechaRevision, " +
                        "cabecera_parcel.fechaEntrada, cabecera_parcel.fechaAbono, lineas_rma.movChManual, lineas_rma.fechaMovChManual " +
                        "FROM mercancia_parcel " +
                        "INNER JOIN cabecera_parcel ON mercancia_parcel.rma = cabecera_parcel.numSitelicon " +
                        "INNER JOIN lineas_rma ON mercancia_parcel.idProducto = lineas_rma.idLineas_rma " + whereQuery;
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        encontrado = true;
                        while (mySqlDataReader2.Read())
                        {
                            index = dgvLineasPallet.Rows.Add();

                            dgvLineasPallet.Rows[index].Cells["id_lineasPallet"].Value = mySqlDataReader2["idProducto"].ToString();
                            dgvLineasPallet.Rows[index].Cells["contador_lineasPallet"].Value = (index + 1);
                            dgvLineasPallet.Rows[index].Cells["rma_lineasPallet"].Value = mySqlDataReader2["rma"].ToString();
                            dgvLineasPallet.Rows[index].Cells["cmmf_lineasPallet"].Value = mySqlDataReader2["cmmf"].ToString();
                            dgvLineasPallet.Rows[index].Cells["referencia_lineasPallet"].Value = mySqlDataReader2["referencia"].ToString();
                            dgvLineasPallet.Rows[index].Cells["numeroAbono_lineasPallet"].Value = "";
                            dgvLineasPallet.Rows[index].Cells["movChManual_lineasPallet"].Value = mySqlDataReader2["movChManual"].ToString();

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaEntrada_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaEntrada"].ToString());
                            }
                            catch (Exception) { }

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaTest_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaRevision"].ToString());
                            }
                            catch (Exception) { }

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaAbono_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaAbono"].ToString());
                            }
                            catch (Exception) { }

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaMovChManual_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaMovChManual"].ToString());
                            }
                            catch (Exception) { }
                        }
                    }
                    mySqlDataReader2.Close();

                    break;

                case "Acer":

                    if (tipoQuery == 1)
                    {
                        whereQuery = "WHERE lineas_acer.idLineasAcer = '" + idBusqueda + "'";
                    }
                    else
                    {
                        whereQuery = "WHERE lineas_acer.palletDestino = '" + idBusqueda + "'";
                    }

                    query = "SELECT lineas_acer.idLineasAcer, lineas_acer.rma, lineas_acer.referencia, lineas_acer.diaTest, " +
                        "cabeceras_acer.fechaEntrega, lineas_rma.movChManual, lineas_rma.fechaMovChManual " +
                        "FROM lineas_acer " +
                        "INNER JOIN cabeceras_acer ON lineas_acer.rma = cabeceras_acer.rma " +
                        "INNER JOIN lineas_rma ON lineas_acer.idLineasAcer = lineas_rma.idLineas_rma " + whereQuery;
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        encontrado = true;
                        while (mySqlDataReader2.Read())
                        {
                            index = dgvLineasPallet.Rows.Add();

                            dgvLineasPallet.Rows[index].Cells["id_lineasPallet"].Value = mySqlDataReader2["idLineasAcer"].ToString();
                            dgvLineasPallet.Rows[index].Cells["contador_lineasPallet"].Value = (index + 1);
                            dgvLineasPallet.Rows[index].Cells["rma_lineasPallet"].Value = mySqlDataReader2["rma"].ToString();
                            dgvLineasPallet.Rows[index].Cells["cmmf_lineasPallet"].Value = "";
                            dgvLineasPallet.Rows[index].Cells["referencia_lineasPallet"].Value = mySqlDataReader2["referencia"].ToString();
                            dgvLineasPallet.Rows[index].Cells["fechaAbono_lineasPallet"].Value = "";
                            dgvLineasPallet.Rows[index].Cells["numeroAbono_lineasPallet"].Value = "";
                            dgvLineasPallet.Rows[index].Cells["movChManual_lineasPallet"].Value = mySqlDataReader2["movChManual"].ToString();

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaEntrada_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaEntrega"].ToString());
                            }
                            catch (Exception) { }

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaTest_lineasPallet"].Value = revisaFecha(mySqlDataReader2["diaTest"].ToString());
                            }
                            catch (Exception) { }

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaMovChManual_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaMovChManual"].ToString());
                            }
                            catch (Exception) { }
                        }
                    }
                    mySqlDataReader2.Close();

                    break;

                case "Roturas":

                    if (tipoQuery == 1)
                    {
                        whereQuery = "WHERE lineas_roturas.idLineasRoturas = '" + idBusqueda + "'";
                    }
                    else
                    {
                        whereQuery = "WHERE lineas_roturas.palletDestino = '" + idBusqueda + "'";
                    }

                    query = "SELECT lineas_roturas.idLineasRoturas, lineas_roturas.rma, lineas_roturas.cmmf, lineas_roturas.referencia, lineas_roturas.diaTest, " +
                        "cabeceras_roturas.fechaEntrada, lineas_rma.movChManual, lineas_rma.fechaMovChManual " +
                        "FROM lineas_roturas " +
                        "INNER JOIN cabeceras_roturas ON lineas_roturas.rma = cabeceras_roturas.rma " +
                        "INNER JOIN lineas_rma ON lineas_roturas.idLineasRoturas = lineas_rma.idLineas_rma " + whereQuery;
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        encontrado = true;
                        while (mySqlDataReader2.Read())
                        {
                            index = dgvLineasPallet.Rows.Add();

                            dgvLineasPallet.Rows[index].Cells["id_lineasPallet"].Value = mySqlDataReader2["idLineasRoturas"].ToString();
                            dgvLineasPallet.Rows[index].Cells["contador_lineasPallet"].Value = (index + 1);
                            dgvLineasPallet.Rows[index].Cells["rma_lineasPallet"].Value = mySqlDataReader2["rma"].ToString();
                            dgvLineasPallet.Rows[index].Cells["cmmf_lineasPallet"].Value = mySqlDataReader2["cmmf"].ToString();
                            dgvLineasPallet.Rows[index].Cells["referencia_lineasPallet"].Value = mySqlDataReader2["referencia"].ToString();
                            dgvLineasPallet.Rows[index].Cells["fechaAbono_lineasPallet"].Value = "";
                            dgvLineasPallet.Rows[index].Cells["numeroAbono_lineasPallet"].Value = "";
                            dgvLineasPallet.Rows[index].Cells["movChManual_lineasPallet"].Value = mySqlDataReader2["movChManual"].ToString();

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaEntrada_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaEntrada"].ToString());
                            }
                            catch (Exception) { }

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaTest_lineasPallet"].Value = revisaFecha(mySqlDataReader2["diaTest"].ToString());
                            }
                            catch (Exception) { }

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaMovChManual_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaMovChManual"].ToString());
                            }
                            catch (Exception) { }
                        }
                    }
                    mySqlDataReader2.Close();

                    break;

                case "No Seb":

                    if (tipoQuery == 1)
                    {
                        whereQuery = "WHERE mercancia_no_seb.idMercancia = '" + idBusqueda + "'";
                    }
                    else
                    {
                        whereQuery = "WHERE mercancia_no_seb.idPalletCh = '" + idBusqueda + "'";
                    }

                    query = "SELECT mercancia_no_seb.idMercancia, mercancia_no_seb.rma, mercancia_no_seb.mercancia, mercancia_no_seb.fecha, " +
                        "cabeceras_rma.fechaEntrega, cabeceras_rma.fechaAbono, cabeceras_rma.numAlbaran, lineas_rma.movChManual, lineas_rma.fechaMovChManual " +
                        "FROM mercancia_no_seb " +
                            "INNER JOIN cabeceras_rma ON mercancia_no_seb.rma = cabeceras_rma.rma " +
                        "INNER JOIN lineas_rma ON mercancia_no_seb.idMercancia = lineas_rma.idLineas_rma " + whereQuery;
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        encontrado = true;
                        while (mySqlDataReader2.Read())
                        {
                            index = dgvLineasPallet.Rows.Add();

                            dgvLineasPallet.Rows[index].Cells["id_lineasPallet"].Value = mySqlDataReader2["idMercancia"].ToString();
                            dgvLineasPallet.Rows[index].Cells["contador_lineasPallet"].Value = (index + 1);
                            dgvLineasPallet.Rows[index].Cells["rma_lineasPallet"].Value = mySqlDataReader2["rma"].ToString();
                            dgvLineasPallet.Rows[index].Cells["cmmf_lineasPallet"].Value = "";
                            dgvLineasPallet.Rows[index].Cells["referencia_lineasPallet"].Value = mySqlDataReader2["mercancia"].ToString();
                            dgvLineasPallet.Rows[index].Cells["numeroAbono_lineasPallet"].Value = mySqlDataReader2["numAlbaran"].ToString();
                            dgvLineasPallet.Rows[index].Cells["movChManual_lineasPallet"].Value = mySqlDataReader2["movChManual"].ToString();

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaEntrada_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaEntrega"].ToString());
                            }
                            catch (Exception) { }

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaTest_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fecha"].ToString());
                            }
                            catch (Exception) { }

                            try
                            {
                                dgvLineasPallet.Rows[index].Cells["fechaAbono_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaAbono"].ToString());
                            }
                            catch (Exception) { }

                            try
                            {
                            dgvLineasPallet.Rows[index].Cells["fechaMovChManual_lineasPallet"].Value = revisaFecha(mySqlDataReader2["fechaMovChManual"].ToString());
                            }
                            catch (Exception) { }
                        }
                    }
                    mySqlDataReader2.Close();

                    break;
            }

            return encontrado;
        }

        private String revisaFecha(String fecha)
        {
            try
            {
                fecha = fecha.Substring(0, 10);
            }
            catch (Exception) { }

            return fecha;
        }

        private void pnlAtras_lineasPallet_Click(object sender, EventArgs e)
        {
            pnlCabecerasPallet.Visible = true;
            pnlLineasPallet.Visible = false;
        }
    }
}
