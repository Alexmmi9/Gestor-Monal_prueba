using Gestor_Monal.controller;
using Gestor_Monal_prueba.controller;
using Gestor_Monal_prueba.utilities;
using MySql.Data.MySqlClient;
using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace Gestor_Monal_prueba.view
{
    public partial class Mostrar_Lineas_Pallet : Form
    {
        //Variables de conexion.
        private MySqlConnection mySqlConection = null, mySqlConection2 = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand, mySqlCommand2;
        private MySqlDataReader mySqlDataReader, mySqlDataReader2;

        String nombrePallet;

        public Mostrar_Lineas_Pallet(String nombrePallet, int idUsuario)
        {
            InitializeComponent();

            this.nombrePallet = nombrePallet;
            this.idUsuario = idUsuario;

            pnlLineasPallet.Visible = true;
            pnlPalletsCamion.Visible = false;

            this.Text = "Mostrar líneas pallet";
        }

        private int idCamion;
        private int idUsuario;
        private DataGridViewRow row;
        private DataGridView dgvCamionesSalidaAlmacen;

        public Mostrar_Lineas_Pallet(int idCamion, int idUsuario, DataGridView dgvCamionesSalidaAlmacen, DataGridViewRow row)
        {
            InitializeComponent();

            pnlLineasPallet.Visible = false;
            pnlPalletsCamion.Visible = true;

            this.idCamion = idCamion;
            this.idUsuario = idUsuario;
            this.row = row;
            this.dgvCamionesSalidaAlmacen = dgvCamionesSalidaAlmacen;
            this.Text = "Mostrar pallets camión salida";

            cargarPalletsCamionSalida(idCamion);
        }

        //Metodo que rellena el datagridview dinamicamente con todas las lineas que contiene un pallet.
        public void mostrarLineas_Pallet(String whereQueryTest, String whereQuery, String codigoArticulo)
        {
            dgv_lineasPallet.Rows.Clear();

            int contPunteado = 0, punteado = 0, noEncontrado;
            String idTest_linea = "", idArticulo = "", numOrden = "", rma = "", cmmf = "", referenciaProductoTest = "", nombreFamilia = "", codigoIris = "", username = "", tipo = "", idPalletAux = "", idPalletPNTAux = "";
            String idPallet = "";

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                String query = "SELECT idPallet " +
                   "FROM pallets " +
                   "WHERE idPallet = (SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePallet + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    idPallet = mySqlDataReader["idPallet"].ToString();
                }
                mySqlDataReader.Close();

                query = "SELECT idArticulo, numOrden " +
                    "FROM relacion_num_orden " +
                    "WHERE idPallet = '" + idPallet + "' " +
                    "ORDER BY numOrden ASC";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;

                    while (mySqlDataReader.Read())
                    {
                        noEncontrado = 0;
                        idArticulo = mySqlDataReader["idArticulo"].ToString();

                        query = "SELECT idTest_linea, rma, CMMF, referenciaProductoTest, numOrden, familias.idFamilia,  nombreFamilia, codigoIris, username, punteado, idPallet, idPalletPNT " +
                            "FROM linea_test_productos " +
                            "INNER JOIN familias ON linea_test_productos.idFamilia = familias.idFamilia " +
                            "INNER JOIN usuarios ON linea_test_productos.idUser = usuarios.idUser " +
                            "WHERE idTest_linea = '" + idArticulo + "'" + whereQueryTest;
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            idTest_linea = mySqlDataReader2["idTest_linea"].ToString();
                            numOrden = mySqlDataReader["numOrden"].ToString();
                            rma = mySqlDataReader2["rma"].ToString();
                            cmmf = mySqlDataReader2["CMMF"].ToString();
                            referenciaProductoTest = mySqlDataReader2["referenciaProductoTest"].ToString();
                            nombreFamilia = mySqlDataReader2["idFamilia"].ToString() + ". " + mySqlDataReader2["nombreFamilia"].ToString();
                            codigoIris = mySqlDataReader2["codigoIris"].ToString();
                            username = mySqlDataReader2["username"].ToString();
                            punteado = int.Parse(mySqlDataReader2["punteado"].ToString());
                            idPalletAux = mySqlDataReader2["idPallet"].ToString();
                            idPalletPNTAux = mySqlDataReader2["idPalletPNT"].ToString();
                            punteado = int.Parse(mySqlDataReader2["punteado"].ToString());
                            tipo = "TEST / AGENCIA";

                            mySqlDataReader2.Close();

                            if (idPallet == idPalletAux && idPalletPNTAux != "")
                            {
                                query = "SELECT username FROM usuarios " +
                                    "INNER JOIN linea_test_productos ON usuarios.idUser = linea_test_productos.idUserLimpieza " +
                                    "WHERE idTest_linea = '" + idArticulo + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();
                                    username = mySqlDataReader2["username"].ToString();
                                }
                                mySqlDataReader2.Close();
                            }
                        }
                        else
                        {
                            mySqlDataReader2.Close();

                            query = "SELECT idProducto, rma, cmmf, referencia, punteado, usuarios.username, idPallet, idPalletPNT " +
                                "FROM mercancia_parcel " +
                                "INNER JOIN usuarios ON mercancia_parcel.idUser = usuarios.idUser " +
                                "WHERE idProducto = '" + idArticulo + "'" + whereQuery;
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Read();

                                idTest_linea = mySqlDataReader2["idProducto"].ToString();
                                numOrden = mySqlDataReader["numOrden"].ToString();
                                rma = mySqlDataReader2["rma"].ToString();
                                cmmf = mySqlDataReader2["cmmf"].ToString();
                                referenciaProductoTest = mySqlDataReader2["referencia"].ToString();
                                nombreFamilia = "";
                                codigoIris = "";
                                username = mySqlDataReader2["username"].ToString();
                                idPalletAux = mySqlDataReader2["idPallet"].ToString();
                                idPalletPNTAux = mySqlDataReader2["idPalletPNT"].ToString();
                                punteado = int.Parse(mySqlDataReader2["punteado"].ToString());
                                tipo = "PARCEL";

                                mySqlDataReader2.Close();

                                if (idPallet == idPalletAux && idPalletPNTAux != "")
                                {
                                    query = "SELECT username FROM usuarios " +
                                        "INNER JOIN mercancia_parcel ON usuarios.idUser = mercancia_parcel.idUserLimpieza " +
                                        "WHERE idProducto = '" + idArticulo + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                    if (mySqlDataReader2.HasRows)
                                    {
                                        mySqlDataReader2.Read();
                                        username = mySqlDataReader2["username"].ToString();
                                    }
                                    mySqlDataReader2.Close();
                                }
                            }
                            else
                            {
                                mySqlDataReader2.Close();

                                if (whereQuery.Contains("cmmf"))
                                {
                                    //Para que no encuentre nada
                                    whereQuery = "AND referencia = 'snvdnasvpasonaVNUIBV'";
                                }

                                query = "SELECT idLineasAcer, rma, productBrand, productModel, referencia, usuarios.username, punteado " +
                                    "FROM lineas_acer " +
                                    "INNER JOIN usuarios ON lineas_acer.idUser = usuarios.idUser " +
                                    "WHERE idLineasAcer = '" + idArticulo + "'" + whereQuery;
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();

                                    idTest_linea = mySqlDataReader2["idLineasAcer"].ToString();
                                    numOrden = mySqlDataReader["numOrden"].ToString();
                                    rma = mySqlDataReader2["rma"].ToString();
                                    cmmf = mySqlDataReader2["productModel"].ToString();
                                    referenciaProductoTest = mySqlDataReader2["referencia"].ToString();
                                    nombreFamilia = mySqlDataReader2["productBrand"].ToString();
                                    codigoIris = "";
                                    username = mySqlDataReader2["username"].ToString();
                                    punteado = int.Parse(mySqlDataReader2["punteado"].ToString());
                                    tipo = "ACER";

                                    mySqlDataReader2.Close();
                                }
                                else
                                {
                                    mySqlDataReader2.Close();

                                    query = "SELECT idLineasRoturas, rma, cmmf, descripcion, referencia, codigoIris, usuarios.username, punteado, palletDestino, palletDestinoAnterior " +
                                    "FROM lineas_roturas " +
                                    "INNER JOIN usuarios ON lineas_roturas.idUser = usuarios.idUser " +
                                    "WHERE idLineasRoturas = '" + idArticulo + "'" + whereQuery;
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                    if (mySqlDataReader2.HasRows)
                                    {
                                        mySqlDataReader2.Read();

                                        idTest_linea = mySqlDataReader2["idLineasRoturas"].ToString();
                                        numOrden = mySqlDataReader["numOrden"].ToString();
                                        rma = mySqlDataReader2["rma"].ToString();
                                        cmmf = mySqlDataReader2["cmmf"].ToString();
                                        referenciaProductoTest = mySqlDataReader2["referencia"].ToString();
                                        nombreFamilia = mySqlDataReader2["descripcion"].ToString();
                                        codigoIris = mySqlDataReader2["codigoIris"].ToString();
                                        username = mySqlDataReader2["username"].ToString();
                                        idPalletAux = mySqlDataReader2["palletDestino"].ToString();
                                        idPalletPNTAux = mySqlDataReader2["palletDestinoAnterior"].ToString();
                                        punteado = int.Parse(mySqlDataReader2["punteado"].ToString());
                                        tipo = "ROTURAS";

                                        mySqlDataReader2.Close();

                                        if (idPallet == idPalletAux && idPalletPNTAux != "")
                                        {
                                            query = "SELECT username FROM usuarios " +
                                                "INNER JOIN lineas_roturas ON usuarios.idUser = lineas_roturas.idUserLimpieza " +
                                                "WHERE idLineasRoturas = '" + idArticulo + "'";
                                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                            if (mySqlDataReader2.HasRows)
                                            {
                                                mySqlDataReader2.Read();
                                                username = mySqlDataReader2["username"].ToString();
                                            }
                                            mySqlDataReader2.Close();
                                        }
                                    }
                                    else
                                    {
                                        mySqlDataReader2.Close();

                                        if(whereQuery == "")
                                        {
                                            query = "SELECT idMercancia, rma, mercancia, usuarios.username, punteado " +
                                                "FROM mercancia_no_seb " +
                                                "INNER JOIN usuarios ON mercancia_no_seb.idUser = usuarios.idUser " +
                                                "WHERE idMercancia = '" + idArticulo + "'";
                                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                            if (mySqlDataReader2.HasRows)
                                            {
                                                mySqlDataReader2.Read();

                                                idTest_linea = mySqlDataReader2["idMercancia"].ToString();
                                                numOrden = mySqlDataReader["numOrden"].ToString();
                                                rma = mySqlDataReader2["rma"].ToString();
                                                cmmf = mySqlDataReader2["mercancia"].ToString();
                                                referenciaProductoTest = "";
                                                nombreFamilia = "";
                                                codigoIris = "";
                                                username = mySqlDataReader2["username"].ToString();
                                                punteado = int.Parse(mySqlDataReader2["punteado"].ToString());
                                                tipo = "NO SEB";
                                            }
                                            else
                                            {
                                                noEncontrado = 1;
                                            }

                                            mySqlDataReader2.Close();
                                        }
                                        else
                                        {
                                            noEncontrado = 1;
                                        }
                                    }
                                }
                            }
                        }

                        if (noEncontrado == 0)
                        {
                            index = dgv_lineasPallet.Rows.Add();

                            dgv_lineasPallet.Rows[index].Cells["id_lineasPallet"].Value = idTest_linea;
                            dgv_lineasPallet.Rows[index].Cells["numOrden_lineasPallet"].Value = numOrden;
                            dgv_lineasPallet.Rows[index].Cells["rma_lineasPallet"].Value = rma;
                            dgv_lineasPallet.Rows[index].Cells["cmmf_lineasPallet"].Value = cmmf;
                            dgv_lineasPallet.Rows[index].Cells["referencia_lineasPallet"].Value = referenciaProductoTest;
                            dgv_lineasPallet.Rows[index].Cells["familia_lineasPallet"].Value = nombreFamilia;
                            dgv_lineasPallet.Rows[index].Cells["codigoIris_lineasPallet"].Value = codigoIris;
                            dgv_lineasPallet.Rows[index].Cells["manipulador_lineasPallet"].Value = username;
                            dgv_lineasPallet.Rows[index].Cells["tipo_lineasPallet"].Value = tipo;
                        }
                        
                        if (punteado == 1)
                        {
                            contPunteado++;
                            foreach (DataGridViewCell cell in dgv_lineasPallet.Rows[index].Cells)
                            {
                                cell.Style.BackColor = Color.FromArgb(255, 171, 235, 198);
                                cell.Style.SelectionBackColor = Color.FromArgb(255, 171, 235, 198);
                            }
                        }
                    }   
                }
                //Si entra por aquí se puede tratar de un pallet de PN, dónde no se guardan los números de orden, por lo que buscaremos en cada una de las tablas
                else
                {
                    mySqlDataReader.Close();

                    int index = 0;

                    query = "SELECT idTest_linea, rma, CMMF, referenciaProductoTest, numOrden, familias.idFamilia,  nombreFamilia, codigoIris, username, punteado " +
                            "FROM linea_test_productos " +
                            "INNER JOIN familias ON linea_test_productos.idFamilia = familias.idFamilia " +
                            "INNER JOIN usuarios ON linea_test_productos.idUser = usuarios.idUser " +
                            "WHERE idPallet = (SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePallet + "')" + whereQuery;
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            index = dgv_lineasPallet.Rows.Add();

                            dgv_lineasPallet.Rows[index].Cells["id_lineasPallet"].Value = mySqlDataReader["idTest_linea"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["numOrden_lineasPallet"].Value = "";
                            dgv_lineasPallet.Rows[index].Cells["rma_lineasPallet"].Value = mySqlDataReader["rma"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["cmmf_lineasPallet"].Value = mySqlDataReader["CMMF"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["referencia_lineasPallet"].Value = mySqlDataReader["referenciaProductoTest"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["familia_lineasPallet"].Value = mySqlDataReader["idFamilia"].ToString() + ". " + mySqlDataReader["nombreFamilia"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["codigoIris_lineasPallet"].Value = mySqlDataReader["codigoIris"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["manipulador_lineasPallet"].Value = mySqlDataReader["username"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["tipo_lineasPallet"].Value = "TEST / AGENCIA";
                            
                            if (int.Parse(mySqlDataReader["punteado"].ToString()) == 1)
                            {
                                contPunteado++;
                                foreach (DataGridViewCell cell in dgv_lineasPallet.Rows[index].Cells)
                                {
                                    cell.Style.BackColor = Color.FromArgb(255, 171, 235, 198);
                                    cell.Style.SelectionBackColor = Color.FromArgb(255, 171, 235, 198);
                                }
                            }
                        }
                        
                    }
                    mySqlDataReader.Close();

                    query = "SELECT idProducto, rma, cmmf, referencia, punteado, usuarios.username " +
                        "FROM mercancia_parcel " +
                        "INNER JOIN usuarios ON mercancia_parcel.idUser = usuarios.idUser " +
                        "WHERE idPallet = (SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePallet + "')" + whereQuery;
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            index = dgv_lineasPallet.Rows.Add();

                            dgv_lineasPallet.Rows[index].Cells["id_lineasPallet"].Value = mySqlDataReader["idProducto"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["numOrden_lineasPallet"].Value = "";
                            dgv_lineasPallet.Rows[index].Cells["rma_lineasPallet"].Value = mySqlDataReader["rma"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["cmmf_lineasPallet"].Value = mySqlDataReader["cmmf"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["referencia_lineasPallet"].Value = mySqlDataReader["referencia"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["familia_lineasPallet"].Value = "";
                            dgv_lineasPallet.Rows[index].Cells["codigoIris_lineasPallet"].Value = "";
                            dgv_lineasPallet.Rows[index].Cells["manipulador_lineasPallet"].Value = mySqlDataReader["username"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["tipo_lineasPallet"].Value = "PARCEL";

                            if (int.Parse(mySqlDataReader["punteado"].ToString()) == 1)
                            {
                                contPunteado++;
                                foreach (DataGridViewCell cell in dgv_lineasPallet.Rows[index].Cells)
                                {
                                    cell.Style.BackColor = Color.FromArgb(255, 171, 235, 198);
                                    cell.Style.SelectionBackColor = Color.FromArgb(255, 171, 235, 198);
                                }
                            }
                        }
                    }

                    mySqlDataReader.Close();
                        
                    if (whereQuery.Contains("cmmf"))
                    {
                        //Para que no encuentre nada
                        whereQuery = "AND referencia = 'snvdnasvpasonaVNUIBV'";
                    }

                    query = "SELECT idLineasAcer, rma, productBrand, productModel, referencia, usuarios.username, punteado " +
                        "FROM lineas_acer " +
                        "INNER JOIN usuarios ON lineas_acer.idUser = usuarios.idUser " +
                       "WHERE palletDestino = (SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePallet + "')" + whereQuery;
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            index = dgv_lineasPallet.Rows.Add();

                            dgv_lineasPallet.Rows[index].Cells["id_lineasPallet"].Value = mySqlDataReader["idLineasAcer"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["numOrden_lineasPallet"].Value = "";
                            dgv_lineasPallet.Rows[index].Cells["rma_lineasPallet"].Value = mySqlDataReader["rma"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["cmmf_lineasPallet"].Value = mySqlDataReader["productModel"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["referencia_lineasPallet"].Value = mySqlDataReader["referencia"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["familia_lineasPallet"].Value = mySqlDataReader["productBrand"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["codigoIris_lineasPallet"].Value = "";
                            dgv_lineasPallet.Rows[index].Cells["manipulador_lineasPallet"].Value = mySqlDataReader["username"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["tipo_lineasPallet"].Value = "ACER";

                            if (int.Parse(mySqlDataReader["punteado"].ToString()) == 1)
                            {
                                contPunteado++;
                                foreach (DataGridViewCell cell in dgv_lineasPallet.Rows[index].Cells)
                                {
                                    cell.Style.BackColor = Color.FromArgb(255, 171, 235, 198);
                                    cell.Style.SelectionBackColor = Color.FromArgb(255, 171, 235, 198);
                                }
                            }
                        }
                    }

                    mySqlDataReader.Close();

                    query = "SELECT idLineasRoturas, rma, cmmf, descripcion, referencia, codigoIris, usuarios.username, punteado " +
                    "FROM lineas_roturas " +
                    "INNER JOIN usuarios ON lineas_roturas.idUser = usuarios.idUser " +
                    "WHERE palletDestino = (SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePallet + "')" + whereQuery;
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            index = dgv_lineasPallet.Rows.Add();

                            dgv_lineasPallet.Rows[index].Cells["id_lineasPallet"].Value = mySqlDataReader["idLineasRoturas"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["numOrden_lineasPallet"].Value = "";
                            dgv_lineasPallet.Rows[index].Cells["rma_lineasPallet"].Value = mySqlDataReader["rma"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["cmmf_lineasPallet"].Value = mySqlDataReader["cmmf"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["referencia_lineasPallet"].Value = mySqlDataReader["referencia"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["familia_lineasPallet"].Value = mySqlDataReader["descripcion"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["codigoIris_lineasPallet"].Value = "";
                            dgv_lineasPallet.Rows[index].Cells["manipulador_lineasPallet"].Value = mySqlDataReader["username"].ToString();
                            dgv_lineasPallet.Rows[index].Cells["tipo_lineasPallet"].Value = "ROTURAS";

                            if (int.Parse(mySqlDataReader["punteado"].ToString()) == 1)
                            {
                                contPunteado++;
                                foreach (DataGridViewCell cell in dgv_lineasPallet.Rows[index].Cells)
                                {
                                    cell.Style.BackColor = Color.FromArgb(255, 171, 235, 198);
                                    cell.Style.SelectionBackColor = Color.FromArgb(255, 171, 235, 198);
                                }
                            }
                        }
                    }
                    mySqlDataReader.Close();
                }

                lblTotalArticulos_lineasPallet.Text = contPunteado + "/" + dgv_lineasPallet.RowCount.ToString();

                if (codigoArticulo != "")
                {
                    for (int i = 0; i < dgv_lineasPallet.RowCount; i++)
                    {
                        if (dgv_lineasPallet.Rows[i].Cells["id_lineasPallet"].Value.ToString() == codigoArticulo)
                        {
                            foreach (DataGridViewCell cell in dgv_lineasPallet.Rows[i].Cells)
                            {
                                cell.Style.SelectionBackColor = Color.FromArgb(240, 178, 122);
                                cell.Style.SelectionForeColor = Color.Black;
                            }

                            DataGridViewRow row = dgv_lineasPallet.Rows[i];
                            dgv_lineasPallet.Rows.RemoveAt(i);
                            dgv_lineasPallet.Rows.Insert(0, row);
                            dgv_lineasPallet.Rows[0].Selected = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al consultar los datos de este pallet. Por favor, contacte con FTP Computers.\n\nError: " + ex.Message,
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
            String whereQueryTest = "";
            String whereQuery = "";

            if(tbCMMF_lineasPallet.Text != "")
            {
                whereQueryTest = " AND CMMF LIKE '%" + tbCMMF_lineasPallet.Text + "%'";
                whereQuery = " AND cmmf LIKE '%" + tbCMMF_lineasPallet.Text + "%'";
            }
            else if(tbReferencia_lineasPallet.Text != "")
            {
                whereQueryTest = " AND referenciaProductoTest LIKE '%" + tbReferencia_lineasPallet.Text + "%'";
                whereQuery = " AND referencia LIKE '%" + tbReferencia_lineasPallet.Text + "%'";
            }

            mostrarLineas_Pallet(whereQueryTest, whereQuery, "");
        }

        private void tbIdPuntear_lineasPallet_KeyPress(object sender, KeyPressEventArgs e)
        {
            /*
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                puntear(tbIdPuntear_lineasPallet.Text);
                foreach (DataGridViewRow row in dgv_lineasPallet.Rows)
                {
                    if (row.Cells["id_lineasPallet"].Value.ToString() == tbIdPuntear_lineasPallet.Text)
                    {
                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 171, 235, 198);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 171, 235, 198);
                        }

                        DataGridViewRow rowAux = row;
                        dgv_lineasPallet.Rows.RemoveAt(row.Index);
                        dgv_lineasPallet.Rows.Insert(0, rowAux);
                    }
                }
                tbIdPuntear_lineasPallet.Text = "";
            }
            */
        }

        private void puntear(String idArticulo)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "";
                Boolean puntear = false;

                
                query = "SELECT punteado FROM linea_test_productos WHERE idTest_linea = '" + idArticulo + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    if(mySqlDataReader["punteado"].ToString() == "0")
                    {
                        mySqlDataReader.Close();
                        puntear = true;
                        query = "UPDATE linea_test_productos set punteado = 1 where idTest_linea = '" + idArticulo + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                    else
                    {
                        mySqlDataReader.Close();
                    }
                }
                else
                {
                    mySqlDataReader.Close();

                    query = "SELECT punteado FROM mercancia_parcel WHERE idProducto = '" + idArticulo + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        if (mySqlDataReader["punteado"].ToString() == "0")
                        {
                            mySqlDataReader.Close();
                            puntear = true;
                            query = "UPDATE mercancia_parcel set punteado = 1 where idProducto = '" + idArticulo + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                        else
                        {
                            mySqlDataReader.Close();
                        }
                    }
                    else
                    {
                        mySqlDataReader.Close();

                        query = "SELECT punteado FROM lineas_acer WHERE idLineasAcer = '" + idArticulo + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();
                            if (mySqlDataReader["punteado"].ToString() == "0")
                            {
                                mySqlDataReader.Close();
                                puntear = true;
                                query = "UPDATE lineas_acer set punteado = 1 where idLineasAcer = '" + idArticulo + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                            else
                            {
                                mySqlDataReader.Close();
                            }
                        }
                        else
                        {
                            mySqlDataReader.Close();

                            query = "SELECT punteado FROM lineas_roturas WHERE idLineasRoturas = '" + idArticulo + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Read();
                                if (mySqlDataReader["punteado"].ToString() == "0")
                                {
                                    mySqlDataReader.Close();
                                    puntear = true;
                                    query = "UPDATE lineas_roturas set punteado = 1 where idLineasRoturas = '" + idArticulo + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                else
                                {
                                    mySqlDataReader.Close();
                                }
                            }
                            else
                            {
                                mySqlDataReader.Close();

                                query = "SELECT punteado FROM mercancia_no_seb WHERE idMercancia = '" + idArticulo + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();
                                    if (mySqlDataReader["punteado"].ToString() == "0")
                                    {
                                        mySqlDataReader.Close();
                                        puntear = true;
                                        query = "UPDATE mercancia_no_seb set punteado = 1 where idMercancia = '" + idArticulo + "'";
                                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                                        mySqlCommand.ExecuteNonQuery();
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
                            }
                        }
                    }
                }

                if (puntear)
                {
                    String[] div = lblTotalArticulos_lineasPallet.Text.Split('/');

                    int nuevoTotal = int.Parse(div[0]);
                    nuevoTotal++;

                    lblTotalArticulos_lineasPallet.Text = nuevoTotal + "/" + div[1];
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al puntear la línea seleccionada. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void tbIdPuntear_lineasPallet_TextChanged(object sender, EventArgs e)
        {
            if(tbIdPuntear_lineasPallet.Text.Length == 13)
            {
                puntear(tbIdPuntear_lineasPallet.Text);
                foreach (DataGridViewRow row in dgv_lineasPallet.Rows)
                {
                    if (row.Cells["id_lineasPallet"].Value.ToString() == tbIdPuntear_lineasPallet.Text)
                    {
                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            cell.Style.BackColor = Color.FromArgb(255, 171, 235, 198);
                            cell.Style.SelectionBackColor = Color.FromArgb(255, 171, 235, 198);
                        }

                        DataGridViewRow rowAux = row;
                        dgv_lineasPallet.Rows.RemoveAt(row.Index);
                        dgv_lineasPallet.Rows.Insert(0, rowAux);
                    }
                }
                tbIdPuntear_lineasPallet.Text = "";
            }
        }

        //_____________________________________________________________________MOSTRAR PALLETS CAMIONES SALIDA___________________________________________________________

        public void cargarPalletsCamionSalida(int idCamion)
        {
            try
            {
                dgvPalletsCamion.Rows.Clear();
                int contador = 0;

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT pallets.idPallet, pallets.nombrePallet, pallets.nombrePalletAntiguo, pallets.tipoPallet, pallets.cerrado AS cerradoPallet, pallets.fechaCerrado, pallets.fechaAbierto, cabecera_camion.cerrado AS cerradoCamion " +
                    "FROM pallets " +
                    "INNER JOIN cabecera_camion ON pallets.idCamionSalida = cabecera_camion.idCamion " +
                    "WHERE idCamionSalida = '" + idCamion + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                int index = 0;

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        contador++;
                        index = dgvPalletsCamion.Rows.Add();

                        dgvPalletsCamion.Rows[index].Cells["contador_palletsCamion"].Value = contador;
                        dgvPalletsCamion.Rows[index].Cells["idPallet_palletsCamion"].Value = mySqlDataReader["idPallet"].ToString();
                        dgvPalletsCamion.Rows[index].Cells["nombrePallet_palletsCamion"].Value = mySqlDataReader["nombrePallet"].ToString();
                        dgvPalletsCamion.Rows[index].Cells["nombrePalletAntiguo_palletsCamion"].Value = mySqlDataReader["nombrePalletAntiguo"].ToString();
                        dgvPalletsCamion.Rows[index].Cells["tipoPallet_palletsCamion"].Value = mySqlDataReader["tipoPallet"].ToString();

                        if(mySqlDataReader["cerradoPallet"].ToString() == "True")
                        {
                            dgvPalletsCamion.Rows[index].Cells["cerrado_palletsCamion"].Value = "Si";
                        }
                        else
                        {
                            dgvPalletsCamion.Rows[index].Cells["cerrado_palletsCamion"].Value = "No";
                        }

                        try
                        {
                            dgvPalletsCamion.Rows[index].Cells["fechaAbierto_palletsCamion"].Value = mySqlDataReader["fechaAbierto"].ToString().Substring(0, 10);
                            dgvPalletsCamion.Rows[index].Cells["fechaCerrado_palletsCamion"].Value = mySqlDataReader["fechaCerrado"].ToString().Substring(0, 10);
                        }
                        catch (Exception) { }
                    }

                    if (mySqlDataReader["cerradoCamion"].ToString() == "PS")
                    {
                        btnConfirmarCamionSalida_palletsCamion.BackgroundImage = Image.FromFile(Directory.GetCurrentDirectory() + "\\Resources\\imgs\\salidaCamion.png");
                        btnConfirmarCamionSalida_palletsCamion.Tag = "Salida";
                        lblInfoBotonConfirmar_palletsCamion.Text = "Marcar salida del camión:";
                        dtpFechaSalida_palletsCamion.Visible = true;
                    }
                    else
                    {
                        btnConfirmarCamionSalida_palletsCamion.BackgroundImage = Image.FromFile(Directory.GetCurrentDirectory() + "\\Resources\\imgs\\camionTickSmall.png");
                        btnConfirmarCamionSalida_palletsCamion.Tag = "Cerrar";
                        lblInfoBotonConfirmar_palletsCamion.Text = "Cerrar el camión:";
                        dtpFechaSalida_palletsCamion.Visible = false;
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT cantidadPallets " +
                   "FROM tipos_camiones_salida " +
                   "INNER JOIN cabecera_camion ON tipos_camiones_salida.tipoEnvio = cabecera_camion.tipoEnvio " +
                   "WHERE cabecera_camion.idCamion = '" + idCamion + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    lblTopePallets_palletsCamion.Text = mySqlDataReader["cantidadPallets"].ToString();
                }
                mySqlDataReader.Close();

                lblTotalPallets_palletsCamiones.Text = contador.ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un problema inesperado al cargar los camiones en formación de salida. Por favor contacte con FTP Computers.\n\nError: " + ex.Message ,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void btnBuscarIdPallet_palletsCamion_Click(object sender, EventArgs e)
        {
            buscarPalletCamion(tbIdPallet_palletsCamion.Text, "idPallet_palletsCamion");
        }

        private void tbIdPallet_palletsCamion_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                buscarPalletCamion(tbIdPallet_palletsCamion.Text, "idPallet_palletsCamion");
            }
        }

        private void btnConfirmarCamionSalida_palletsCamion_Click(object sender, EventArgs e)
        {
            try
            {
                if (btnConfirmarCamionSalida_palletsCamion.Tag.ToString() == "Cerrar")
                {
                    DialogResult confirm = MessageBox.Show("¿Estás seguro de que quieres cerrar el camión de salida cargado?",
                        "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                    if (confirm == DialogResult.Yes)
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        String tipoEnvio = "", cerrado = "", mensaje = "";
                        int nCamion = 0;

                        String query = "SELECT NCamion, tipoEnvio, cerrado FROM cabecera_camion WHERE idCamion = '" + idCamion + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            nCamion = int.Parse(mySqlDataReader["NCamion"].ToString());
                            tipoEnvio = mySqlDataReader["tipoEnvio"].ToString();
                            cerrado = mySqlDataReader["cerrado"].ToString();
                        }
                        mySqlDataReader.Close();

                        if (tipoEnvio == "A")
                        {
                            query = "UPDATE cabecera_camion SET NCamion = '" + (nCamion + 1) + "' WHERE NCamion = '" + nCamion + "' AND tipoEnvio = 'B'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }
                        else if (tipoEnvio == "B")
                        {
                            query = "UPDATE cabecera_camion SET NCamion = '" + (nCamion + 1) + "' WHERE NCamion = '" + nCamion + "' AND tipoEnvio = 'A'";
                            mySqlCommand = new MySqlCommand(query, mySqlConection);
                            mySqlCommand.ExecuteNonQuery();
                        }

                        if (cerrado == "No")
                        {
                            if (tipoEnvio == "AB")
                            {
                                query = "INSERT INTO cabecera_camion (NCamion, fechaEntrega, idTransporte, bultosTotales, Validado, tipoCamion, numEntradas, nombreCamion, fechaCreacion, tipoEnvio, cerrado) " +
                                    "VALUES ('" + (nCamion + 1) + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '6', '0', '0', 'Salida', '1', " +
                                    "'Envío " + (nCamion + 1) + " A', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', 'A', 'No')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "INSERT INTO cabecera_camion (NCamion, fechaEntrega, idTransporte, bultosTotales, Validado, tipoCamion, numEntradas, nombreCamion, fechaCreacion, tipoEnvio, cerrado) " +
                                    "VALUES ('" + (nCamion + 1) + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '6', '0', '0', 'Salida', '1', " +
                                    "'Envío " + (nCamion + 1) + " B', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', 'B', 'No')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                mensaje = " y nuevos dos camiones abiertos correctamente";

                                Validar validar = new Validar();
                                validar.cargaCamionesSalidaEnFormacion(dgvCamionesSalidaAlmacen);
                            }
                            else
                            {
                                query = "INSERT INTO cabecera_camion (NCamion, fechaEntrega, idTransporte, bultosTotales, Validado, tipoCamion, numEntradas, nombreCamion, fechaCreacion, tipoEnvio, cerrado) " +
                                    "VALUES ('" + (nCamion + 1) + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '6', '0', '0', 'Salida', '1', " +
                                    "'Envío " + (nCamion + 1) + " " + tipoEnvio + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '" + tipoEnvio + "', 'No')";
                                mySqlCommand = new MySqlCommand(query, mySqlConection);
                                mySqlCommand.ExecuteNonQuery();

                                mensaje = " y nuevo camión abierto correctamente";
                            }
                        }

                        query = "UPDATE cabecera_camion SET cerrado = 'PS', fechaCierre = '" + DateTime.Now.ToString("yyyy-MM-dd") + "' WHERE idCamion = '" + idCamion + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        btnConfirmarCamionSalida_palletsCamion.BackgroundImage = Image.FromFile(Directory.GetCurrentDirectory() + "\\Resources\\imgs\\salidaCamion.png");
                        btnConfirmarCamionSalida_palletsCamion.Tag = "Salida";
                        lblInfoBotonConfirmar_palletsCamion.Text = "Marcar salida del camión:";
                        dtpFechaSalida_palletsCamion.Visible = true;

                        if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                        MessageBox.Show("Camión de salida cerrado correctamente" + mensaje + ".",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            cell.Style.BackColor = Color.PaleGreen;
                            cell.Style.SelectionBackColor = Color.LightGreen;
                            cell.Style.SelectionForeColor = Color.Black;
                        }
                    }
                }
                else
                {
                    DialogResult confirm = MessageBox.Show("¿Estás seguro de que quieres marcar la salida del camión con fecha seleccionada " + dtpFechaSalida_palletsCamion.Text + "?",
                        "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                    if (confirm == DialogResult.Yes)
                    {
                        if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                        String query = "UPDATE cabecera_camion SET cerrado = 'Si', fechaSalida = '" + dtpFechaSalida_palletsCamion.Text + "' WHERE idCamion = '" + idCamion + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                        MessageBox.Show("Marcado que el camión sale de Monal correctamente.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        dgvCamionesSalidaAlmacen.Rows.RemoveAt(row.Index);
                        this.Close();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un problema inesperado al cerrar el camión de salida. Por favor contacte con FTP Computers.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void pnlQuitarPallet_palletsCamion_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult confirm = MessageBox.Show("¿Estás seguro de que quieres retirar del camión los pallets seleccionados?",
                    "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if (confirm == DialogResult.Yes)
                {
                    String query = "";
                    int contPalletsSeleccionados = dgvPalletsCamion.SelectedRows.Count;

                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    foreach(DataGridViewRow row in dgvPalletsCamion.SelectedRows)
                    {
                        query = "UPDATE pallets SET idCamionSalida = '0' WHERE idPallet = '" + row.Cells["idPallet_palletsCamion"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        dgvPalletsCamion.Rows.RemoveAt(row.Index);
                    }

                    lblTotalPallets_palletsCamiones.Text = (int.Parse(lblTotalPallets_palletsCamiones.Text) - contPalletsSeleccionados).ToString();

                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                    MessageBox.Show("Pallets retirados del camión correctamente.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al retirar los pallets seleccionados. Por favor contacte con FTP Computers.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void pnlAddPallet_palletsCamion_Click(object sender, EventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(idCamion, idUsuario, lblTotalPallets_palletsCamiones.Text, this);
            crearPallet.ShowDialog();
        }

        private void pnlRetirarArticulo_lineasPallet_Click(object sender, EventArgs e)
        {
            CrearPallet crearPallet = new CrearPallet(idUsuario, dgv_lineasPallet, nombrePallet);
            crearPallet.ShowDialog();
        }

        private void pnlQuitarLineaPallet_lineasPallet_Click(object sender, EventArgs e)
        {
            if(dgv_lineasPallet.SelectedRows.Count == 1)
            {
                DialogResult confirm = MessageBox.Show("¿Estás seguro que quieres eliminar el artículo seleccionado del pallet? (Se quitará la posición con su número de orden)\n\nAviso: Este proceso no podrá deshacerse.",
                    "Aviso", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if (confirm == DialogResult.Yes)
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                    
                    String query = "DELETE FROM relacion_num_orden WHERE idArticulo = '" + dgv_lineasPallet.SelectedRows[0].Cells["id_lineasPallet"].Value.ToString() + "' AND " +
                        "idPallet = (SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePallet + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    dgv_lineasPallet.Rows.RemoveAt(dgv_lineasPallet.SelectedRows[0].Index);
                    
                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                    MessageBox.Show("Línea eliminada del pallet correctamente",
                        "Información", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            else
            {
                MessageBox.Show("Solo se puede seleccionar una línea.",
                    "Aviso", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
           
        }

        private void btnBuscarNombrePallet_palletsCamion_Click(object sender, EventArgs e)
        {
            buscarPalletCamion(tbNombrePallet_palletsCamion.Text, "nombrePallet_palletsCamion");
        }

        private void tbNombrePallet_palletsCamion_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                buscarPalletCamion(tbNombrePallet_palletsCamion.Text, "nombrePallet_palletsCamion");
            }
        }

        private void buscarPalletCamion(String textoBusqueda, String campoBusqueda)
        {
            try
            {
                dgvPalletsCamion.ClearSelection();
                dgvPalletsCamion.CurrentCell = null;

                foreach (DataGridViewRow row in dgvPalletsCamion.Rows)
                {
                    if (row.Cells[campoBusqueda].Value.ToString().Contains(textoBusqueda))
                    {
                        DataGridViewRow rowAux = row;
                        dgvPalletsCamion.Rows.RemoveAt(row.Index);
                        dgvPalletsCamion.Rows.Insert(0, rowAux);
                        dgvPalletsCamion.Rows[0].Selected = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un problema inesperado al buscar la información especificada. Por favor contacte con FTP Computers.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }
    }
}
