using Gestor_Monal.controller;
using MySql.Data.MySqlClient;
using System;
using System.Collections;
using System.Windows.Forms;

namespace Gestor_Monal_prueba.view
{
    public partial class Mostrar_Lineas : Form
    {
        //Variables de conexion.
        private MySqlConnection mySqlConection = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;
        private MySqlDataReader mySqlDataReader;

        public Mostrar_Lineas()
        {
            InitializeComponent();

            pnlMostrarLineas.Visible = true;
            pnlMostrarHojasRutaRMA.Visible = false;
        }

        public Mostrar_Lineas(DataGridView dgvConsultarLote)
        {
            InitializeComponent();

            pnlMostrarLineas.Visible = false;
            pnlMostrarHojasRutaRMA.Visible = true;

            cargaRelacionHojaRutaRMA(dgvConsultarLote);
        }

        //Metodo que rellena el datagridview dinamicamente con todas las lineas de un determinado pedido.
        public void mostrarLineas_pedido(String rmaCelda)
        {
            dgv_lineas.Rows.Clear();

            try
            {
                int index = 0;

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT rma, CMMF, referencia, descripcion, COUNT(*) AS udPedido " +
                "FROM lineas_rma WHERE rma = '" + rmaCelda + "' AND llegada != 'Incidencia'" +  
                "GROUP BY CMMF";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        String rma = mySqlDataReader["rma"].ToString();
                        String cmmf = mySqlDataReader["CMMF"].ToString();
                        String referencia = mySqlDataReader["referencia"].ToString();
                        String descripcion = mySqlDataReader["descripcion"].ToString();
                        int udPedido = int.Parse(mySqlDataReader["udPedido"].ToString());

                        index = dgv_lineas.Rows.Add();

                        dgv_lineas.Rows[index].Cells["lineas_rma"].Value = rma;
                        dgv_lineas.Rows[index].Cells["lineas_cmmf"].Value = cmmf;
                        dgv_lineas.Rows[index].Cells["lineas_referencia"].Value = referencia;
                        dgv_lineas.Rows[index].Cells["lineas_descripcion"].Value = descripcion;
                        dgv_lineas.Rows[index].Cells["lineas_udAlbaran"].Value = udPedido;
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT rma, mercancia, estado " +
                "FROM mercancia_no_seb WHERE rma = '" + rmaCelda + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {

                        index = dgv_lineas.Rows.Add();

                        dgv_lineas.Rows[index].Cells["lineas_rma"].Value = mySqlDataReader["rma"].ToString();
                        dgv_lineas.Rows[index].Cells["lineas_cmmf"].Value = "NO SEB";
                        dgv_lineas.Rows[index].Cells["lineas_referencia"].Value = mySqlDataReader["mercancia"].ToString();
                        dgv_lineas.Rows[index].Cells["lineas_descripcion"].Value = mySqlDataReader["estado"].ToString();
                        dgv_lineas.Rows[index].Cells["lineas_udAlbaran"].Value = "1";
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al consultar los datos. Por favor, contacte con FTP Computers",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Console.WriteLine(ex.Message);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void mostrarLineas_pedidoConsultar(ArrayList arrNumPedidos)
        {
            dgv_lineas.Rows.Clear();

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                for (int i = 0; i < arrNumPedidos.Count; i++)
                {
                    String query = "SELECT rma, CMMF, referencia, descripcion, udPedido " +
                                   "FROM lineas_rma WHERE NPedido = " + arrNumPedidos[i].ToString() + " " +
                                   "AND rma != '' " +
                                   "GROUP BY CMMF";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        int index = 0;
                        while (mySqlDataReader.Read())
                        {
                            String rma = mySqlDataReader["rma"].ToString();
                            String cmmf = mySqlDataReader["CMMF"].ToString();
                            String referencia = mySqlDataReader["referencia"].ToString();
                            String descripcion = mySqlDataReader["descripcion"].ToString();
                            int udPedido = int.Parse(mySqlDataReader["udPedido"].ToString());

                            index = dgv_lineas.Rows.Add();

                            dgv_lineas.Rows[index].Cells["lineas_rma"].Value = rma;
                            dgv_lineas.Rows[index].Cells["lineas_cmmf"].Value = cmmf;
                            dgv_lineas.Rows[index].Cells["lineas_referencia"].Value = referencia;
                            dgv_lineas.Rows[index].Cells["lineas_descripcion"].Value = descripcion;
                            dgv_lineas.Rows[index].Cells["lineas_udAlbaran"].Value = udPedido;
                        }
                    }
                    mySqlDataReader.Close();
                } 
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

        //_______________________________________________________________________RELACIÓN HOJAS DE RUTA CON RMA_______________________________________________________________________________

        private void cargaRelacionHojaRutaRMA(DataGridView dgvConsultarLote)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                int index = 0;
                String query = "";

                foreach (DataGridViewRow row in dgvConsultarLote.Rows)
                {
                    try
                    {
                        query = "SELECT identificador, rma FROM hoja_ruta_especiales WHERE rma = '" + row.Cells["consultar_rma"].Value.ToString() + "'";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {

                            mySqlDataReader.Read();
                            {
                                index = dgvHojasRutaRMA.Rows.Add();

                                dgvHojasRutaRMA.Rows[index].Cells["rma_relacion"].Value = mySqlDataReader["rma"].ToString(); ;
                                dgvHojasRutaRMA.Rows[index].Cells["hojaRuta_relacion"].Value = mySqlDataReader["identificador"].ToString(); ;
                            }
                        }
                        mySqlDataReader.Close();
                    }
                    catch (NullReferenceException) { }
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al consultar la relación entre hojas de ruta y RMA's. Por favor, contacte con FTP Computers",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }
    }
}
