using Gestor_Monal.controller;
using MySql.Data.MySqlClient;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Gestor_Monal_prueba.view
{
    //Ventana que muestra las cabeceras de los RMAs al hacer click en el DataGridView de consultar camión
    public partial class Mostrar_Cabeceras : Form
    {
        //Variables de conexion.
        private MySqlConnection mySqlConection = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;
        private MySqlDataReader mySqlDataReader;

        private String query;
        private int idCamion, idUsuario;

        public Mostrar_Cabeceras(int idCamion)
        {
            InitializeComponent();

            this.idCamion = idCamion;

            mostrarCabecera();

            pnlCabeceras.Visible = true;
        }

        public Mostrar_Cabeceras(MySqlDataReader mySqlDataReader, int idUsuario)
        {
            InitializeComponent();

            this.mySqlDataReader = mySqlDataReader;
            this.idUsuario = idUsuario;

            inicializaReferenciasFueraTiempo();

            pnlReferenciasFueraTiempo.Visible = true;
        }

        private void mostrarCabecera()
        {
            dgv_cabeceras.Rows.Clear();

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                //Carga los datos de la cabecera
                query = "SELECT cabeceras_rma.numPedido, cabeceras_rma.rma, cabeceras_rma.udTotalesPedido, clientes.nombre, pallet_lote.numero_pallet " +
                               "FROM cabeceras_rma " +
                               "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                               "INNER JOIN linea_camion ON cabeceras_rma.rma = linea_camion.rma " +
                               "INNER JOIN pallet_lote ON cabeceras_rma.rma = pallet_lote.rma " +
                               "WHERE linea_camion.idCamion = '" + idCamion + "'" +
                               "GROUP BY numPedido";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {
                        int numPedido = int.Parse(mySqlDataReader["numPedido"].ToString());
                        String rma = mySqlDataReader["rma"].ToString();
                        String udTotalesPedido = mySqlDataReader["udTotalesPedido"].ToString();
                        String nombre = mySqlDataReader["nombre"].ToString();

                        //Los añade a la tabla
                        index = dgv_cabeceras.Rows.Add();

                        dgv_cabeceras.Rows[index].Cells["cabecera_rma"].Value = rma;
                        dgv_cabeceras.Rows[index].Cells["cabecera_udTotalesAlbaran"].Value = udTotalesPedido;
                        dgv_cabeceras.Rows[index].Cells["cabecera_nombre"].Value = nombre;
                    }

                    try
                    {
                        //A veces justo el último RMA del camión ha tenido dos entradas, por lo que sale el número del pallet de la siguiente
                        //forma: 8/15 1/7, así que se mostraba incorrecto, por lo que si tiene más de 3 tokens al separarlo por '/', lo separaré
                        //primero por ' ' y luego por '/'
                        String numero_pallet = "";
                        if (mySqlDataReader["numero_pallet"].ToString().Split('/').Length > 2)
                        {
                            numero_pallet = mySqlDataReader["numero_pallet"].ToString().Split(' ')[0].Split('/')[1];
                        }
                        else
                        {
                            numero_pallet = mySqlDataReader["numero_pallet"].ToString().Split('/')[1];
                        }

                        lblTotalPallets_cabeceras.Text = numero_pallet;
                    }
                    catch (IndexOutOfRangeException)
                    {
                        /*
                        MessageBox.Show("No se puede calcular el número de pallets dentro del camión.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        */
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

        private void pnlQuitarRMA_cabecera_Click(object sender, EventArgs e)
        {
            int error = 0, numEntrada = 0;

            if (dgv_cabeceras.SelectedRows.Count == 0)
            {
                error = 1; goto fin;
            }

            if (dgv_cabeceras.SelectedRows.Count > 1)
            {
                error = 2; goto fin;
            }

            String rma = dgv_cabeceras.SelectedRows[0].Cells["cabecera_rma"].Value.ToString();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            query = "SELECT estado FROM cabeceras_rma WHERE rma = '" + rma + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                if (mySqlDataReader["estado"].ToString() != "En camino")
                {
                    mySqlDataReader.Close();

                    error = 3; goto fin;
                }
            }
            mySqlDataReader.Close();

            DialogResult confirm = MessageBox.Show("¿Estás seguro que quieres eliminar este RMA del camión?", "Aviso", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if (confirm == DialogResult.Yes)
            {
                query = "SELECT numEntrada FROM linea_camion WHERE idCamion = '" + idCamion + "' AND rma = '" + rma + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                //Carga los datos de la cabecera
                query = "SELECT numEntrada FROM linea_camion WHERE idCamion = '" + idCamion + "' AND rma = '" + rma + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString());
                }
                mySqlDataReader.Close();

                if (numEntrada == 1)
                {
                    query = "UPDATE cabeceras_rma SET numEntradas = 0, estado = 'En proceso' WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
                else
                {
                    query = "UPDATE cabeceras_rma SET numEntradas = (numEntradas-1) WHERE rma = '" + rma + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                }

                query = "DELETE FROM linea_camion WHERE rma = '" + rma + "' AND idCamion = '" + idCamion + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();
            }

        fin:
            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        //_________________________________________________________Referencias fuera de tiempo_________________________________________________________


        private void inicializaReferenciasFueraTiempo()
        {
            int index;

            //Viene el reader cargado de antes, se lo paso al constructor de la clase
            while (mySqlDataReader.Read())
            {
                index = dgvReferenciasFueraTiempo.Rows.Add();

                dgvReferenciasFueraTiempo.Rows[index].Cells["id_referenciaFueraTiempo"].Value = mySqlDataReader["id"].ToString();
                dgvReferenciasFueraTiempo.Rows[index].Cells["referencia_referenciaFueraTiempo"].Value = mySqlDataReader["referencia"].ToString();
                dgvReferenciasFueraTiempo.Rows[index].Cells["tiempoMedio_referenciaFueraTiempo"].Value = mySqlDataReader["tiempoMedio"].ToString();
                dgvReferenciasFueraTiempo.Rows[index].Cells["tiempoTardado_referenciaFueraTiempo"].Value = mySqlDataReader["tiempoTardado"].ToString();
                dgvReferenciasFueraTiempo.Rows[index].Cells["tiempoExtra_referenciaFueraTiempo"].Value = mySqlDataReader["tiempoExtra"].ToString();
                dgvReferenciasFueraTiempo.Rows[index].Cells["explicacion_referenciaFueraTiempo"].Value = "";
            }
        }

        private void btnValidar_referenciasFueraTiempo_Click(object sender, EventArgs e)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            if(rtbExplicacion_referenciasFueraTiempo.Text != "")
            {
                query = "UPDATE entradas_personal SET explicacionFueraTiempo = '" + rtbExplicacion_referenciasFueraTiempo.Text + "' " +
               "WHERE idUsuario = '" + idUsuario + "' AND fecha = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();
            }
           

            foreach(DataGridViewRow row in dgvReferenciasFueraTiempo.Rows)
            {
                if (row.Cells["explicacion_referenciaFueraTiempo"].Value.ToString() != "")
                {
                    query = "UPDATE referencias_fuera_tiempo SET explicacion = '" + row.Cells["explicacion_referenciaFueraTiempo"].Value.ToString() + "' " +
                        "WHERE id = '" + row.Cells["id_referenciaFueraTiempo"].Value.ToString() + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            this.Close();
        }

        //______________________________________________________________________________________________________________________________________________
    }
}

