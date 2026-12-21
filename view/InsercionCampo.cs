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

namespace Gestor_Monal.view
{
    public partial class InsercionCampo : Form
    {
        //Variables de conexion.
        private MySqlConnection mySqlConection = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;

        private int idUsuario;
        private DataGridView dgv;

        public InsercionCampo(int idUsuario, DataGridView dgvConsultarPallet)
        {
            InitializeComponent();

            this.idUsuario = idUsuario;
            this.dgv = dgvConsultarPallet;

            tbNuevoNombre_cambiarNombrePallet.Text = dgvConsultarPallet.SelectedRows[0].Cells["nombre_consultarPallet"].Value.ToString();

            pnlCambiarNombrePallet.Visible = true;
        }

        public InsercionCampo(int idUsuario, DataGridView dgvConsultarTest, ComboBox cmbEntradas_consultarTest)
        {
            InitializeComponent();

            this.idUsuario = idUsuario;
            this.dgv = dgvConsultarTest;

            inicializaEntradas(cmbEntradas_consultarTest);

            pnlCambiarEntrada.Visible = true;
        }


        #region Cambiar nombre pallet

        private void btnConfirmar_cambiarNombrePallet_Click(object sender, EventArgs e)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "UPDATE pallets SET nombrePallet = '" + tbNuevoNombre_cambiarNombrePallet.Text + "' " +
                "WHERE idPallet = '" + dgv.SelectedRows[0].Cells["id_consultarPallet"].Value.ToString() + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                "('" + idUsuario + "', 'Cambiado el nombre del pallet con id: " + dgv.SelectedRows[0].Cells["id_consultarPallet"].Value.ToString() + " y nombre: " +
                 dgv.SelectedRows[0].Cells["nombre_consultarPallet"].Value.ToString() + " al nuevo nombre: " + tbNuevoNombre_cambiarNombrePallet.Text + "', " +
                "'" + DateTime.Now + "', 'Oficina')";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            dgv.SelectedRows[0].Cells["nombre_consultarPallet"].Value = tbNuevoNombre_cambiarNombrePallet.Text;

            MessageBox.Show("Nombre cambiado correctamente", "Gestor Monal", MessageBoxButtons.OK, MessageBoxIcon.Information);

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            this.Close();
        }

        #endregion

        #region Cambiar entrada

        private void inicializaEntradas(ComboBox cmbEntradas_consultarTest)
        {
            foreach(String entrada in cmbEntradas_consultarTest.Items)
            {
                if(entrada != "Todas")
                {
                    cmbEntradas_cambiarEntrada.Items.Add(entrada);
                }
            }
        }

        private void btnConfirmar_cambiarEntrada_Click(object sender, EventArgs e)
        {
            String query = "";

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            foreach(DataGridViewRow row in dgv.SelectedRows)
            {
                query = "UPDATE linea_test_productos SET numEntrada = '" + cmbEntradas_cambiarEntrada.Text.Split('-')[1].Substring(1) + "' " +
                    "WHERE idTest_linea = '" + row.Cells["id_consultarTest"].Value.ToString() + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                    "('" + idUsuario + "', 'Cambiada la entrada del producto con id: " + row.Cells["id_consultarTest"].Value.ToString() + ", " +
                    "CMMF: " + row.Cells["cmmf_consultarTest"].Value.ToString() + " y referencia: " + row.Cells["referencia_consultarTest"].Value.ToString() + 
                    " de la " + row.Cells["numEntrada_consultarTest"].Value.ToString() + " a la " + cmbEntradas_cambiarEntrada.Text.Split('-')[1].Substring(1) + "', " +
                    "'" + DateTime.Now + "', 'Oficina')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                row.Cells["numEntrada_consultarTest"].Value = cmbEntradas_cambiarEntrada.Text.Split('-')[1].Substring(1);
            }

            MessageBox.Show("Entrada cambiada correctamente", "Gestor Monal", MessageBoxButtons.OK, MessageBoxIcon.Information);

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            this.Close();
        }

        #endregion
    }
}
