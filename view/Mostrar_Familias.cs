using Gestor_Monal.controller;
using MySql.Data.MySqlClient;
using System;
using System.Windows.Forms;

namespace Gestor_Monal_prueba.view
{
    public partial class Mostrar_Familias : Form
    {

        private MySqlConnection mySqlConection = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;
        private MySqlDataReader mySqlDataReader;

        private String query;
        private DataGridViewCellEventArgs cellClicked;
        private DataGridView dgv;

        public Mostrar_Familias()
        {
            InitializeComponent();
            this.Text = "Consultar maestro";
            pnlMaestro.Visible = true;
        }
        
        public Mostrar_Familias(DataGridView dgv, DataGridViewCellEventArgs cellClicked)
        {
            InitializeComponent();

            this.Text = "Especificación familias";
            pnlMostrarFamilias.Visible = true;

            this.cellClicked = cellClicked;
            this.dgv = dgv;
            dgvFamilias.Rows.Clear();

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }


                query = "SELECT idFamilia, nombreFamilia FROM familias";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int index = 0;
                    while (mySqlDataReader.Read())
                    {
                        int idFamilia = int.Parse(mySqlDataReader["idFamilia"].ToString());
                        String nombreFamilia = mySqlDataReader["nombreFamilia"].ToString();                     

                        index = dgvFamilias.Rows.Add();

                        dgvFamilias.Rows[index].Cells["id_familia"].Value = idFamilia;
                        dgvFamilias.Rows[index].Cells["nombre_familia"].Value = nombreFamilia;
                    }
                }
                mySqlDataReader.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al cargar las famílias. Por favor, contacte con FTP Computers",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Console.WriteLine(ex.Message);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }



        private void dgv_familias_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int idFamilia = int.Parse(dgvFamilias.Rows[e.RowIndex].Cells["id_familia"].Value.ToString());
                String nombreFamilia = dgvFamilias.Rows[e.RowIndex].Cells["nombre_familia"].Value.ToString();
                dgv.Rows[cellClicked.RowIndex].Cells["familia_vo"].Value = idFamilia + ". " + nombreFamilia;
                this.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar el número de la familia. Por favor, contacte con FTP Computers",
                               "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        //____________________________________________ CONSULTA FICHERO MAESTRO ___________________________________________________
        private void btnBuscarDescripcion_maestro_Click(object sender, EventArgs e)
        {
            int index = 0;
            dgvMaestro_maestro.Rows.Clear();

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT cmmf, referencia, descripcion FROM lineas_rma WHERE descripcion LIKE '%" + tbDescripcion_maestro.Text + "%' " +
                "GROUP BY descripcion ORDER BY descripcion";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    index = dgvMaestro_maestro.Rows.Add();
                    dgvMaestro_maestro.Rows[index].Cells["cmmf_maestro"].Value = mySqlDataReader["cmmf"].ToString();
                    dgvMaestro_maestro.Rows[index].Cells["referencia_maestro"].Value = mySqlDataReader["referencia"].ToString();
                    dgvMaestro_maestro.Rows[index].Cells["descripcion_maestro"].Value = mySqlDataReader["descripcion"].ToString();
                }
            }
            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        private void tbDescripcion_maestro_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                btnBuscarDescripcion_maestro_Click(sender, e);
            }
        }
    }
}
