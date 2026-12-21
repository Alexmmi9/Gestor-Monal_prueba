using Gestor_Monal.controller;
using MySql.Data.MySqlClient;
using System;
using System.Windows.Forms;

namespace Gestor_Monal_prueba.view
{
                                            //GRAN COMENTARIOS PUSISTE ALVARO, MUY DESCRIPTIVOS!!!!!!!!!!!!!!
    public partial class Usuarios : Form
    {
        //Variables de acceso a base de datos.
        private MySqlConnection mySqlConection;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;
        private MySqlDataReader mySqlDataReader;

        private String query;

        public Usuarios()
        {
            InitializeComponent();

            rellenarComboBoxInsertar();
        }

        
        private void tabUsuarios_SelectedIndexChanged(object sender, EventArgs e)
        {
            switch (tabUsuarios.SelectedTab.Text)
            {
                case "Crear":
                    rellenarComboBoxInsertar();
                    break;
                case "Modificar":
                    rellenarComboBoxModificar();
                    break;
                case "Eliminar":
                    rellenarComboBoxBorrar();
                    break;
            }
        }

        //Rellenamos 
        private void rellenarComboBoxInsertar()
        {
            cmbPrivilegio_crear.Items.Clear();
            cmbPrivilegio_crear.Items.Add("Admin");
            cmbPrivilegio_crear.Items.Add("Empleado");
        }

        //Rellenamos 
        private void rellenarComboBoxModificar()
        {
            cmbPrivilegio_modificar.Items.Clear();
            cmbUser_modificar.Items.Clear();
            cmbPrivilegio_modificar.Items.Add("Admin");
            cmbPrivilegio_modificar.Items.Add("Empleado");

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT username FROM usuarios";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {

                        String username = mySqlDataReader["username"].ToString();
                        cmbUser_modificar.Items.Add(username);
                    }
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar los usuarios. Por favor, contacte con FTP Computers",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        //Rellenamos 
        private void rellenarComboBoxBorrar()
        {
            cmbUser_eliminar.Items.Clear();

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT username FROM usuarios";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {

                        String username = mySqlDataReader["username"].ToString();
                        cmbUser_eliminar.Items.Add(username);
                    }
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cargar los usuarios. Por favor, contacte con FTP Computers",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
            
        }

        private void btnConfirmar_crear_Click(object sender, EventArgs e)
        {
            int error=0;
            try
            {
                if(tbUser_crear.Text == "" || tbPass_crear.Text == "" || (cmbPrivilegio_crear.Text != "Admin" && cmbPrivilegio_crear.Text != "Empleado"))
                {
                    error = 1; goto finMetodo;
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String username = tbUser_crear.Text;
                String password = Security.encryptString(tbPass_crear.Text.ToString().Trim(), Security.key, Security.iv);
                int privileges = 0;
                if (cmbPrivilegio_crear.Text == "Admin")
                {
                    privileges = 1;
                }

                query = "INSERT INTO usuarios (username, password, privileges)" +
                           " VALUES ('" + username + "', '" + password + "', '" + privileges + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

            finMetodo:

                switch (error)
                {
                    case 0:
                        MessageBox.Show("Usuario creado correctamente",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        tbUser_crear.Text = "";
                        tbPass_crear.Text = "";
                        cmbPrivilegio_crear.Text = "";
                        break;

                    case 1:
                        MessageBox.Show("Es necesario rellenar todos los campos para crear un nuevo usuario.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al insertar un nuevo usuario. Por favor, contacte con FTP Computers",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void btnConfirmar_modificar_Click(object sender, EventArgs e)
        {
            int error = 0;
            try
            {
                if (cmbUser_modificar.Text == "" || cmbPrivilegio_modificar.Text == "")
                {
                    error = 1; goto finMetodo;
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String username = cmbUser_modificar.Text;
                int privileges = 0;
                if (cmbPrivilegio_modificar.Text == "Admin")
                {
                    privileges = 1;
                }

                query = "UPDATE usuarios SET privileges = " + privileges + " WHERE username = '" + username + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();


            finMetodo:

                switch (error)
                {
                    case 0:
                        MessageBox.Show("Usuario modificado correctamente",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        cmbUser_modificar.Text = "";
                        cmbPrivilegio_modificar.Text = "";
                        rellenarComboBoxModificar();
                        break;

                    case 1:
                        MessageBox.Show("Es necesario rellenar todos los campos para modificar un usuario.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception)
            {
                error = 1;
                MessageBox.Show("Ha ocurrido un error al modificar este usuario. Por favor, contacte con FTP Computers",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void btnConfirmar_eliminar_Click(object sender, EventArgs e)
        {
            int error = 0;
            try
            {
                if (cmbUser_eliminar.Text == "")
                {
                    error = 1; goto finMetodo;
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String username = cmbUser_eliminar.Text;

                DialogResult confirmar = MessageBox.Show("¿Está seguro que desea eliminar este usuario?","Confirmar", MessageBoxButtons.YesNo);

                if(confirmar == DialogResult.Yes)
                {
                    query = "DELETE FROM usuarios WHERE username = '" + username + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
                else
                {
                    error = 2;
                }
                

            finMetodo:

                switch (error)
                {
                    case 0:
                        MessageBox.Show("Usuario eliminado correctamente",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        cmbUser_eliminar.Text = "";
                        rellenarComboBoxBorrar();
                        break;

                    case 1:
                        MessageBox.Show("Es necesario especificar un usuario para eliminarlo.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        break;
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al eliminar este usuario. Por favor, contacte con FTP Computers",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void btnResetPassword_modificar_MouseHover(object sender, EventArgs e)
        {
            ToolTip toolTip = new ToolTip();
            toolTip.Show("Resetear la contraseña del usuario especificado a 1234.", btnResetPassword_modificar);
        }

        private void btnResetPassword_modificar_Click(object sender, EventArgs e)
        {
            DialogResult confirm = MessageBox.Show("¿Estás segura de que deseas resetear la contraseña del usuario: " + cmbUser_modificar.Text + " a 1234?",
                "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if(confirm == DialogResult.Yes)
            {
                try
                {
                    String newPass = Security.encryptString("1234", Security.key, Security.iv);

                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    query = "UPDATE usuarios SET password = '" + newPass + "' WHERE username = '" + cmbUser_modificar.Text + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                    

                
                    MessageBox.Show("Contraseña reseteada con éxito.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    this.Close();
                }
                catch (Exception)
                {
                    MessageBox.Show("Ha ocurrido un error al resetear la contraseña. Por favor, contacte con FTP Computers",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                }
            }
        }
    }
}
