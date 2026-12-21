using Gestor_Monal.controller;
using Gestor_Monal_prueba.view;
using MySql.Data.MySqlClient;
using System;
using System.Windows.Forms;

namespace Gestor_Monal_prueba
{
    public partial class vntLogin : Form
    {
        public vntLogin()
        {
            InitializeComponent();
        }

        private void Login_FormClosed(object sender, FormClosedEventArgs e)
        {
            Application.Exit();
        }

        private MySqlConnection mySqlConection;
        private Connection connection = new Connection();

       public void login()
        {
            try
            {
                String username = "", permisoAddMaestro = "", permisoCambiarNombres = "";
                int idUser = 0;
                int privileges = 0;

                int error = 0;
                if (tbUser.ToString().Trim().Equals("") || tbPassword.ToString().Trim().Equals(""))
                {
                    error = 1; goto fin_login;
                }
                else
                {
                    String user = tbUser.Text.ToString().Trim();
                    String pass = Security.encryptString(tbPassword.Text.ToString().Trim(), Security.key, Security.iv);

                    //Consultamos los datos de LOGIN en Mysql para comprobar si los datos son correctos
                    String query = "SELECT username, idUser, privileges, permisoAddMaestro, permisoCambiarNombres " +
                        "FROM usuarios " +
                        "WHERE username LIKE '" + user + "' AND password LIKE '" + pass + "'";
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                    MySqlCommand mySqlCommand = new MySqlCommand(query, mySqlConection);
                    MySqlDataReader mySqlDataReader = mySqlCommand.ExecuteReader();
                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        username = mySqlDataReader.GetString("username").Trim();
                        idUser = int.Parse(mySqlDataReader.GetString("idUser"));
                        privileges = int.Parse(mySqlDataReader.GetString("privileges"));
                        permisoAddMaestro = mySqlDataReader.GetString("permisoAddMaestro");
                        permisoCambiarNombres = mySqlDataReader.GetString("permisoCambiarNombres");
                    }
                    else
                    {
                        error = 2; goto fin_login;
                    }
                    mySqlDataReader.Close();
                }

            //Control de errores
            fin_login:
                if (error > 0)
                {
                    switch (error)
                    {
                        case 1:
                            MessageBox.Show("Debe completar el usuario y la contraseña para acceder.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            break;
                        case 2:
                            MessageBox.Show("Usuario o Contraseña incorrecto",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;
                    }
                }
                else
                {
                    String user = idUser + ";" + privileges + ";" + username + ";" + permisoAddMaestro + ";" + permisoCambiarNombres;

                    Interfaz_Principal vista_interfazPrincipal = new Interfaz_Principal(user);
                    vista_interfazPrincipal.Show();

                    //No se podía cerrar la ventana por que cerraba todo el programa, por lo que teníamos que ponerla oculta
                    this.Visible = false;
                }
            
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al inciar sesión. Por favor, contacte con FTP Computers",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        private void btnLogin_Click(object sender, EventArgs e)
        {
            login();
        }

        private void vntLogin_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                login();
            }
        }
    }
}


