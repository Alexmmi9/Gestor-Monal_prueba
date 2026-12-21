using Gestor_Monal.controller;
using MySql.Data.MySqlClient;
using System;
using System.Windows.Forms;

namespace Gestor_Monal_prueba.view
{
    public partial class Ajustes : Form
    {
        //Variables de acceso a base de datos.
        private MySqlConnection mySqlConection;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;
        private MySqlDataReader mySqlDataReader;

        private int idUser;
        private String query;

        public Ajustes(String nombreUser, int idUser)
        {
            InitializeComponent();

            lblUsuario_ajustes.Text = idUser + ". " + nombreUser;
            this.idUser = idUser;
        }

        //Valida que toda la información introducida esté correcta y la actualiza.
        private void btnConfirmar_ajustes_Click(object sender, EventArgs e)
        {
            try
            {
                int error = 0;
                String oldPass, newPass, confirmPass;

                if(tbOld_pass.Text.Trim().Equals("") || tbNew_pass.Text.Trim().Equals("") || tbConfirm_pass.Text.Trim().Equals(""))
                {
                    error = 1; goto fin_ajustes;
                }

                //Encripta las contraseñas, la antigua para compararla en la BBDD y la nueva para guardarla encriptada
                oldPass = Security.encryptString(tbOld_pass.Text.ToString().Trim(), Security.key, Security.iv);
                newPass = Security.encryptString(tbNew_pass.Text.ToString().Trim(), Security.key, Security.iv);
                confirmPass = Security.encryptString(tbConfirm_pass.Text.ToString().Trim(), Security.key, Security.iv);

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT username FROM usuarios WHERE password = '" + oldPass + "' AND idUser = " + idUser;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                //Si no tiene filas significa que la contraseña antigua no coincide
                if (!mySqlDataReader.HasRows)
                {
                    error = 2; goto fin_ajustes;
                }

                mySqlDataReader.Close();

                //En caso de que si coincidan los datos comprueba si las contraseñas nuevas coinciden, para asegurar que el usuario no se ha equivocado escribiéndola
                if (newPass.Equals(confirmPass))
                {
                    query = "UPDATE usuarios SET password = '" + newPass + "' WHERE idUser = " + idUser;
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
                else
                {
                    error = 3; goto fin_ajustes;
                }

            //Control de errores
            fin_ajustes:
                if (error > 0)
                {
                    switch (error)
                    {
                        case 1:
                            MessageBox.Show("Debe completar todos los campos para poder actualizar la contraseña.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            break;
                        case 2:
                            MessageBox.Show("Contraseña antigua incorrecta.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;
                        case 3:
                            MessageBox.Show("Las contraseñas no coinciden.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;
                    }
                }
                else
                {
                    MessageBox.Show("Contraseña actualizada con exito.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    this.Close();
                }
            } catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al cambiar la contraseña. Por favor, contacte con FTP Computers",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }
    }
}
