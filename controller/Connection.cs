using MySql.Data.MySqlClient;
using System;
using System.Windows.Forms;

namespace Gestor_Monal.controller
{
    class Connection
    {
        /*
        public static String serverSql = "127.0.0.1";
        public static String bbddName = "prueba_01";
        public static String username = "prueba_app";
        public static String password = "1234";
        */
        
        public static String serverSql = "127.0.0.1";
        public static String bbddName = "prueba_entradas";
        public static String username = "root";
        public static String password = "";
        
        //--------------------------------------------------

        private MySqlConnection mySqlConnection;

        public MySqlConnection conectar_mysql()
        {
            try
            {
                String cadena_conexion_mysql = "Server=" + serverSql + ";Database=" + bbddName + ";Uid=" + username + ";Password=" + password + ";SSL Mode=None;";
                mySqlConnection = new MySqlConnection(cadena_conexion_mysql);
                mySqlConnection.Open();
                return mySqlConnection;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error al conectar con la base de datos\n" + ex.Message);
                return null;
            }
        }

        public void desconectar_mysql(MySqlConnection conexion)
        {
            try
            {
                if (conexion != null)
                {
                    conexion.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error al desconectar con la base de datos\n" + ex.Message);
            }
        }
    }
}
