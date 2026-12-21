using ExcelDataReader;
using Gestor_Monal.view;
using Gestor_Monal_prueba.controller;
using MySql.Data.MySqlClient;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace Gestor_Monal.controller
{
    class ReadExcel
    {
        private MySqlConnection mySqlConnection = null;
        private MySqlConnection mySqlConnection2 = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand, mySqlCommand2;
        private MySqlDataReader mySqlDataReader;

        private String filePath;
        private int idUsuario;
        private int error = 0;

        public ReadExcel(String filePath, int idUsuario, int error, TextBox tbNumCamion, DateTimePicker dtpFechaCamion, ComboBox cmbEmpresaTransporte)
        {
            this.filePath = filePath;
            this.idUsuario = idUsuario;
            this.error = error;

            String minusFilePath = filePath.ToLower();

            if(minusFilePath.Contains("hoja-de-ruta"))
            {
                hojaRutaMM();
            }
            else if (minusFilePath.Contains("groupe seb"))
            {
                hojaRutaCorteIngles();
            }
            else if (minusFilePath.Contains("seb_logistica"))
            {
                hojaRutaPortugal();
            }
            else if (minusFilePath.Contains("acer"))
            {
                hojaRutaAcer("Acer");
            }
            else if (minusFilePath.Contains("attento"))
            {
                hojaRutaAcer("Attento");
            }
            else if (minusFilePath.Contains("worten"))
            {
                hojaRutaAcer("Worten");
            }
            else if (minusFilePath.Contains("roturas"))
            {
                hojaRutaRoturas(tbNumCamion, dtpFechaCamion, cmbEmpresaTransporte);
            }
            else if (minusFilePath.Contains("dtc"))
            {
                hojaRutaDtc(tbNumCamion, dtpFechaCamion, cmbEmpresaTransporte);
            }
            else if (minusFilePath.Contains("doa") || minusFilePath.Contains("templat"))
            {
                hojaRutaSaftielTVPrincipe();
            }
            else if (minusFilePath.Contains("tsc_recolha"))
            {
                hojaRutaWortenPortugal();
            }
        }

        public ReadExcel(String filePath)
        {
            actualizaDestinoCMMF(filePath);
        }

        public ReadExcel(int idUsuario)
        {
            this.idUsuario = idUsuario;
        }

        private void hojaRutaMM()
        {
            try
            {
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Ejemplos de acceso a datos
                        DataTable table = result.Tables[0];

                        if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                        String[] fileName = filePath.Split('\\');

                        String numeroV = fileName[(fileName.Length) - 1].Substring(13);
                        numeroV = numeroV.Split('.')[0];
                        String query = "";
                        String today = DateTime.Today.ToString("d");

                        foreach (DataRow row in table.Rows)
                        {
                            if (row != table.Rows[0])
                            {

                                query = "SELECT rma " +
                                   "FROM hoja_ruta_especiales " +
                                   "WHERE rma = '" + row[5].ToString() + "' AND identificador = '" + numeroV + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (!mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Close();

                                    query = "INSERT INTO hoja_ruta_especiales (identificador, rma, tipo, fecha, idUsuario, idCamion) VALUES " +
                                        "('" + numeroV + "', '" + row[5].ToString() + "', 'mm', '" + today + "', '" + idUsuario + "', '0')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "SELECT linea_camion.numEntrada " +
                                      "FROM linea_camion " +
                                      "WHERE linea_camion.rma = '" + row[5].ToString() + "' " +
                                      "ORDER BY linea_camion.numEntrada DESC LIMIT 1";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlDataReader = mySqlCommand.ExecuteReader();

                                    int numEntrada = 1;

                                    if (mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Read();
                                        numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString()) + 1;
                                    }
                                    mySqlDataReader.Close();

                                    query = "INSERT INTO linea_camion (idCamion, rma, numBultos, numEntrada) VALUES " +
                                        "('0', '" + row[5].ToString() + "', '1', '" + numEntrada + "')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                        "('" + idUsuario + "', 'Relacionado el RMA: " + row[5].ToString() + " con la hoja de ruta de Media Markt: " + numeroV + "', " +
                                        "'" + DateTime.Now + "', 'Oficina')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                else
                                {
                                    mySqlDataReader.Close();
                                }
                            }
                        }

                        MessageBox.Show("Hoja de ruta importada correctamente.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        error = 0;

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUsuario + "', 'Hoja de ruta de Media Markt importada correctamente. Archivo: " + filePath + "', " +
                            "'" + DateTime.Now + "', 'Oficina')";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                }
            }
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al importar la hoja de ruta de MM. Contacte con FTP Computers.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }

        /* ___________________________HOJA DE RUTA FORMATO QUE IBA A SER EL NUEVO PERO AL FINAL NO, YA LO GUARDAMOS POR SI ACASO____________________________
        private void hojaRutaPortugal()
        {
            try
            {
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Accedemos a la segunda tabla, que se trata de la segunda hoja del Excel
                        DataTable table = result.Tables[0];

                        if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                        String query = "";
                        String identificadorPallet = "";
                        String guiaSalida = "";
                        String today = DateTime.Today.ToString("d");
                        Boolean entrar = false;

                        foreach (DataRow row in table.Rows)
                        {
                            if (row == table.Rows[8] || entrar)
                            {
                                entrar = true;

                                if(row[4].ToString() != "")
                                {
                                    guiaSalida = row[4].ToString();
                                }

                                if(row[5].ToString() != "")
                                {
                                    identificadorPallet = guiaSalida + "-" + row[5].ToString();
                                }

                                if(row[6].ToString() != "")
                                {
                                    query = "SELECT rma " +
                                       "FROM hoja_ruta_especiales " +
                                       "WHERE rma = '" + row[6].ToString() + "' AND identificador = '" + identificadorPallet + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlDataReader = mySqlCommand.ExecuteReader();

                                    if (!mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Close();

                                        query = "INSERT INTO hoja_ruta_especiales (identificador, rma, tipo, fecha, idUsuario, idCamion) VALUES " +
                                            "('" + identificadorPallet + "', '" + row[6].ToString() + "', 'portugal', '" + today + "', '" + idUsuario + "', '0')";
                                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                        mySqlCommand.ExecuteNonQuery();

                                        query = "SELECT linea_camion.numEntrada " +
                                          "FROM linea_camion " +
                                          "WHERE linea_camion.rma = '" + row[6].ToString() + "' " +
                                          "ORDER BY linea_camion.numEntrada DESC LIMIT 1";
                                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                        mySqlDataReader = mySqlCommand.ExecuteReader();

                                        int numEntrada = 1;

                                        if (mySqlDataReader.HasRows)
                                        {
                                            mySqlDataReader.Read();
                                            numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString()) + 1;
                                        }
                                        mySqlDataReader.Close();

                                        query = "INSERT INTO linea_camion (idCamion, rma, numBultos, numEntrada) VALUES " +
                                            "('0', '" + row[6].ToString() + "', '1', '" + numEntrada + "')";
                                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                        mySqlCommand.ExecuteNonQuery();
                                    }
                                    else
                                    {
                                        mySqlDataReader.Close();
                                    }
                                }
                            }
                        }

                        MessageBox.Show("Hoja de ruta importada correctamente.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        error = 0;
                    }
                }
            }
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al importar la hoja de ruta de Portugal. Contacte con FTP Computers.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }
        */

        private void hojaRutaPortugal()
        {
            //try
            //{
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Accedemos a la segunda tabla, que se trata de la segunda hoja del Excel
                        DataTable table = result.Tables[0];

                        if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                        String query = "";
                        String identificadorPallet = "";
                        String guiaSalida = "";
                        String today = DateTime.Today.ToString("d");
                        Boolean entrar = false;

                        foreach (DataRow row in table.Rows)
                        {
                            if (row == table.Rows[5] || entrar)
                            {
                                entrar = true;

                                if (row[1].ToString() != "")
                                {
                                    guiaSalida = row[1].ToString();
                                }

                                if (row[2].ToString() != "")
                                {
                                    identificadorPallet = guiaSalida + "-" + row[2].ToString();
                                }

                                if (row[3].ToString() != "")
                                {
                                    query = "SELECT rma " +
                                       "FROM hoja_ruta_especiales " +
                                       "WHERE rma = '" + row[3].ToString() + "' AND identificador = '" + identificadorPallet + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlDataReader = mySqlCommand.ExecuteReader();

                                    if (!mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Close();

                                        query = "INSERT INTO hoja_ruta_especiales (identificador, rma, tipo, fecha, idUsuario, idCamion) VALUES " +
                                            "('" + identificadorPallet + "', '" + row[3].ToString() + "', 'portugal', '" + today + "', '" + idUsuario + "', '0')";
                                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                        mySqlCommand.ExecuteNonQuery();

                                        query = "SELECT linea_camion.numEntrada " +
                                          "FROM linea_camion " +
                                          "WHERE linea_camion.rma = '" + row[3].ToString() + "' " +
                                          "ORDER BY linea_camion.numEntrada DESC LIMIT 1";
                                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                        mySqlDataReader = mySqlCommand.ExecuteReader();

                                        int numEntrada = 1;

                                        if (mySqlDataReader.HasRows)
                                        {
                                            mySqlDataReader.Read();
                                            numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString()) + 1;
                                        }
                                        mySqlDataReader.Close();

                                        query = "INSERT INTO linea_camion (idCamion, rma, numBultos, numEntrada) VALUES " +
                                            "('0', '" + row[3].ToString() + "', '1', '" + numEntrada + "')";
                                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                        mySqlCommand.ExecuteNonQuery();

                                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                        "('" + idUsuario + "', 'Relacionado el RMA: " + row[3].ToString() + " con la hoja de ruta de Portugal: " + identificadorPallet + "', " +
                                        "'" + DateTime.Now + "', 'Oficina')";
                                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                        mySqlCommand.ExecuteNonQuery();
                                    }
                                    else
                                    {
                                        mySqlDataReader.Close();
                                    }
                                }
                            }
                        }

                        MessageBox.Show("Hoja de ruta importada correctamente.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        error = 0;

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUsuario + "', 'Hoja de ruta de Portugal importada correctamente. Archivo: " + filePath + "', " +
                            "'" + DateTime.Now + "', 'Oficina')";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                }
            /*}
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al importar la hoja de ruta de Portugal. Contacte con FTP Computers.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }*/
        }

        private void hojaRutaCorteIngles()
        {
            try
            {
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Accedemos a la segunda tabla, que se trata de la segunda hoja del Excel
                        DataTable table = result.Tables[0];

                        if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                        String today = DateTime.Today.ToString("d");
                        String query = "";
                        List<String> arrRMAs = new List<String>();

                        foreach (DataRow row in table.Rows)
                        {
                            if (row[1].ToString() != "Dpto")
                            {
                                if (row[14].ToString() != "")
                                {
                                    if (!arrRMAs.Contains(row[14].ToString()))
                                    {
                                        arrRMAs.Add(row[14].ToString());
                                    }   
                                }
                            }
                        }

                        for(int i = 0; i < arrRMAs.Count; i++)
                        {
                                query = "SELECT linea_camion.numEntrada " +
                                  "FROM linea_camion " +
                                  "WHERE linea_camion.rma = '" + arrRMAs[i] + "' " +
                                  "ORDER BY linea_camion.numEntrada DESC LIMIT 1";
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                int numEntrada = 1;

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();
                                    numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString()) + 1;
                                }
                                mySqlDataReader.Close();

                                query = "INSERT INTO linea_camion (idCamion, rma, numBultos, numEntrada) VALUES " +
                                    "('0', '" + arrRMAs[i] + "', '1', '" + numEntrada + "')";
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlCommand.ExecuteNonQuery();

                                query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                    "('" + idUsuario + "', 'Asignado el RMA: " + arrRMAs[i] + " al carrito del camión en curso importando hoja de ruta de ECI', " +
                                    "'" + DateTime.Now + "', 'Oficina')";
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlCommand.ExecuteNonQuery();
                        }

                        MessageBox.Show("Hoja de ruta importada correctamente.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        error = 0;

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUsuario + "', 'Hoja de ruta de ECI importada correctamente. Archivo: " + filePath + "', " +
                            "'" + DateTime.Now + "', 'Oficina')";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                }
            }
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (System.IO.IOException)
            {
                MessageBox.Show("El archivo seleccionado se encuentra en uso, ciérrelo primero y luego vuelva a pulsar el botón de importar.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al importar la hoja de ruta de Corte Inglés. Contacte con FTP Computers.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }

        public void actualizaMaestro()
        {
            //try{
                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                String ruta = Directory.GetCurrentDirectory() + "\\excel\\Maestro_new.xlsx";

                using (var stream = File.Open(ruta, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream)) 
                    {
                        var result = reader.AsDataSet();
                        // Accedemos a la segunda tabla, que se trata de la segunda hoja del Excel
                        DataTable table = result.Tables[0];

                        int filas = table.Rows.Count;

                        Progreso progreso = new Progreso(filas, "Actualizando maestro... (Puede tardar unos minutos)");
                        progreso.Show();
                        ProgressBar pbEstado = progreso.progressBarEstado;

                        String query = "";
                        MySqlDataReader mySqlDataReader;
                        Boolean entrar = true;

                        foreach (DataRow row in table.Rows)
                        {
                            if (entrar)
                            {
                            
                                query = "SELECT cmmf, estadoSAP FROM ref_cmmf_fam WHERE cmmf = '" + row[0].ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();
                                
                                if (!mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Close();

                                    int codigoSubFamilia = int.Parse(row[15].ToString());

                                    query = "SELECT codigoFamilia FROM ref_cmmf_fam WHERE codigoSubFamilia = " +
                                        "'" + codigoSubFamilia + "' LIMIT 1";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlDataReader = mySqlCommand.ExecuteReader();

                                    int codigoFamilia = 0;

                                    if (mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Read();

                                        codigoFamilia = int.Parse(mySqlDataReader["codigoFamilia"].ToString());
                                    }
                                    else
                                    {
                                        codigoFamilia = 53;
                                    }
                                    mySqlDataReader.Close();

                                    query = "INSERT INTO ref_cmmf_fam (cmmf, referenciaProducto, codigoFamilia, codigoSubFamilia, familiaCorrecta, estadoSAP) VALUES " +
                                        "('" + row[0].ToString() + "', '" + row[11].ToString() + "', '" + codigoFamilia + "', '" + codigoSubFamilia + "', '1', '')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                mySqlDataReader.Close();
                            }

                            pbEstado.Increment(1);
                        }

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                        "('" + idUsuario + "', 'Actualizado el fichero maestro de artículos', '" + DateTime.Now + "', 'Oficina')";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();

                        MessageBox.Show("Fichero maestro actualizado correctamente.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        progreso.Close();
                    }
                }
            /*
            }
            catch (FileNotFoundException)
            {
                MessageBox.Show("No se ha encontrado el archivo maestro.xlsx en la carpeta " + Directory.GetCurrentDirectory() + "\\excel\\",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al actualizar el fichero maestro. Contacte con FTP Computers.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
            */
        }

        public void actualizaFamilias()
        {
            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }
            if (mySqlConnection2 == null) { mySqlConnection2 = connection.conectar_mysql(); }

            String query = "SELECT cmmf, codigoFamilia FROM ref_cmmf_fam";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    query = "UPDATE ref_cmmf_fam_new SET codigoFamilia = '" + mySqlDataReader["codigoFamilia"].ToString() + "' WHERE cmmf = '" + mySqlDataReader["cmmf"].ToString() + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConnection2);
                    mySqlCommand2.ExecuteNonQuery();
                }
            }
            mySqlDataReader.Close();
        }

        public void actualizaStatusEntreDosTablas()
        {
            if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }
            if (mySqlConnection2 == null) { mySqlConnection2 = connection.conectar_mysql(); }

            String query = "SELECT cmmf, estadoSAP FROM ref_cmmf_fam";
            mySqlCommand = new MySqlCommand(query, mySqlConnection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    if (mySqlDataReader["estadoSAP"].ToString() != "")
                    {
                        query = "UPDATE ref_cmmf_fam_new SET estadoSAP = '" + mySqlDataReader["estadoSAP"].ToString() + "' WHERE cmmf = '" + mySqlDataReader["cmmf"].ToString() + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConnection2);
                        mySqlCommand2.ExecuteNonQuery();
                    }
                }
            } 
            mySqlDataReader.Close();
        }

        public void actualizaMaestro2()
        {
            try
            {
                if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                String ruta = Directory.GetCurrentDirectory() + "\\excel\\Libro6.xlsx";

                using (var stream = File.Open(ruta, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Accedemos a la segunda tabla, que se trata de la segunda hoja del Excel
                        DataTable table = result.Tables[0];

                        int filas = table.Rows.Count;

                        Progreso progreso = new Progreso(filas, "Actualizando maestro... (Puede tardar unos minutos)");
                        progreso.Show();
                        ProgressBar pbEstado = progreso.progressBarEstado;

                        String query = "";

                        foreach (DataRow row in table.Rows)
                        {

                            query = "UPDATE ref_cmmf_fam SET estadoSAP = 'ZB' WHERE cmmf = '" + row[1].ToString() + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConnection);
                            mySqlCommand.ExecuteNonQuery();


                            /*
                            query = "SELECT cmmf FROM ref_cmmf_fam WHERE cmmf = '" + row[5].ToString() + "'";
                            mySqlCommand = new MySqlCommand(query, mySqlConnection);
                            mySqlDataReader = mySqlCommand.ExecuteReader();

                            if (mySqlDataReader.HasRows)
                            {
                                mySqlDataReader.Close();

                                query = "UPDATE ref_cmmf_fam SET estadoSAP = '70 80' WHERE cmmf = '" + row[0].ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                            else
                            {
                                mySqlDataReader.Close();
                            }
                            */

                            pbEstado.Increment(1);
                        }

                        MessageBox.Show("Fichero maestro actualizado correctamente.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        progreso.Close();
                    }
                }
            }
            catch (FileNotFoundException)
            {
                MessageBox.Show("No se ha encontrado el archivo maestro.xlsx en la carpeta " + Directory.GetCurrentDirectory() + "\\excel\\",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al actualizar el fichero maestro. Contacte con FTP Computers.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }

        //_________________________________________________ACER COMPUTERS________________________________________________________
        private void hojaRutaAcer(String tipo)
        {
            try
            {
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Ejemplos de acceso a datos

                        DataTable table = result.Tables[0];

                        if (tipo == "Acer")
                        {
                            foreach(DataTable tableAux in result.Tables)
                            {
                                if (tableAux.TableName.ToLower().Contains("acer"))
                                {
                                    table = tableAux;
                                }
                            }
                        }

                        if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                        Utiles utiles = new Utiles();

                        String[] fileName = filePath.Split('\\');
                        String rma = "", pallet = "";
                        String query = "", idArticulo = "";
                        String today = DateTime.Today.ToString("yyyy-MM-dd");
                        int numPallets = 0, unidades = 0;

                        foreach (DataRow row in table.Rows)
                        {
                            if(row == table.Rows[0])
                            {
                                rma = row[0].ToString();
                            }
                            else if (row != table.Rows[0] && row != table.Rows[1] && row != table.Rows[2])
                            {
                                try
                                {
                                    if (row[4].ToString() != "")
                                    {
                                        unidades = int.Parse(row[4].ToString());
                                    }
                                    else
                                    {
                                        unidades = 1;
                                    }
                                }
                                catch (Exception) 
                                {
                                    unidades = 1;
                                }

                                for (int i = 0; i < unidades; i++)
                                {
                                    query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    MySqlDataReader mySqlDataReader = mySqlCommand.ExecuteReader();

                                    if (mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Read();

                                        idArticulo = utiles.calculaUltimoDigitoCodigo(mySqlDataReader["idLineas_rma"].ToString());
                                    }
                                    mySqlDataReader.Close();

                                    query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, " +
                                    "referencia, descripcion, mr, alarma, facturado, motivoRechazo, " +
                                    "udPedido, udAnuladas, udAlbaran, codFamilia, subCodFamilia, " +
                                    "descripcionMarca, llegada) " +
                                    "VALUES ('" + idArticulo + "', '" + rma + "', '" + rma + "', '', " +
                                    "'" + row[0].ToString() + "','" + row[1].ToString() + "', '', '', '', '', " +
                                    "'1', '1', '1', '0', '', '', '')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "INSERT INTO lineas_acer (idLineasAcer, referencia, productBrand, productModel, unidades, pallet, rma) VALUES " +
                                            "('" + idArticulo + "', '" + row[0].ToString() + "', '" + row[1].ToString() + "', '" + row[2].ToString().Replace('\'', ' ') + "', '1', '" + row[3].ToString() + "', '" + rma + "')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                        "('" + idUsuario + "', 'Añdadida la línea de Acer / Attento / Worten con id: " + idArticulo + " y la referencia: " + row[0].ToString() + " con en el rma: " + rma + " importando hoja de ruta', " +
                                        "'" + DateTime.Now + "', 'Oficina')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                /*
                                query = "SELECT referencia FROM lineas_acer " +
                                    "WHERE referencia = '" + row[0].ToString().ToUpper() + "' AND rma = '" + rma + "' AND pallet = '" + row[3].ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    query = "UPDATE lineas_acer SET unidades = (unidades + 1) " +
                                        "WHERE referencia = '" + row[0].ToString().ToUpper() + "' AND rma = '" + rma + "' AND pallet = '" + row[3].ToString() + "'";
                                }
                                else
                                {
                                    query = "INSERT INTO lineas_acer (referencia, productBrand, productModel, unidades, pallet, rma) VALUES " +
                                        "('" + row[0].ToString() + "', '" + row[1].ToString() + "', '" + row[2].ToString().Replace('\'', ' ') + "', '1', '" + row[3].ToString() + "', '" + rma + "')";
                                }

                                mySqlDataReader.Close();
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlCommand.ExecuteNonQuery();
                                */
                                if (pallet != row[3].ToString())
                                {
                                    pallet = row[3].ToString();
                                    numPallets++;
                                }
                            }
                        }

                        query = "INSERT INTO cabeceras_acer (rma, fechaCreacion, numPallets, test, tipo) VALUES " +
                            "('" + rma + "', '" + today + "', '" + numPallets + "', '0', '" + tipo + "')";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();

                        MessageBox.Show("Acer / Attento / Worten importado correctamente.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        error = 0;

                        query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                            "('" + idUsuario + "', 'Acer / Attento / Worten: " + rma + " importado correctamente. Archivo: " + filePath + "', " +
                            "'" + DateTime.Now + "', 'Oficina')";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();
                    }
                }
            }
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al importar el Excel de Acer. Contacte con FTP Computers.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }

        //____________________________________________________________________ROTURAS______________________________________________________________________
        private void hojaRutaRoturas(TextBox tbNumCamion, DateTimePicker dtpFechaCamion, ComboBox cmbEmpresaTransporte)
        {
            
            try
            {
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Ejemplos de acceso a datos
                        DataTable table = result.Tables[0];

                        if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                        Utiles utiles = new Utiles();

                        String[] fileName = filePath.Split('\\');
                        String identificador = "", pallet = "", palletCorrecto = "";
                        String query = "", idArticulo = "";
                        String today = DateTime.Today.ToString("yyyy-MM-dd");
                        int numPallets = 0;
                        String referencia = "", descripcion = "";

                        foreach (DataRow row in table.Rows)
                        {
                            if (row == table.Rows[0])
                            {
                                identificador = row[0].ToString();
                            }
                            else if (row != table.Rows[0] && row != table.Rows[1] && row != table.Rows[2] && row != table.Rows[3] && !row[0].ToString().ToLower().StartsWith("total"))
                            {
                                if(pallet != row[0].ToString() && row[0].ToString() != "")
                                {
                                    pallet = row[0].ToString();

                                    if (pallet.StartsWith("PALET"))
                                    {
                                        palletCorrecto = "PALET " + pallet.Substring(5);
                                        numPallets++;
                                    }
                                    else if (pallet.StartsWith("PALLET"))
                                    {
                                        palletCorrecto = "PALET " + pallet.Substring(6);
                                        numPallets++;
                                    }
                                    else
                                    {
                                        error = 2;  goto finRoturas;
                                    }
                                }

                                for(int i = 0; i < int.Parse(row[3].ToString()); i++)
                                {
                                    query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    MySqlDataReader mySqlDataReader = mySqlCommand.ExecuteReader();

                                    if (mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Read();

                                        idArticulo = utiles.calculaUltimoDigitoCodigo(mySqlDataReader["idLineas_rma"].ToString());
                                    }
                                    mySqlDataReader.Close();

                                    referencia = row[2].ToString().Split(' ')[0];
                                    descripcion = row[2].ToString().Replace((row[2].ToString().Split(' ')[0] + " "), "");
                                    descripcion = descripcion.Replace("'", " ");

                                    query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, " +
                                        "referencia, descripcion, mr, alarma, facturado, motivoRechazo, " +
                                        "udPedido, udAnuladas, udAlbaran, codFamilia, subCodFamilia, " +
                                        "descripcionMarca, llegada) " +
                                        "VALUES ('" + idArticulo + "', '" + identificador + "', '" + identificador + "', '" + row[1].ToString() + "', " +
                                        "'" + referencia + "','" + descripcion + "', '', '', '', '', " +
                                        "'1', '1', '1', '0', '', '', '')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "INSERT INTO lineas_roturas (idLineasRoturas, cmmf, referencia, descripcion, nombrePallet, rma) VALUES " +
                                            "('" + idArticulo + "', '" + row[1].ToString() + "', '" + referencia + "', '" + descripcion + "', '" + palletCorrecto + "', '" + identificador + "')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    
                                }
                            }
                        }

                        query = "INSERT INTO cabecera_camion (NCamion, fechaEntrega, idTransporte, bultosTotales, validado, tipoCamion, numEntradas, nombreCamion, fechaCreacion) VALUES " +
                                        "('" + tbNumCamion.Text + "', '" + dtpFechaCamion.Value.ToString("yyyy-MM-dd") + "', '3', '" + numPallets + "', '0', 'Llegada', '1', '', '" + DateTime.Now.ToString("yyyy-MM-dd") + "')";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "SELECT idCamion FROM cabecera_camion ORDER BY idCamion DESC LIMIT 1";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        int idCamion = 0;
                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                        }
                        mySqlDataReader.Close();

                        query = "INSERT INTO cabeceras_roturas (rma, fechaCreacion, numPallets, test, fechaEntrada, idCamion, dtc) VALUES " +
                            "('" + identificador + "', '" + today + "', '" + numPallets + "', '0', '" + dtpFechaCamion.Value.ToString("yyyy-MM-dd") + "', '" + idCamion + "', 'No')";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();

                        MessageBox.Show("Roturas importado correctamente.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        
                        error = 0;

                        finRoturas:
                        if(error == 2)
                        {
                            MessageBox.Show("No se ha encontrado la palabra PALET o PALLET para separarlo correctamente.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
            }
            catch (IOException)
            {
                MessageBox.Show("El excel seleccioando se encuentra abierto.\n\nPor favor, cierre primero el excel y luego dele a importar.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al importar el Excel de Roturas. Contacte con FTP Computers.",
                     "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }

        //____________________________________________________________________DTC______________________________________________________________________
        //Igual que roturas, pero separamos función por si quieren cambiarlo en un futuro o personalizarlo
        private void hojaRutaDtc(TextBox tbNumCamion, DateTimePicker dtpFechaCamion, ComboBox cmbEmpresaTransporte)
        {
            try
            {
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Ejemplos de acceso a datos
                        DataTable table = result.Tables[0];

                        if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                        Utiles utiles = new Utiles();

                        String[] fileName = filePath.Split('\\');
                        String identificador = "", pallet = "", palletCorrecto = "";
                        String query = "", idArticulo = "";
                        String today = DateTime.Today.ToString("yyyy-MM-dd");
                        int numPallets = 0;
                        String referencia = "", descripcion = "";

                        foreach (DataRow row in table.Rows)
                        {
                            if (row == table.Rows[0])
                            {
                                identificador = row[0].ToString();
                            }
                            else if (row != table.Rows[0] && row != table.Rows[1] && row != table.Rows[2] && row != table.Rows[3] && !row[0].ToString().ToLower().StartsWith("total"))
                            {
                                if (pallet != row[0].ToString() && row[0].ToString() != "")
                                {
                                    pallet = row[0].ToString();

                                    if (pallet.StartsWith("PALET"))
                                    {
                                        palletCorrecto = "PALET " + pallet.Substring(5);
                                        numPallets++;
                                    }
                                    else if (pallet.StartsWith("PALLET"))
                                    {
                                        palletCorrecto = "PALET " + pallet.Substring(6);
                                        numPallets++;
                                    }
                                    else
                                    {
                                        error = 2; goto finRoturas;
                                    }
                                }

                                for (int i = 0; i < int.Parse(row[3].ToString()); i++)
                                {
                                    query = "SELECT idLineas_rma FROM lineas_rma ORDER BY idLineas_rma DESC LIMIT 1";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    MySqlDataReader mySqlDataReader = mySqlCommand.ExecuteReader();

                                    if (mySqlDataReader.HasRows)
                                    {
                                        mySqlDataReader.Read();

                                        idArticulo = utiles.calculaUltimoDigitoCodigo(mySqlDataReader["idLineas_rma"].ToString());
                                    }
                                    mySqlDataReader.Close();

                                    referencia = row[2].ToString().Split(' ')[0];
                                    descripcion = row[2].ToString().Replace((row[2].ToString().Split(' ')[0] + " "), "");
                                    descripcion = descripcion.Replace("'", " ");

                                    query = "INSERT INTO lineas_rma (idLineas_rma, NPedido, rma, CMMF, " +
                                        "referencia, descripcion, mr, alarma, facturado, motivoRechazo, " +
                                        "udPedido, udAnuladas, udAlbaran, codFamilia, subCodFamilia, " +
                                        "descripcionMarca, llegada) " +
                                        "VALUES ('" + idArticulo + "', '" + identificador + "', '" + identificador + "', '" + row[1].ToString() + "', " +
                                        "'" + referencia + "','" + descripcion + "', '', '', '', '', " +
                                        "'1', '1', '1', '0', '', '', '')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "INSERT INTO lineas_roturas (idLineasRoturas, cmmf, referencia, descripcion, nombrePallet, rma) VALUES " +
                                            "('" + idArticulo + "', '" + row[1].ToString() + "', '" + referencia + "', '" + descripcion + "', '" + palletCorrecto + "', '" + identificador + "')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                            }
                        }

                        query = "INSERT INTO cabecera_camion (NCamion, fechaEntrega, idTransporte, bultosTotales, validado, tipoCamion, numEntradas, nombreCamion, fechaCreacion) VALUES " +
                                        "('" + tbNumCamion.Text + "', '" + dtpFechaCamion.Value.ToString("yyyy-MM-dd") + "', '3', '" + numPallets + "', '0', 'Llegada', '1', '', '" + DateTime.Now.ToString("yyyy-MM-dd") + "')";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();

                        query = "SELECT idCamion FROM cabecera_camion ORDER BY idCamion DESC LIMIT 1";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        int idCamion = 0;
                        if (mySqlDataReader.HasRows)
                        {
                            mySqlDataReader.Read();

                            idCamion = int.Parse(mySqlDataReader["idCamion"].ToString());
                        }
                        mySqlDataReader.Close();

                        query = "INSERT INTO cabeceras_roturas (rma, fechaCreacion, numPallets, test, fechaEntrada, idCamion, dtc) VALUES " +
                                        "('" + identificador + "', '" + today + "', '" + numPallets + "', '0', '" + dtpFechaCamion.Value.ToString("yyyy-MM-dd") + "', '" + idCamion + "', 'Si')";
                        mySqlCommand = new MySqlCommand(query, mySqlConnection);
                        mySqlCommand.ExecuteNonQuery();

                        MessageBox.Show("DTC importado correctamente.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        error = 0;

                    finRoturas:
                        if (error == 2)
                        {
                            MessageBox.Show("No se ha encontrado la palabra PALET o PALLET para separarlo correctamente.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
            }
            catch (IOException)
            {
                MessageBox.Show("El excel seleccioando se encuentra abierto.\n\nPor favor, cierre primero el excel y luego dele a importar.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al importar el Excel de Roturas. Contacte con FTP Computers.",
                     "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }

        //_________________________________________________HOJA RUTA SAFTIEL Y TV PRÍNCIPE_____________________________________________________

        private void hojaRutaSaftielTVPrincipe()
        {
            try
            {
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Ejemplos de acceso a datos
                        DataTable table = result.Tables[0];

                        if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                        String query = "";
                        String today = DateTime.Today.ToString("d");
                        int posicionNNumDoc = 0, posicionRMA = 0;

                        foreach (DataRow row in table.Rows)
                        {
                            if(row == table.Rows[0])
                            {
                                for (int i = 0; i < row.Table.Columns.Count; i++)
                                {
                                    if(row[i].ToString().ToUpper() == "NNUMDOC")
                                    {
                                        posicionNNumDoc = i;
                                    }

                                    if(row[i].ToString().ToUpper() == "RMA")
                                    {
                                        posicionRMA = i;
                                    }
                                }
                            }
                            else
                            {
                                query = "UPDATE hoja_ruta_especiales SET nNumDoc = '" + row[posicionNNumDoc].ToString() + "' WHERE rma = '" + row[posicionRMA].ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlCommand.ExecuteNonQuery();
                            }
                        }

                        MessageBox.Show("Hoja de ruta importada correctamente.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        error = 0;
                    }
                }
            }
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al importar la hoja de ruta de Safitel / TV Príncipe. Contacte con FTP Computers.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }

        public void actualizaDestinoCMMF(String filePath)
        {
            try
            {
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Ejemplos de acceso a datos
                        DataTable table = result.Tables[0];

                        if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                        String query = "";
                        MySqlDataReader mySqlDataReader;

                        foreach (DataRow row in table.Rows)
                        {
                            if (row != table.Rows[0])
                            {
                                query = "SELECT idRelacion FROM posibles_destinos_cmmf WHERE cmmf = '" + row[1].ToString() + "' AND destino = '" + row[2].ToString() + "'";
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (!mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Close();

                                    query = "INSERT INTO posibles_destinos_cmmf (cmmf, destino, fechaInsertado) " +
                                        "VALUES ('" + row[1].ToString() + "', '" + row[2].ToString() + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                else
                                {
                                    mySqlDataReader.Close();
                                }
                            }
                        }

                        MessageBox.Show("Posibles destinos por CMMF importados correctamente.",
                                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        error = 0;
                    }
                }
            }
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al modificar los posibles destinos por CMMF.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }

        private void hojaRutaWortenPortugal()
        {
            try
            {
                using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        // Ejemplos de acceso a datos
                        DataTable table = result.Tables[0];

                        if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                        String query = "", idLineas_rma = "";

                        foreach (DataRow row in table.Rows)
                        {
                            if (row != table.Rows[0])
                            {
                                query = "SELECT idLineas_rma FROM lineas_rma WHERE rma = '" + row[5].ToString().Split('-')[1] + "' AND referencia = '" + row[4].ToString() + "' " +
                                    "AND woPortugal = '' LIMIT 1";
                                mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                mySqlDataReader = mySqlCommand.ExecuteReader();

                                if (mySqlDataReader.HasRows)
                                {
                                    mySqlDataReader.Read();

                                    idLineas_rma = mySqlDataReader["idLineas_rma"].ToString();

                                    mySqlDataReader.Close();

                                    query = "UPDATE lineas_rma SET woPortugal = '" + row[1].ToString() + "' WHERE idLineas_rma = '" + idLineas_rma + "'";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                        "('" + idUsuario + "', 'Asociado el identificador de Worten: " + row[1].ToString() + " a la referencia: " + row[4].ToString() + " con id: " + idLineas_rma + " " +
                                        "en el RMA: " + row[5].ToString().Split('-')[1] + "', " +
                                        "'" + DateTime.Now + "', 'Oficina')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                                else
                                {
                                    mySqlDataReader.Close();

                                    query = "INSERT INTO hoja_ruta_especiales (identificador, rma, nNumDoc, tipo, fecha, idUsuario, idCamion) VALUES " +
                                        "('" + row[1].ToString() + "', '" + row[5].ToString().Split('-')[1] + "', '" + row[4].ToString() + "', 'WOPortugal', '" + DateTime.Now.ToString("dd/MM/yyyy") + "', '" + idUsuario + "', '0')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();

                                    query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha, tipo) VALUES " +
                                        "('" + idUsuario + "', 'No se ha encontrado ninguna compatibilidad para el identificador de Worten: " + row[1].ToString() + " y referencia: " + row[4].ToString() + " " +
                                        "en el RMA: " + row[5].ToString().Split('-')[1] + "', " +
                                        "'" + DateTime.Now + "', 'Oficina')";
                                    mySqlCommand = new MySqlCommand(query, mySqlConnection);
                                    mySqlCommand.ExecuteNonQuery();
                                }
                            }
                        }

                        MessageBox.Show("Identificadores de Worten (WO) asociados correctamente.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        error = 0;
                    }
                }
            }
            catch (ExcelDataReader.Exceptions.HeaderException)
            {
                MessageBox.Show("El archivo seleccionado no es un archivo excel.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al importar la hoja de Worten Portugal\n\n. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                error = 1;
            }
            finally
            {
                if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
            }
        }
    }
}
