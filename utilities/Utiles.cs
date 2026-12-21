using Gestor_Monal.view;
using Gestor_Monal_prueba.view;
using System;
using System.Windows.Forms;
using System.Collections;
using System.Drawing;
using System.IO;
using System.Threading;
using MySql.Data.MySqlClient;
using Gestor_Monal.controller;
using Gestor_Monal_prueba.utilities;
using System.Net.Mail;
using System.Collections.Generic;

namespace Gestor_Monal_prueba.controller
{
    class Utiles
    {
        //private MySqlConnection mySqlConection;
        //private Connection connection = new Connection();
        private String query;

        //Carga las lineas de un determinado pedido.
        public void visualizar_lineas(DataGridView dgv, DataGridViewCellEventArgs e)
        {
            //Try catch necesario para controlar la excepcion SystemOutOfRangeExcepcion generada
            //al hacer doble click en la cabecera
            try
            {
                DataGridViewRow row = dgv.Rows[e.RowIndex];
                Mostrar_Lineas mostrar_Lineas = new Mostrar_Lineas();
                mostrar_Lineas.mostrarLineas_pedido(row.Cells[0].Value.ToString());
                mostrar_Lineas.Show();
            }
            catch (Exception) { }
        }

        public void visualizar_lineasConsultarPallet(DataGridView dgv, DataGridViewCellEventArgs e, ArrayList arrNumPedidos)
        {
            //Try catch necesario para controlar la excepcion SystemOutOfRangeExcepcion generada
            //al hacer doble click en la cabecera
            try
            {
                DataGridViewRow row = dgv.Rows[e.RowIndex];
                Mostrar_Lineas mostrar_Lineas = new Mostrar_Lineas();
                mostrar_Lineas.mostrarLineas_pedidoConsultar(arrNumPedidos);
                mostrar_Lineas.Show();
            }
            catch (Exception) { }
        }

        public void visualizar_cabecera(int idCamion)
        {
            try
            {
                Mostrar_Cabeceras mostrar_cabeceras = new Mostrar_Cabeceras(idCamion);
                mostrar_cabeceras.Show();
            }
            catch (Exception) { }
        }

        public void visualizar_cabeceraPallets(int idCamion)
        {
            try
            {
                Mostrar_CabecerasPallet mostrar_cabecerasPallet = new Mostrar_CabecerasPallet();
                mostrar_cabecerasPallet.mostrarCabecerasPallet(idCamion);
                mostrar_cabecerasPallet.Show();
            }
            catch (Exception) { }
        }

        /*public void visualizar_familias(DataGridView dgv, DataGridViewCellEventArgs e)
        {
            try
            {
                DataGridViewRow row = dgv.Rows[e.RowIndex];
                Mostrar_Familias mostrar_familias = new Mostrar_Familias();
                mostrar_familias.mostrarFamilias(dgv, e);
                mostrar_familias.Show();
            }
            catch (Exception) { }
        }*/

        public void visualizar_lineasPallet(DataGridView dgv, DataGridViewCellEventArgs e, int tipo, String codigoArticulo, int idUsuario)
        {
            try
            {
                DataGridViewRow row = dgv.Rows[e.RowIndex];
                Mostrar_Lineas_Pallet mostrar_lineasPallet;

                if(tipo == 1)
                {
                    mostrar_lineasPallet = new Mostrar_Lineas_Pallet(row.Cells["nombrePallet_camionDev"].Value.ToString(), idUsuario);
                }
                else
                {
                    mostrar_lineasPallet = new Mostrar_Lineas_Pallet(row.Cells["nombre_consultarPallet"].Value.ToString(), idUsuario);
                }

                mostrar_lineasPallet.mostrarLineas_Pallet("", "", codigoArticulo);
                mostrar_lineasPallet.Show();
            }
            catch (Exception) { }
        }

        public void visualizar_SearchRMA(ComboBox cmbRMA_test, DataGridView dgvTest, TextBox tbProveedor_test, TextBox tbMoPed_test, ComboBox cmbFechaEntrega_test, TextBox tbObservaciones_test, TextBox tbNumCamion_test, TextBox tbDescripcion_test, Label lblNumTests_test, String tipo, Label lblNDevolucion_test, TextBox tbObservacionesOficina_test)
        {
            try
            {
                SearchRMA mostrar_searchRMA = new SearchRMA(cmbRMA_test, dgvTest, tbProveedor_test, tbMoPed_test, cmbFechaEntrega_test, tbObservaciones_test, tbNumCamion_test, tbDescripcion_test, lblNumTests_test, tipo, lblNDevolucion_test, tbObservacionesOficina_test);
                mostrar_searchRMA.ShowDialog();
            }
            catch (Exception) { }
        }

        public void visualizar_historicoArticulos(int idUsuario)
        {
            try
            {
                HistoricoArticulos historicoArticulos = new HistoricoArticulos(idUsuario);
                historicoArticulos.Show();
            }
            catch (Exception) { }
        }

        public void visualizar_mandarLineas(DataGridView dgvTest, String rma, int idUser, String diaTest, Label lblNumTests_test, int rehacer, Boolean descatalogadas)
        {
            try
            {
                CrearPallet crearPallet = new CrearPallet(dgvTest, rma, idUser, diaTest, lblNumTests_test, rehacer, descatalogadas);
                crearPallet.Show();
            }
            catch (Exception) { }
        }

        public String calculaUltimoDigitoCodigo(String codigo)
        {
            codigo = codigo.Substring(0, 12);
            long idPalletLong = long.Parse(codigo);
            idPalletLong++;

            codigo = idPalletLong.ToString();
            char[] arrChars = codigo.ToCharArray();
            Array.Reverse(arrChars);

            int sumaImpares = int.Parse(arrChars[0].ToString()) + int.Parse(arrChars[2].ToString()) + int.Parse(arrChars[4].ToString()) +
                int.Parse(arrChars[6].ToString()) + int.Parse(arrChars[8].ToString()) + int.Parse(arrChars[10].ToString());
            sumaImpares *= 3;

            int sumaPares = int.Parse(arrChars[1].ToString()) + int.Parse(arrChars[3].ToString()) + int.Parse(arrChars[5].ToString()) +
                int.Parse(arrChars[7].ToString()) + int.Parse(arrChars[9].ToString()) + int.Parse(arrChars[11].ToString());

            int sumaTotal = sumaImpares + sumaPares;

            int ultimoDigito = 0;

            while (sumaTotal % 10 != 0)
            {
                ultimoDigito++;
                sumaTotal++;
            }

            codigo += ultimoDigito.ToString();

            return codigo;
        }

        private MySqlConnection mySqlConection, mySqlConection2;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;

        public void reemprimirEtiqueta(DataGridView dgv, int idUsuario, ComboBox cmbId, String terminacion)
        {
            int error = 0;

            if (dgv.SelectedRows.Count <= 0)
            {
                error = 1; goto fin_reimpresion;
            }
            else
            {
                if (dgv.SelectedRows.Count > 10)
                {
                    error = 3; goto fin_reimpresion;
                }
                else
                {
                    for (int i = 0; i < dgv.SelectedRows.Count; i++)
                    {
                        if(terminacion == "parcel")
                        {
                            if (dgv.SelectedRows[i].Cells["destino_" + terminacion].Value.ToString().Contains("PA") || dgv.SelectedRows[i].Cells["destino_" + terminacion].Value.ToString().Contains("PPA"))
                            {
                                error = 4; goto fin_reimpresion;
                            }
                        }
                        else
                        {
                            if (dgv.SelectedRows[i].Cells["test_" + terminacion].Style.BackColor != Color.FromArgb(255, 40, 180, 99))
                            {
                                error = 2; goto fin_reimpresion;
                            }
                            else if (dgv.SelectedRows[i].Cells["conclusion_" + terminacion].Value.ToString() == "PA" || dgv.SelectedRows[i].Cells["conclusion_" + terminacion].Value.ToString() == "PPA")
                            {
                                error = 4; goto fin_reimpresion;
                            }
                        }
                        
                    }
                }

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                DialogResult confirmar = MessageBox.Show("¿Está seguro que desea reimprimir las etiquetas?", "Confirmar", MessageBoxButtons.YesNo);

                String referencia = "", cmmf = "", identificador = "";

                if (confirmar == DialogResult.Yes)
                {
                    foreach (DataGridViewRow row in dgv.SelectedRows)
                    {
                        String campoPalletDesino = "palletDestino_" + terminacion;

                        if(terminacion == "vo" || terminacion == "parcel")
                        {
                            referencia = row.Cells["referencia_" + terminacion].Value.ToString();

                            if(terminacion == "parcel")
                            {
                                campoPalletDesino = "destino_parcel";
                            }
                        }
                        else
                        {
                            referencia = row.Cells["refProducto_" + terminacion].Value.ToString();
                        }
                        
                        cmmf = row.Cells["cmmf_" + terminacion].Value.ToString();
                       
                        String campoPalletDestino = row.Cells[campoPalletDesino].Value.ToString();
                        
                        String pallet = campoPalletDestino;

                        if (campoPalletDestino.Contains("PBT"))
                        {
                            if (campoPalletDestino.Contains("Planchas"))
                            {
                                pallet = campoPalletDestino.Split('.')[0] + ". P/G";
                            }
                            else
                            {
                                pallet = campoPalletDestino.Split('.')[0] + "." + campoPalletDestino.Split('.')[1].Substring(0, 4);
                            }
                        }
                        else if (campoPalletDestino.Contains("Especial"))
                        {
                            int limit = 4;
                            if(campoPalletDestino.Split('.')[1].Length < 4)
                            {
                                limit = campoPalletDestino.Split('.')[1].Length;
                            }

                            pallet = campoPalletDestino.Split('.')[0].Replace("Especial", "ESP") + "." + campoPalletDestino.Split('.')[1].Substring(0, limit);
                        }

                        identificador = cmbId.Text;

                        //Si entra por el if significa que está trabajando con una hoja de ruta
                        if ((cmbId.Text.StartsWith("V") || cmbId.Text.StartsWith("ND")) && dgv.Name == "dgvTest")
                        {
                            Boolean salir = false;
                            int index = row.Index;
                            do
                            {
                                index--;
                                if (dgv.Rows[index].Cells["cmmf_test"].Value.ToString().StartsWith("1826"))
                                {
                                    identificador = dgv.Rows[index].Cells["cmmf_test"].Value.ToString();
                                    salir = true;
                                }

                            } while (!salir);
                        }

                        DateTime ahora = DateTime.Now;

                        String query = "INSERT INTO historico_movimientos (idUsuario, movimiento, fecha) " +
                        "VALUES('" + idUsuario + "', 'Impreso un duplicado de la pegatina del articulo con referencia " + referencia + " y CMMF " + cmmf + " perteneciente al rma: " + identificador + "', '" + ahora + "')";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlCommand.ExecuteNonQuery();

                        imprimirEtiquetaArticulo(row.Cells["id_" + terminacion].Value.ToString(), referencia, cmmf, idUsuario, pallet, identificador, "");
                    }

                    if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                }
            }

        fin_reimpresion:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Debe de seleccionar un producto.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("Alguna de las líneas seleccionadas no tiene el test realizado. Solo se pueden seleccionar líneas " +
                        "con el test realizado para reimprimir.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 3:
                    MessageBox.Show("No se puede reimprimir más de 10 etiquetas a la vez, por favor, seleccione menos.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 4:
                    MessageBox.Show("No se puede reimprimir una etiqueta de un pallet PA o PPA.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void imprimirEtiquetaArticulo(String idArticulo, String referencia, String cmmf, int idUsuario, String pallet, String rma, String nombrePalletEspecial)
        {
            String idPallet = "", nombrePalletBuscar = pallet;

            if(nombrePalletEspecial != "")
            {
                nombrePalletBuscar = nombrePalletEspecial;
            }

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePalletBuscar + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            MySqlDataReader mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();
                idPallet =mySqlDataReader["idPallet"].ToString();

                mySqlDataReader.Close();
            }
            else
            {
                mySqlDataReader.Close();

                query = "SELECT idPallet FROM pallets WHERE nombrePallet LIKE '" + nombrePalletBuscar.Split('.')[0] + "%'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    idPallet = mySqlDataReader["idPallet"].ToString();
                }
                mySqlDataReader.Close();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            Test test = new Test();
            int numOrden = test.cargaNumOrden(idPallet, idArticulo, 0, 1);

            string filePath = Directory.GetCurrentDirectory() + "\\etibar\\etiqueta";
            StreamWriter sw = new StreamWriter(filePath);

            sw.WriteLine("^Q21,3\n^W108\n^H8\n^P1\n^S4\n^AD\n^C1\n^R8\n~Q+0\n^O0\n^D0\n^E18\n~R255\n^L\nDy2-me-dd\nTh:m:s\n" +
                        "BE,58,54,2,2,59,0,1," + idArticulo + "\n" +
                        "AB,77,22,1,1,0,0E," + referencia + "\n" +
                        "AB,260,23,1,1,0,0E," + cmmf + "\n" +
                        "AB,348,131,1,1,0,0E,P. " + idUsuario + "\n" +
                        "AB,275,71,1,1,0,0E," + pallet + "\n" +
                        "AB,75,136,1,1,0,0E," + rma + "\n" +
                        "AB,348,98,1,1,0,0E,N. " + numOrden + "\n" +
                        "BE,448,54,2,2,59,0,1," + idArticulo + "\n" +
                        "AB,468,22,1,1,0,0E," + referencia + "\n" +
                        "AB,652,24,1,1,0,0E," + cmmf + "\n" +
                        "AB,740,131,1,1,0,0E,P. " + idUsuario + "\n" +
                        "AB,666,72,1,1,0,0E," + pallet + "\n" +
                        "AB,466,136,1,1,0,0E," + rma + "\n" +
                        "AB,740,98,1,1,0,0E,N. " + numOrden + "\nE\n");

            sw.Close();
            System.Diagnostics.Process.Start(Directory.GetCurrentDirectory() + "\\etibar\\copieti.bat");
            Thread.Sleep(500);
        }

        public void compruebaRegistroEntrada(int idUsuario, Button btnControlEntradas_ajustes)
        {
            if(mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            String query = "SELECT idRegistro, horaEntrada, horaSalida FROM entradas_personal " +
                "WHERE idUsuario = '" + idUsuario + "' AND fecha = '" + DateTime.Now.ToString("yyyy-MM-dd") + "' " +
                "ORDER BY idRegistro DESC LIMIT 1";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            MySqlDataReader mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                if (mySqlDataReader["horaSalida"].ToString() != "")
                {
                    btnControlEntradas_ajustes.Text = "Marcar otra entrada";
                }
                else
                {
                    btnControlEntradas_ajustes.Text = "Marcar salida";
                }
            }
            else
            {
                btnControlEntradas_ajustes.Text = "Marcar entrada";
            }

            mySqlDataReader.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
        }

        public void marcarEntrada(int idUsuario, String tipo, Button btnControlEntradas_ajustes)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if(tipo == "Entrada")
                {
                    String query = "INSERT INTO entradas_personal (idUsuario, fecha, horaEntrada) VALUES " +
                        "('" + idUsuario + "', '" + DateTime.Now.ToString("yyyy-MM-dd") + "', '" + DateTime.Now.ToString("HH:mm:ss") + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    btnControlEntradas_ajustes.Text = "Marcar salida";

                    MessageBox.Show("Jornada iniciada correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (tipo == "Salida")
                {
                    query = "SELECT id, referencia, tiempoMedio, tiempoTardado, tiempoExtra FROM referencias_fuera_tiempo " +
                        "WHERE idUsuario = '" + idUsuario + "' AND fecha = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    MySqlDataReader mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        Mostrar_Cabeceras mostrarReferenciasFueraTiempo = new Mostrar_Cabeceras(mySqlDataReader, idUsuario);
                        mostrarReferenciasFueraTiempo.ShowDialog();
                    }
                    mySqlDataReader.Close();

                    query = "SELECT idRegistro FROM entradas_personal " +
                        "WHERE idUsuario = '" + idUsuario + "' AND fecha = '" + DateTime.Now.ToString("yyyy-MM-dd") + "' " +
                        "ORDER BY idRegistro DESC LIMIT 1";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    int idRegistro = 0;

                    if (mySqlDataReader.HasRows)
                    {
                        mySqlDataReader.Read();
                        idRegistro = int.Parse(mySqlDataReader["idRegistro"].ToString());
                    }
                    mySqlDataReader.Close();

                    query = "UPDATE entradas_personal SET horaSalida = '" + DateTime.Now.ToString("HH:mm:ss") + "' " +
                        "WHERE idRegistro = '" +idRegistro + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    btnControlEntradas_ajustes.Text = "Marcar otra entrada";

                    query = "SELECT horaSalida FROM entradas_personal " +
                        "WHERE fecha = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        int contJornadasAbiertas = 0;

                        while (mySqlDataReader.Read())
                        {
                            if(mySqlDataReader["horaSalida"].ToString() == "")
                            {
                                contJornadasAbiertas++;
                            }
                        }
                        /*
                        MessageBox.Show("Jornadas abiertas: " + contJornadasAbiertas,
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        */
                        mySqlDataReader.Close();

                        if (contJornadasAbiertas == 0)
                        {
                            mandarMailProduccion();
                        }

                        MessageBox.Show("Jornada terminada correctamente.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        mySqlDataReader.Close();
                    }
                }
                else if(tipo == "Articulo")
                {
                    String query = "UPDATE entradas_personal SET horaPrimerArticulo = '" + DateTime.Now.ToString("HH:mm:ss") + "' " +
                        "WHERE idUsuario = '" + idUsuario + "' AND fecha = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al intentar registrar la jornada. Por favor, contacte con FTP Computers.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        public void marcarEntradaAseo(int idUsuario, String tipo, Panel pnlIconoAseo_ajustes, Button btnControlAseo_ajustes)
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if (tipo == "Entrada")
                {
                    String query = "UPDATE horas_aseo SET horaEntrada = '" + DateTime.Now.ToString("hh:mm:ss") + "' " +
                        "WHERE idUsuario = '" + idUsuario + "' AND fecha = '" + DateTime.Now.ToString("yyyy-MM-dd") + "' AND horaEntrada = ''";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    pnlIconoAseo_ajustes.BackColor = Color.LightCoral;
                    btnControlAseo_ajustes.Text = "Voy al BAÑO";
                }
                else if (tipo == "Salida")
                {
                    String query = "INSERT INTO horas_aseo (idUsuario, horaSalida, horaEntrada, fecha) " +
                        "VALUES ('" + idUsuario + "', '" + DateTime.Now.ToString("hh:mm:ss") + "', '', '" + DateTime.Now.ToString("yyyy-MM-dd") + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    pnlIconoAseo_ajustes.BackColor = Color.PaleGreen;
                    btnControlAseo_ajustes.Text = "Vuelvo del BAÑO";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al intentar marcar la " + tipo.ToLower() + ". Por favor, contacte con FTP Computers.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }
        public void mandarMailProduccion()
        {
            /*
            MessageBox.Show("Mando Mail producción.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
            */

            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                int total = 0, superTotal = 0;
                String fechaHoySpanish = DateTime.Now.ToString("dd/MM/yyyy");
                //String fechaHoySpanish = "10/02/2026";
                String fechaHoyInglesa = DateTime.Now.ToString("yyyy-MM-dd");
                //String fechaHoyInglesa = "2026-02-10";

                String tabla = "";
                List<String> produccionesUsuario = new List<String>();
                List<String> referenciasFueraTiempoUsuariosLista = new List<String>();

                String estilosTd = "style=\"border: 1px solid #ccc; text-align: center; padding: 8px; background-color: #dddddd;\"";
                String estilosTh = "style=\"border: 1px solid #ccc; text-align:center; padding: 8px;\"";
                String estilosTextos = "style=\"font-size: 20px;\"";
                MySqlDataReader mySqlDataReader2;

                //___________________________________PRODUCCIONES GENERALES__________________________________________

                String query = "SELECT historial_articulos_hora.idUsuario, usuarios.username " +
                    "FROM historial_articulos_hora " +
                    "INNER JOIN usuarios ON historial_articulos_hora.idUsuario = usuarios.idUser " +
                    "WHERE fecha = '" + fechaHoySpanish + "' GROUP BY idUsuario";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                MySqlDataReader mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        query = "SELECT SUM(CH) AS CH, SUM(C) AS C, SUM(PNT) AS PNT, SUM(PBT) AS PBT, SUM(PB) AS PB, SUM(PA) AS PA, SUM(PPA) AS PPA, SUM(ST) AS ST, SUM(IST) AS IST, SUM(NoSeb) AS noSeb, SUM(reintegrado) AS reintegrado " +
                            "FROM historial_articulos_hora " +
                            "WHERE idUsuario = '" + mySqlDataReader["idUsuario"].ToString() + "' AND fecha = '" + fechaHoySpanish + "'";
                        MySqlCommand mySqlCommand = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            total = int.Parse(mySqlDataReader2["CH"].ToString()) + int.Parse(mySqlDataReader2["C"].ToString()) +
                                int.Parse(mySqlDataReader2["PNT"].ToString()) + int.Parse(mySqlDataReader2["PBT"].ToString()) +
                                int.Parse(mySqlDataReader2["PA"].ToString()) + int.Parse(mySqlDataReader2["PPA"].ToString()) +
                                int.Parse(mySqlDataReader2["ST"].ToString()) + int.Parse(mySqlDataReader2["noSeb"].ToString()) +
                                int.Parse(mySqlDataReader2["reintegrado"].ToString()) + int.Parse(mySqlDataReader2["PB"].ToString()) +
                                int.Parse(mySqlDataReader2["IST"].ToString());

                            tabla += "<tr>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader["idUsuario"].ToString() + ". " + mySqlDataReader["username"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader2["CH"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader2["C"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader2["PNT"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader2["PBT"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader2["PB"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader2["PA"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader2["PPA"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader2["ST"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader2["IST"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader2["noSeb"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + mySqlDataReader2["reintegrado"].ToString() + "</td>" +
                                        "<td " + estilosTd + ">" + total + "</td>" +
                                    "</tr>";
                        }
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();

                //____________________________________________________PRODUCCIONES POR USUARIO______________________________________________________

                query = "SELECT historial_articulos_hora.idUsuario, usuarios.username " +
                    "FROM historial_articulos_hora " +
                    "INNER JOIN usuarios ON historial_articulos_hora.idUsuario = usuarios.idUser " +
                    "WHERE fecha = '" + fechaHoySpanish + "' GROUP BY idUsuario";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    String nuevaTabla, nuevaTablaReferenciasFueraTiempo;

                    while (mySqlDataReader.Read())
                    {
                        nuevaTabla = "";
                        nuevaTablaReferenciasFueraTiempo = "";
                        superTotal = 0;

                        String horaEntrada = "", horaSalida = "", horaPrimerArticulo = "", observacionesDia = "", explicacionGeneral = "";

                        query = "SELECT horaEntrada, horaSalida, horaPrimerArticulo, observacionDia, explicacionFueraTiempo " +
                            "FROM entradas_personal " +
                            "WHERE idUsuario = '" + mySqlDataReader["idUsuario"].ToString() + "' AND fecha = '" + fechaHoyInglesa + "'";
                        MySqlCommand mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            horaEntrada = mySqlDataReader2["horaEntrada"].ToString();
                            horaSalida = mySqlDataReader2["horaSalida"].ToString();
                            horaPrimerArticulo = mySqlDataReader2["horaPrimerArticulo"].ToString();
                            observacionesDia = mySqlDataReader2["observacionDia"].ToString();
                            explicacionGeneral = mySqlDataReader2["explicacionFueraTiempo"].ToString();
                        }
                        mySqlDataReader2.Close();

                        String textoHorasAseo = "";

                        query = "SELECT horaSalida, horaEntrada " +
                            "FROM horas_aseo " +
                            "WHERE idUsuario = '" + mySqlDataReader["idUsuario"].ToString() + "' AND fecha = '" + fechaHoyInglesa + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            int cont = 1;
                            textoHorasAseo = "<br>Control Aseo:<br>";
                            while (mySqlDataReader2.Read())
                            {
                                textoHorasAseo += cont + ". " + mySqlDataReader2["horaSalida"].ToString() + " - " + mySqlDataReader2["horaEntrada"].ToString() + "<br>";
                                cont++;
                            }
                        }
                        mySqlDataReader2.Close();

                        if (observacionesDia != "")
                        {
                            observacionesDia = "Observaciones: " + observacionesDia + "<br>";
                        }

                        String textoTiempoTotal = "";

                        query = "SELECT SEC_TO_TIME(SUM(TIME_TO_SEC(tiempoTardado))) AS totalTiempo FROM linea_test_productos " +
                            "WHERE idUser = '" + mySqlDataReader["idUsuario"].ToString() + "' AND diaTest = '" + fechaHoySpanish + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            if (mySqlDataReader2["totalTiempo"].ToString() != "")
                            {
                                textoTiempoTotal = "<br>Tiempo total Testeos (Solo test): " + mySqlDataReader2["totalTiempo"].ToString() + "<br>";
                            }
                        }
                        mySqlDataReader2.Close();

                        //__________________________________________________CÁLCULO DE TIEMPOS DE LIMPIEZA DE LAS 3 TABLAS__________________________________________________________
                        String textoTiempoTotalLimpieza = "";
                        TimeSpan tiempoTotalLimpieza = TimeSpan.Zero;

                        query = "SELECT SEC_TO_TIME(SUM(TIME_TO_SEC(tiempoTardadoLimpieza))) AS totalTiempo FROM linea_test_productos " +
                            "WHERE idUserLimpieza = '" + mySqlDataReader["idUsuario"].ToString() + "' AND fechaLimpieza = '" + fechaHoyInglesa + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            if (mySqlDataReader2["totalTiempo"].ToString() != "")
                            {
                                tiempoTotalLimpieza += TimeSpan.Parse(mySqlDataReader2["totalTiempo"].ToString());
                            }
                        }
                        mySqlDataReader2.Close();

                        query = "SELECT SEC_TO_TIME(SUM(TIME_TO_SEC(tiempoTardadoLimpieza))) AS totalTiempo FROM mercancia_parcel " +
                            "WHERE idUserLimpieza = '" + mySqlDataReader["idUsuario"].ToString() + "' AND fechaLimpieza = '" + fechaHoyInglesa + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            if (mySqlDataReader2["totalTiempo"].ToString() != "")
                            {
                                tiempoTotalLimpieza += TimeSpan.Parse(mySqlDataReader2["totalTiempo"].ToString());
                            }
                        }
                        mySqlDataReader2.Close();

                        query = "SELECT SEC_TO_TIME(SUM(TIME_TO_SEC(tiempoTardadoLimpieza))) AS totalTiempo FROM lineas_roturas " +
                            "WHERE idUserLimpieza = '" + mySqlDataReader["idUsuario"].ToString() + "' AND fechaLimpieza = '" + fechaHoyInglesa + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            if (mySqlDataReader2["totalTiempo"].ToString() != "")
                            {
                                tiempoTotalLimpieza += TimeSpan.Parse(mySqlDataReader2["totalTiempo"].ToString());
                            }
                        }
                        mySqlDataReader2.Close();

                        if(tiempoTotalLimpieza != TimeSpan.Zero)
                        {
                            textoTiempoTotalLimpieza = "<br>Tiempo total Limpieza (Test, Parcel y Roturas): " + tiempoTotalLimpieza + "<br>";
                        }

                        //____________________________________________________________________________________________________________________________________________________

                        String textoGestionesAdicionales = "";

                        query = "SELECT gestion, SEC_TO_TIME(SUM(TIME_TO_SEC(tiempoTotal))) AS tiempoTotal FROM gestion_adicional_datos " +
                            "WHERE idUsuario = '" + mySqlDataReader["idUsuario"].ToString() + "' AND fechaRegistro = '" + fechaHoyInglesa + "' GROUP BY gestion";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            textoGestionesAdicionales = "<br>Tiempo gestiones adicionales:<br>";
                            while (mySqlDataReader2.Read())
                            {
                                textoGestionesAdicionales += mySqlDataReader2["gestion"].ToString() + " -> " + mySqlDataReader2["tiempoTotal"].ToString() + "<br>";
                            } 
                        }
                        mySqlDataReader2.Close();

                        query = "SELECT hora, CH, C, PNT, PBT, PB, PA, PPA, ST, IST, noSeb, reintegrado " +
                            "FROM historial_articulos_hora " +
                            "WHERE idUsuario = '" + mySqlDataReader["idUsuario"].ToString() + "' AND fecha = '" + fechaHoySpanish + "' " +
                            "ORDER BY hora ASC";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            nuevaTabla = "<br><br><p " + estilosTextos + ">" + mySqlDataReader["idUsuario"].ToString() + ". " + mySqlDataReader["username"].ToString().ToUpper() + ", " +
                                "UD TOTALES: remplazarUnidadesTotalesAqui<br>FALLOS: remplazarFallosRealizadosAqui<br>" + 
                                "HORA ENTRADA: " + horaEntrada + "<br>HORA SALIDA: " + horaSalida + "<br>1º ARTÍCULO: " + horaPrimerArticulo + "<br>" + observacionesDia + textoHorasAseo + textoTiempoTotal + textoTiempoTotalLimpieza + textoGestionesAdicionales + "</p> " +
                                "<table style=\"font-family: arial, sans-serif; width: 100%\">" +
                                "<tr>" +
                                    "<th " + estilosTh + ">Hora</th>" +
                                    "<th " + estilosTh + ">CH</th>" +
                                    "<th " + estilosTh + ">C</th>" +
                                    "<th " + estilosTh + ">PNT</th>" +
                                    "<th " + estilosTh + ">PBT</th>" +
                                    "<th " + estilosTh + ">PB</th>" +
                                    "<th " + estilosTh + ">PA</th>" +
                                    "<th " + estilosTh + ">PPA</th>" +
                                    "<th " + estilosTh + ">ST</th>" +
                                    "<th " + estilosTh + ">IST</th>" +
                                    "<th " + estilosTh + ">NO SEB</th>" +
                                    "<th " + estilosTh + ">REINT.</th>" +
                                    "<th " + estilosTh + ">TOTAL</th>" +
                                "</tr>";

                            while (mySqlDataReader2.Read())
                            {
                                total = int.Parse(mySqlDataReader2["CH"].ToString()) + int.Parse(mySqlDataReader2["C"].ToString()) +
                                    int.Parse(mySqlDataReader2["PNT"].ToString()) + int.Parse(mySqlDataReader2["PBT"].ToString()) +
                                    int.Parse(mySqlDataReader2["PA"].ToString()) + int.Parse(mySqlDataReader2["PPA"].ToString()) +
                                    int.Parse(mySqlDataReader2["ST"].ToString()) + int.Parse(mySqlDataReader2["noSeb"].ToString()) +
                                    int.Parse(mySqlDataReader2["reintegrado"].ToString()) + int.Parse(mySqlDataReader2["PB"].ToString()) +
                                    int.Parse(mySqlDataReader2["IST"].ToString());

                                superTotal += total;

                                nuevaTabla += "<tr>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["hora"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["CH"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["C"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["PNT"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["PBT"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["PB"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["PA"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["PPA"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["ST"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["IST"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["NoSeb"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["reintegrado"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + total + "</td>" +
                                        "</tr>";
                            }

                            nuevaTabla += "</table>";

                            nuevaTabla = nuevaTabla.Replace("remplazarUnidadesTotalesAqui", superTotal.ToString());

                            mySqlDataReader2.Close();

                            query = "SELECT COUNT(*) AS totalErrores FROM errores_test WHERE fechaNotificacion = '" + fechaHoyInglesa + "' AND idUsuario = '" + mySqlDataReader["idUsuario"].ToString() + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            String totalErrores = "0";

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Read();

                                totalErrores = mySqlDataReader2["totalErrores"].ToString();
                            }
                            mySqlDataReader2.Close();

                            nuevaTabla = nuevaTabla.Replace("remplazarFallosRealizadosAqui", totalErrores);

                            produccionesUsuario.Add(nuevaTabla);
                        }
                        else
                        {
                            mySqlDataReader2.Close();
                        }

                        //____________________________________________________REFERENCIAS FUERA DE TIEMPO POR USUARIO______________________________________________________

                        query = "SELECT referencia, tiempoMedio, tiempoTardado, tiempoExtra, explicacion FROM referencias_fuera_tiempo " +
                            "WHERE idUsuario = '" + mySqlDataReader["idUsuario"].ToString() + "' AND fecha = '" + fechaHoyInglesa + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            nuevaTablaReferenciasFueraTiempo = "<br><p " + estilosTextos + ">" + mySqlDataReader["idUsuario"].ToString() + ". " + mySqlDataReader["username"].ToString().ToUpper() +
                                "<br>EXPLICACIÓN GENERAL: " + explicacionGeneral + "</p> " +
                                "<table style=\"font-family: arial, sans-serif; width: 100%\">" +
                                "<tr>" +
                                    "<th " + estilosTh + ">Referencia</th>" +
                                    "<th " + estilosTh + ">Tiempo medio</th>" +
                                    "<th " + estilosTh + ">Tiempo tardado</th>" +
                                    "<th " + estilosTh + ">Tiempo extra</th>" +
                                    "<th " + estilosTh + ">Explicación</th>" +
                                "</tr>";

                            while (mySqlDataReader2.Read())
                            {
                                nuevaTablaReferenciasFueraTiempo += "<tr>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["referencia"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["tiempoMedio"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["tiempoTardado"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["tiempoExtra"].ToString() + "</td>" +
                                            "<td " + estilosTd + ">" + mySqlDataReader2["explicacion"].ToString() + "</td>" +
                                        "</tr>";
                            }
                            nuevaTablaReferenciasFueraTiempo += "</table>";

                            referenciasFueraTiempoUsuariosLista.Add(nuevaTablaReferenciasFueraTiempo);
                        }
                        mySqlDataReader2.Close();
                        //_________________________________________________________________________________________________________________________________________________
                    }
                }
                mySqlDataReader.Close();

                String tablasProduccion = "", tablasReferenciasFueraTiempo = "";

                foreach(String tablaProduccion in produccionesUsuario)
                {
                    tablasProduccion += tablaProduccion;
                }

                if(referenciasFueraTiempoUsuariosLista.Count > 0)
                {
                    tablasReferenciasFueraTiempo = "<br><br><p " + estilosTextos + ">REFERENCIAS REALIZADAS FUERA DEL TIEMPO MEDIO ESTABLECIDO</p>";
                }

                foreach (String tablaReferenciasFueraTiempo in referenciasFueraTiempoUsuariosLista)
                {
                    tablasReferenciasFueraTiempo += tablaReferenciasFueraTiempo;
                }

                //MailMessage mailMessage = new MailMessage("recoveries@rimonal.com", "a.martinez@grupoftp.com")
                MailMessage mailMessage = new MailMessage("recoveries@rimonal.com", "fernando.chaves@fercha.com")
                {
                    CC = { "desarrollo@grupoftp.com" , "devoluciones_seb@fercha.com" },
                    Subject = "Producción " + fechaHoySpanish,
                    Body = "<p " + estilosTextos + ">PRODUCCIONES GLOBALES:</p>" +
                    "<table style=\"font-family: arial, sans-serif; width: 100%\">" +
                    "<tr>" +
                        "<th " + estilosTh + ">Usuario</th>" +
                        "<th " + estilosTh + ">CH</th>" +
                        "<th " + estilosTh + ">C</th>" +
                        "<th " + estilosTh + ">PNT</th>" +
                        "<th " + estilosTh + ">PBT</th>" +
                        "<th " + estilosTh + ">PB</th>" +
                        "<th " + estilosTh + ">PA</th>" +
                        "<th " + estilosTh + ">PPA</th>" +
                        "<th " + estilosTh + ">ST</th>" +
                        "<th " + estilosTh + ">IST</th>" +
                        "<th " + estilosTh + ">NO SEB</th>" +
                        "<th " + estilosTh + ">REINT.</th>" +
                        "<th " + estilosTh + ">TOTAL</th>" +
                    "</tr>" +
                    "<tr>" +
                    tabla +
                    "</table>" +
                    tablasProduccion +
                    tablasReferenciasFueraTiempo
                };
                mailMessage.IsBodyHtml = true;
                //System.Net.Mail.SmtpClient smtpClient = new System.Net.Mail.SmtpClient("hl1163.dinaserver.com");
                System.Net.Mail.SmtpClient smtpClient = new System.Net.Mail.SmtpClient("rimonal-com.correoseguro.dinaserver.com");
                smtpClient.EnableSsl = false;
                smtpClient.UseDefaultCredentials = false;
                smtpClient.Port = 587;
                smtpClient.Credentials = new System.Net.NetworkCredential("recoveries@rimonal.com", "KCoXc3[9#56}");
                smtpClient.Send(mailMessage);
                smtpClient.Dispose();
            
            }
            catch(Exception ex)
            {
                MessageBox.Show("Error al mandar mail producción: " + ex.Message,
                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            }
        }

        public void generaDatosInventario(int listado, String fecha)
        {
            MySqlDataReader mySqlDataReader, mySqlDataReader2;
            MySqlCommand mySqlCommand, mySqlCommand2;

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            String idArticulo = "", cmmf = "", referencia = "";

            //__________________________________________________________________________PROCESO DE OBTENCIÓN DEL INVENTARIO DE MONAL___________________________________________________________
            String query = "TRUNCATE inventario_aux";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            query = "TRUNCATE id_aux";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlCommand.ExecuteNonQuery();

            //Inventario físico real Monal
            if(listado == 10)
            {
                query = "SELECT idArticulo, pallets.tipoPallet, CMMF, referenciaProductoTest FROM relacion_num_orden " +
                    "INNER JOIN linea_test_productos ON relacion_num_orden.idArticulo = linea_test_productos.idTest_linea " +
                    "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                    "INNER JOIN cabecera_camion on pallets.idCamionSalida = cabecera_camion.idCamion " +
                    "WHERE cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH'";
            }
            //Inventario teórico SEB
            else
            {
                /*
                query = "SELECT idArticulo, pallets.tipoPallet, CMMF, referenciaProductoTest FROM relacion_num_orden " +
                    "INNER JOIN linea_test_productos ON relacion_num_orden.idArticulo = linea_test_productos.idTest_linea " +
                    "INNER JOIN cabeceras_rma ON linea_test_productos.rma = cabeceras_rma.rma " +
                    "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                    "INNER JOIN cabecera_camion on pallets.idCamionSalida = cabecera_camion.idCamion " +
                    "WHERE cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH' AND (cabeceras_rma.estado = 'Abonado' OR cabeceras_rma.fechaAbono != '0000-00-00')";
                */

                query = "SELECT idArticulo, pallets.tipoPallet, CMMF, referenciaProductoTest FROM relacion_num_orden " +
                   "INNER JOIN linea_test_productos ON relacion_num_orden.idArticulo = linea_test_productos.idTest_linea " +
                   "INNER JOIN cabeceras_rma ON linea_test_productos.rma = cabeceras_rma.rma " +
                   "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                   "INNER JOIN cabecera_camion on pallets.idCamionSalida = cabecera_camion.idCamion " +
                   "WHERE (cabecera_camion.fechaSalida > '" + fecha + "' || cabecera_camion.fechaSalida IS NULL) AND pallets.tipoPallet != 'CH' AND (cabeceras_rma.estado = 'Abonado' OR cabeceras_rma.fechaAbono != '0000-00-00') AND " +
                   "cabeceras_rma.fechaAbono < '" + fecha + "'";
            }

            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    idArticulo = mySqlDataReader["idArticulo"].ToString();
                    cmmf = mySqlDataReader["CMMF"].ToString();
                    referencia = mySqlDataReader["referenciaProductoTest"].ToString();

                    query = "SELECT noAbono FROM lineas_rma WHERE idLineas_rma = '" + idArticulo + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        mySqlDataReader2.Read();

                        if (mySqlDataReader2["noAbono"].ToString() != "")
                        {
                            mySqlDataReader2.Close();
                            goto finBucle;
                        }
                        else
                        {
                            mySqlDataReader2.Close();
                        }
                    }
                    else
                    {
                        mySqlDataReader2.Close();
                    }

                    query = "SELECT idArticulo FROM id_aux WHERE idArticulo = '" + idArticulo + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (!mySqlDataReader2.HasRows)
                    {
                        mySqlDataReader2.Close();

                        query = "INSERT INTO id_aux (idArticulo) VALUES ('" + idArticulo + "')";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        query = "SELECT cmmf, referencia FROM inventario_aux WHERE cmmf = '" + cmmf + "' AND referencia = '" + referencia + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Close();

                            query = "UPDATE inventario_aux SET unidades = (unidades + 1), unidadesTratadas = (unidadesTratadas + 1)  WHERE cmmf = '" + cmmf + "' AND referencia = '" + referencia + "'";
                        }
                        else
                        {
                            mySqlDataReader2.Close();

                            query = "INSERT INTO inventario_aux (cmmf, referencia, unidades, unidadesTratadas) VALUES ('" + cmmf + "', '" + referencia + "', '1', '1')";
                        }

                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();
                    }
                    else
                    {
                        mySqlDataReader2.Close();
                    }

                    finBucle:
                    query = "";
                }
            }
            mySqlDataReader.Close();

            /*
            if (listado == 12)
            {
                query = "SELECT idArticulo, pallets.tipoPallet, CMMF, referenciaProductoTest FROM relacion_num_orden " +
                    "INNER JOIN linea_test_productos ON relacion_num_orden.idArticulo = linea_test_productos.idTest_linea " +
                    "INNER JOIN cabeceras_rma ON linea_test_productos.rma = cabeceras_rma.rma " +
                    "INNER JOIN entradas ON linea_test_productos.rma = entradas.rma " +
                    "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                    "INNER JOIN cabecera_camion on pallets.idCamionSalida = cabecera_camion.idCamion " +
                    "WHERE cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH' AND entradas.numAbono != '' AND (cabeceras_rma.estado != 'Abonado' OR cabeceras_rma.fechaAbono = '0000-00-00')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        query = "SELECT noAbono FROM lineas_rma WHERE idLineas_rma = '" + idArticulo + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            if (mySqlDataReader2["noAbono"].ToString() != "")
                            {
                                mySqlDataReader2.Close();
                                goto finBucle;
                            }
                            else
                            {
                                mySqlDataReader2.Close();
                            }
                        }
                        else
                        {
                            mySqlDataReader2.Close();
                        }

                        idArticulo = mySqlDataReader["idArticulo"].ToString();
                        cmmf = mySqlDataReader["CMMF"].ToString();
                        referencia = mySqlDataReader["referenciaProductoTest"].ToString();

                        query = "SELECT idArticulo FROM id_aux WHERE idArticulo = '" + idArticulo + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (!mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Close();

                            query = "INSERT INTO id_aux (idArticulo) VALUES ('" + idArticulo + "')";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();

                            query = "SELECT cmmf, referencia FROM inventario_aux WHERE cmmf = '" + cmmf + "' AND referencia = '" + referencia + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Close();

                                query = "UPDATE inventario_aux SET unidades = (unidades + 1), unidadesTratadas = (unidadesTratadas + 1)  WHERE cmmf = '" + cmmf + "' AND referencia = '" + referencia + "'";
                            }
                            else
                            {
                                mySqlDataReader2.Close();

                                query = "INSERT INTO inventario_aux (cmmf, referencia, unidades, unidadesTratadas) VALUES ('" + cmmf + "', '" + referencia + "', '1', '1')";
                            }

                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlCommand2.ExecuteNonQuery();
                        }
                        else
                        {
                            mySqlDataReader2.Close();
                        }

                    finBucle:
                        query = "";
                    }
                }

                mySqlDataReader.Close();
            }
            */

            //Inventario físico real Monal
            if (listado == 10)
            {
                query = "SELECT relacion_num_orden.idArticulo, pallets.tipoPallet, cmmf, referencia FROM relacion_num_orden " +
                "INNER JOIN mercancia_parcel ON relacion_num_orden.idArticulo = mercancia_parcel.idProducto " +
                "INNER JOIN pallets ON mercancia_parcel.idPallet = pallets.idPallet " +
                "INNER JOIN cabecera_camion on pallets.idCamionSalida = cabecera_camion.idCamion " +
                "WHERE cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH'";
            }
            //Inventario teórico SEB
            else
            {
                query = "SELECT relacion_num_orden.idArticulo, pallets.tipoPallet, cmmf, mercancia_parcel.referencia FROM relacion_num_orden " +
                "INNER JOIN mercancia_parcel ON relacion_num_orden.idArticulo = mercancia_parcel.idProducto " +
                "INNER JOIN cabecera_parcel ON mercancia_parcel.rma = cabecera_parcel.numSitelicon " +
                "INNER JOIN pallets ON mercancia_parcel.idPallet = pallets.idPallet " +
                "INNER JOIN cabecera_camion on pallets.idCamionSalida = cabecera_camion.idCamion " +
                "WHERE cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH' AND cabecera_parcel.abonado = 'Si'";
            }

            
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    idArticulo = mySqlDataReader["idArticulo"].ToString();
                    cmmf = mySqlDataReader["cmmf"].ToString();
                    referencia = mySqlDataReader["referencia"].ToString();

                    if (cmmf == "")
                    {
                        cmmf = "SIN DOCUMENTAR";
                    }

                    query = "SELECT idArticulo FROM id_aux WHERE idArticulo = '" + idArticulo + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (!mySqlDataReader2.HasRows)
                    {
                        mySqlDataReader2.Close();

                        query = "INSERT INTO id_aux (idArticulo) VALUES ('" + idArticulo + "')";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        query = "SELECT cmmf, referencia FROM inventario_aux WHERE cmmf = '" + cmmf + "' AND referencia = '" + referencia + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Close();

                            query = "UPDATE inventario_aux SET unidades = (unidades + 1), unidadesTratadas = (unidadesTratadas + 1)  WHERE cmmf = '" + cmmf + "' AND referencia = '" + referencia + "'";
                        }
                        else
                        {
                            mySqlDataReader2.Close();

                            query = "INSERT INTO inventario_aux (cmmf, referencia, unidades, unidadesTratadas) VALUES ('" + cmmf + "', '" + referencia + "', '1', '1')";
                        }

                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();
                    }
                    else
                    {
                        mySqlDataReader2.Close();
                    }
                }
            }
            mySqlDataReader.Close();

            //Inventario físico real Monal
            if (listado == 10)
            {
                query = "SELECT idArticulo, pallets.tipoPallet, referencia FROM relacion_num_orden " +
                    "INNER JOIN lineas_acer ON relacion_num_orden.idArticulo = lineas_acer.idLineasAcer " +
                    "INNER JOIN pallets ON lineas_acer.palletDestino = pallets.idPallet " +
                    "INNER JOIN cabecera_camion on pallets.idCamionSalida = cabecera_camion.idCamion " +
                    "WHERE cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH'";
            }
            //Inventario teórico SEB
            else
            {
                query = "SELECT idArticulo, pallets.tipoPallet, referencia FROM relacion_num_orden " +
                    "INNER JOIN lineas_acer ON relacion_num_orden.idArticulo = lineas_acer.idLineasAcer " +
                    "INNER JOIN cabeceras_acer ON lineas_acer.rma = cabeceras_acer.rma " +
                    "INNER JOIN pallets ON lineas_acer.palletDestino = pallets.idPallet " +
                    "INNER JOIN cabecera_camion on pallets.idCamionSalida = cabecera_camion.idCamion " +
                    "WHERE cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH' AND cabeceras_acer.fechaAbono > '1111-11-11'";
            }

            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {

                while (mySqlDataReader.Read())
                {
                    idArticulo = mySqlDataReader["idArticulo"].ToString();
                    cmmf = "SIN DOCUMENTAR";
                    referencia = mySqlDataReader["referencia"].ToString();

                    query = "SELECT idArticulo FROM id_aux WHERE idArticulo = '" + idArticulo + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (!mySqlDataReader2.HasRows)
                    {
                        mySqlDataReader2.Close();

                        query = "INSERT INTO id_aux (idArticulo) VALUES ('" + idArticulo + "')";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        query = "SELECT cmmf, referencia FROM inventario_aux WHERE cmmf = '" + cmmf + "' AND referencia = '" + referencia + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Close();

                            query = "UPDATE inventario_aux SET unidades = (unidades + 1), unidadesTratadas = (unidadesTratadas + 1)  WHERE cmmf = '" + cmmf + "' AND referencia = '" + referencia + "'";
                        }
                        else
                        {
                            mySqlDataReader2.Close();

                            query = "INSERT INTO inventario_aux (cmmf, referencia, unidades, unidadesTratadas) VALUES ('" + cmmf + "', '" + referencia + "', '1', '1')";
                        }

                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();
                    }
                    else
                    {
                        mySqlDataReader2.Close();
                    }
                }
            }
            mySqlDataReader.Close();

            //Inventario físico real Monal
            if (listado == 10)
            {
                query = "SELECT idArticulo, pallets.tipoPallet, cmmf, referencia FROM relacion_num_orden " +
                    "INNER JOIN lineas_roturas ON relacion_num_orden.idArticulo = lineas_roturas.idLineasRoturas " +
                    "INNER JOIN pallets ON lineas_roturas.palletDestino = pallets.idPallet " +
                    "INNER JOIN cabecera_camion on pallets.idCamionSalida = cabecera_camion.idCamion " +
                    "WHERE cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH'";
            }
            //Inventario teórico SEB
            else
            {
                query = "SELECT idArticulo, pallets.tipoPallet, cmmf, referencia FROM relacion_num_orden " +
                    "INNER JOIN lineas_roturas ON relacion_num_orden.idArticulo = lineas_roturas.idLineasRoturas " +
                    "INNER JOIN cabeceras_roturas ON lineas_roturas.rma = cabeceras_roturas.rma " +
                    "INNER JOIN pallets ON lineas_roturas.palletDestino = pallets.idPallet " +
                    "INNER JOIN cabecera_camion on pallets.idCamionSalida = cabecera_camion.idCamion " +
                    "WHERE cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH' AND cabeceras_roturas.fechaAbono > '1111-11-11'";
            }

            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    idArticulo = mySqlDataReader["idArticulo"].ToString();
                    cmmf = mySqlDataReader["cmmf"].ToString();
                    referencia = mySqlDataReader["referencia"].ToString();

                    query = "SELECT idArticulo FROM id_aux WHERE idArticulo = '" + idArticulo + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (!mySqlDataReader2.HasRows)
                    {
                        mySqlDataReader2.Close();

                        query = "INSERT INTO id_aux (idArticulo) VALUES ('" + idArticulo + "')";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();

                        query = "SELECT cmmf, referencia FROM inventario_aux WHERE cmmf = '" + cmmf + "' AND referencia = '" + referencia + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Close();

                            query = "UPDATE inventario_aux SET unidades = (unidades + 1), unidadesTratadas = (unidadesTratadas + 1)  WHERE cmmf = '" + cmmf + "' AND referencia = '" + referencia + "'";
                        }
                        else
                        {
                            mySqlDataReader2.Close();

                            query = "INSERT INTO inventario_aux (cmmf, referencia, unidades, unidadesTratadas) VALUES ('" + cmmf + "', '" + referencia + "', '1', '1')";
                        }

                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlCommand2.ExecuteNonQuery();
                    }
                    else
                    {
                        mySqlDataReader2.Close();
                    }
                }
            }
            mySqlDataReader.Close();
        }

        public void eliminarRegistrosAntiguos()
        {
            MySqlDataReader mySqlDataReader;
            MySqlCommand mySqlCommand, mySqlCommand2;

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            String query = "SELECT rma FROM cabeceras_rma WHERE cabeceras_rma.rma < '2024-01-01'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    query = "DELETE FROM lineas_rma WHERE rma = '" + mySqlDataReader["rma"].ToString() + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlCommand2.ExecuteNonQuery();

                    query = "DELETE FROM linea_test_productos WHERE rma = '" + mySqlDataReader["rma"].ToString() + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlCommand2.ExecuteNonQuery();

                    query = "DELETE FROM cabeceras_rma WHERE rma = '" + mySqlDataReader["rma"].ToString() + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlCommand2.ExecuteNonQuery();
                }
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
        }
    }
} 

