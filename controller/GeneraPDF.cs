using iTextSharp.text;
using iTextSharp.text.pdf;
using MySql.Data.MySqlClient;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing.Printing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Web.Mvc;
using System.Windows.Forms;

namespace Gestor_Monal.controller
{
    class GeneraPDF
    {
        private MySqlConnection mySqlConection = null, mySqlConection2 = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand, mySqlCommand2;
        private MySqlDataReader mySqlDataReader, mySqlDataReader2;

        public void generaPDF(String nombrePallet, int idUsuario, Boolean abreDocumento)
        {
            String query = "";

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            Document doc = new Document(PageSize.A4);
            String path = Directory.GetCurrentDirectory() + "\\Resources\\Packing-List\\" + nombrePallet + ".pdf";
            PdfWriter.GetInstance(doc, new FileStream(path, FileMode.OpenOrCreate));
            doc.Open();

            String idPallet = "";
            query = "SELECT idPallet FROM pallets WHERE nombrePallet = '" + nombrePallet + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                idPallet = mySqlDataReader["idPallet"].ToString();
            }
            mySqlDataReader.Close();

            Font newFont = new Font(Font.FontFamily.HELVETICA, 25.0f);
            Chunk pallet = new Chunk(nombrePallet, newFont);
            doc.Add(pallet);

            Paragraph spacer = new Paragraph("")
            {
                SpacingBefore = 10f,
                SpacingAfter = 10f
            };
            doc.Add(spacer);

            PdfPTable headerTable = new PdfPTable(new[] { .75f, 2f })
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                WidthPercentage = 100,
                DefaultCell = { MinimumHeight = 22f }
            };

            headerTable.AddCell("Fecha cierre");
            headerTable.AddCell(DateTime.Now.ToString());

            headerTable.AddCell("Personal cierre");

            headerTable.AddCell(idUsuario.ToString());
            headerTable.AddCell("Unidades totales");

            query = "SELECT COUNT(*) AS totalUd FROM relacion_num_orden WHERE idPallet = '" + idPallet + "'";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                mySqlDataReader.Read();

                headerTable.AddCell(mySqlDataReader["totalUd"].ToString());
            }
            mySqlDataReader.Close();

            doc.Add(headerTable);


            PdfPTable tableAgrupado = new PdfPTable(new[] { 1f, 1f, .75f, 1f })
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                WidthPercentage = 100,
                DefaultCell = { MinimumHeight = 22f }
            };

            tableAgrupado.AddCell("CMMF");
            tableAgrupado.AddCell("Referencia");
            tableAgrupado.AddCell("Unidades");
            tableAgrupado.AddCell("RMA");

            //____PRIMERO CARGAMOS LOS DATOS AGRUPADOS___

            doc.Add(spacer); doc.Add(spacer);
            newFont = new Font(Font.FontFamily.HELVETICA, 18.0f);
            pallet = new Chunk("AGRUPADO", newFont);
            doc.Add(pallet);

            //Primero de test normal y agencia (sin parcel)
            query = "SELECT CMMF, referenciaProductoTest, COUNT(*) AS unidades, rma FROM linea_test_productos " +
            "WHERE idPallet = '" + idPallet + "' GROUP BY rma, CMMF";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    tableAgrupado.AddCell(mySqlDataReader["CMMF"].ToString());
                    tableAgrupado.AddCell(mySqlDataReader["referenciaProductoTest"].ToString());
                    tableAgrupado.AddCell(mySqlDataReader["unidades"].ToString());
                    tableAgrupado.AddCell(mySqlDataReader["rma"].ToString());
                }
            }
            mySqlDataReader.Close();

            //Parcel
            query = "SELECT cmmf, referencia, COUNT(*) AS unidades, rma FROM mercancia_parcel " +
            "WHERE idPallet = '" + idPallet + "' GROUP BY rma, cmmf";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    tableAgrupado.AddCell(mySqlDataReader["cmmf"].ToString());
                    tableAgrupado.AddCell(mySqlDataReader["referencia"].ToString());
                    tableAgrupado.AddCell(mySqlDataReader["unidades"].ToString());
                    tableAgrupado.AddCell(mySqlDataReader["rma"].ToString());
                }
            }
            mySqlDataReader.Close();

            //Roturas
            query = "SELECT cmmf, referencia, COUNT(*) AS unidades, rma FROM lineas_roturas " +
            "WHERE palletDestino = '" + idPallet + "' GROUP BY rma, cmmf";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    tableAgrupado.AddCell(mySqlDataReader["cmmf"].ToString());
                    tableAgrupado.AddCell(mySqlDataReader["referencia"].ToString());
                    tableAgrupado.AddCell(mySqlDataReader["unidades"].ToString());
                    tableAgrupado.AddCell(mySqlDataReader["rma"].ToString());
                }
            }
            mySqlDataReader.Close();

            //Acer
            query = "SELECT referencia, COUNT(*) AS unidades, rma FROM lineas_acer " +
            "WHERE palletDestino = '" + idPallet + "' GROUP BY rma, referencia";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    tableAgrupado.AddCell("");
                    tableAgrupado.AddCell(mySqlDataReader["referencia"].ToString());
                    tableAgrupado.AddCell(mySqlDataReader["unidades"].ToString());
                    tableAgrupado.AddCell(mySqlDataReader["rma"].ToString());
                }
            }
            mySqlDataReader.Close();

            doc.Add(spacer);

            doc.Add(tableAgrupado);

            doc.Add(spacer); doc.Add(spacer);

            newFont = new Font(Font.FontFamily.HELVETICA, 18.0f);
            pallet = new Chunk("DESAGRUPADO", newFont);
            doc.Add(pallet);

            PdfPTable table = new PdfPTable(new[] { .75f, 1.5f, 1f, 1f, .75f, 1f })
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                WidthPercentage = 100,
                DefaultCell = { MinimumHeight = 22f }
            };

            table.AddCell("N. Orden");
            table.AddCell("ID");
            table.AddCell("CMMF");
            table.AddCell("Referencia");
            table.AddCell("Unidades");
            table.AddCell("RMA");

            query = "SELECT idArticulo, numOrden FROM relacion_num_orden WHERE idPallet = '" + idPallet+ "' ORDER BY numOrden ASC";
            mySqlCommand = new MySqlCommand(query, mySqlConection);
            mySqlDataReader = mySqlCommand.ExecuteReader();

            if (mySqlDataReader.HasRows)
            {
                while (mySqlDataReader.Read())
                {
                    //Revisamos primero en linea_test_prodcutos, dónde está agencia (menos parcel) y test noram
                    query = "SELECT numOrden, idTest_linea, CMMF, referenciaProductoTest, rma FROM linea_test_productos " +
                    "WHERE idTest_linea = '" + mySqlDataReader["idArticulo"].ToString() + "'";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        mySqlDataReader2.Read();

                        table.AddCell(mySqlDataReader["numOrden"].ToString());
                        table.AddCell(mySqlDataReader2["idTest_linea"].ToString());
                        table.AddCell(mySqlDataReader2["CMMF"].ToString());
                        table.AddCell(mySqlDataReader2["referenciaProductoTest"].ToString());
                        table.AddCell("1");
                        table.AddCell(mySqlDataReader2["rma"].ToString());

                        mySqlDataReader2.Close();
                    }
                    //Si no tiene líneas revisaremos en mercancia_parcel, para ver si se trata de parcel.
                    else
                    {
                        mySqlDataReader2.Close();

                        query = "SELECT idProducto, cmmf, referencia, rma FROM mercancia_parcel " +
                            "WHERE idProducto = '" + mySqlDataReader["idArticulo"].ToString() + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();
                            
                            table.AddCell(mySqlDataReader["numOrden"].ToString());
                            table.AddCell(mySqlDataReader2["idProducto"].ToString());
                            table.AddCell(mySqlDataReader2["cmmf"].ToString());
                            table.AddCell(mySqlDataReader2["referencia"].ToString());
                            table.AddCell("1");
                            table.AddCell(mySqlDataReader2["rma"].ToString());
                            
                            mySqlDataReader2.Close();
                        }
                        //En caso de que tampoco se trate de Parcel revisaré  lineas_roturas, para ver si se trata de roturas.
                        else
                        {
                            mySqlDataReader2.Close();

                            query = "SELECT idLineasRoturas, cmmf, referencia, rma FROM lineas_roturas " +
                            "WHERE idLineasRoturas = '" + mySqlDataReader["idArticulo"].ToString() + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Read();
                                
                                table.AddCell(mySqlDataReader["numOrden"].ToString());
                                table.AddCell(mySqlDataReader2["idLineasRoturas"].ToString());
                                table.AddCell(mySqlDataReader2["cmmf"].ToString());
                                table.AddCell(mySqlDataReader2["referencia"].ToString());
                                table.AddCell("1");
                                table.AddCell(mySqlDataReader2["rma"].ToString());
                                
                                mySqlDataReader2.Close();
                            }
                            //En caso de que tampoco se trate de roturas revisaré  lineas_acer, para ver si se trata de acer.
                            else
                            {
                                mySqlDataReader2.Close();

                                query = "SELECT idLineasAcer, referencia, rma FROM lineas_acer " +
                                    "WHERE idLineasAcer = '" + mySqlDataReader["idArticulo"].ToString() + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();
                                    
                                    table.AddCell(mySqlDataReader["numOrden"].ToString());
                                    table.AddCell(mySqlDataReader2["idLineasAcer"].ToString());
                                    table.AddCell("");
                                    table.AddCell(mySqlDataReader2["referencia"].ToString());
                                    table.AddCell("1");
                                    table.AddCell(mySqlDataReader2["rma"].ToString());
                                }
                                mySqlDataReader2.Close();
                            }
                        }
                    }
                }
            }
            mySqlDataReader.Close();

            doc.Add(spacer);

            doc.Add(table);

            doc.Close();

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

            MessageBox.Show("Packing List generado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            if (abreDocumento)
            {
                Process process = new Process();
                process.StartInfo.FileName = Directory.GetCurrentDirectory() + "\\Resources\\Packing-List\\" + nombrePallet + ".pdf";
                process.Start();
            }
        }

        public void generaPDFContenidoCamion(int idCamion, int idUsuario)
        {
            try
            {
                String query = "";

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

                query = "SELECT NCamion, fechaEntrega, transporte.nombreEmpresa FROM cabecera_camion " +
                    "INNER JOIN transporte ON cabecera_camion.idTransporte = transporte.idTransporte " +
                    "WHERE idCamion = '" + idCamion + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                String camion = "", fechaSalida = "";

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    camion = mySqlDataReader["NCamion"].ToString() + ". " + mySqlDataReader["nombreEmpresa"].ToString();
                    fechaSalida = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                }
                mySqlDataReader.Close();

                Document doc = new Document(PageSize.A4);
                String path = Directory.GetCurrentDirectory() + "\\Resources\\Packing-List\\Camión\\" + camion + ".pdf";
                PdfWriter.GetInstance(doc, new FileStream(path, FileMode.OpenOrCreate));
                doc.Open();

                Font newFont = new Font(Font.FontFamily.HELVETICA, 25.0f);
                Chunk pallet = new Chunk(camion, newFont);
                doc.Add(pallet);

                Paragraph spacer = new Paragraph("")
                {
                    SpacingBefore = 10f,
                    SpacingAfter = 10f
                };
                doc.Add(spacer);

                PdfPTable headerTable = new PdfPTable(new[] { .75f, 2f })
                {
                    HorizontalAlignment = Element.ALIGN_LEFT,
                    WidthPercentage = 100,
                    DefaultCell = { MinimumHeight = 22f }
                };

                headerTable.AddCell("Fecha confirmación");
                headerTable.AddCell(DateTime.Now.ToString());

                headerTable.AddCell("Fecha salida programada");
                headerTable.AddCell(fechaSalida);

                headerTable.AddCell("Personal confirmación");

                query = "SELECT username FROM usuarios WHERE idUser = '" + idUsuario + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    headerTable.AddCell(idUsuario + ". " + mySqlDataReader["username"].ToString());
                }
                mySqlDataReader.Close();

                headerTable.AddCell("pallets totales");

                query = "SELECT COUNT(*) AS totalPallets FROM camion_pallet WHERE idCamion = '" + idCamion + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    headerTable.AddCell(mySqlDataReader["totalPallets"].ToString());
                }
                mySqlDataReader.Close();

                doc.Add(headerTable);


                PdfPTable table = new PdfPTable(new[] { 0.75f, 1.5f, 2f, 1f })
                {
                    HorizontalAlignment = Element.ALIGN_LEFT,
                    WidthPercentage = 100,
                    DefaultCell = { MinimumHeight = 22f }
                };

                table.AddCell("Num.");
                table.AddCell("ID");
                table.AddCell("Nombre pallet");
                table.AddCell("Unidades totales");

                query = "SELECT pallets.idPallet, nombrePallet " +
                    "FROM pallets " +
                    "INNER JOIN camion_pallet ON pallets.idPallet = camion_pallet.idPallet " +
                    "WHERE idCamion = '" + idCamion + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    MySqlCommand mySqlCommand2;
                    MySqlDataReader mySqlDataReader2;
                    int cont = 1;

                    while (mySqlDataReader.Read())
                    {
                        query = "SELECT COUNT(*) as unidadesTotales FROM linea_test_productos WHERE idPallet = '" + mySqlDataReader["idPallet"].ToString() + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            table.AddCell(cont.ToString());
                            table.AddCell(mySqlDataReader["idPallet"].ToString());
                            table.AddCell(mySqlDataReader["nombrePallet"].ToString());
                            table.AddCell(mySqlDataReader2["unidadesTotales"].ToString());
                            cont++;
                        }
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();

                doc.Add(spacer);

                doc.Add(table);

                doc.Close();

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

                MessageBox.Show("Packing List generado correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = path;
                process.Start();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al generar el Packing List del camión. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void generaPDFCarteleraPallet(String nombrePallet, int idUsuario)
        {
            try
            {
                Document doc = new Document(PageSize.A4);
                String path = Directory.GetCurrentDirectory() + "\\Resources\\Cartelas\\Cartela_" + nombrePallet.Replace(".", " ").Replace("/", "-") + ".pdf";
                PdfWriter.GetInstance(doc, new FileStream(path, FileMode.OpenOrCreate));
                doc.Open();

                Paragraph spacer = new Paragraph("")
                {
                    SpacingBefore = 200f,
                    SpacingAfter = 200f
                };

                doc.Add(spacer);

                Font newFont = new Font(Font.FontFamily.HELVETICA, 60.0f);

                if (nombrePallet.Contains("Planchas/Generadores"))
                {
                    nombrePallet = nombrePallet.Replace("Planchas/Generadores", "P/G");
                }

                if (nombrePallet.Contains("."))
                {
                    String[] nombrePalletSplit = nombrePallet.Split('.');

                    if(nombrePalletSplit.Length < 2)
                    {
                        Chunk pallet = new Chunk(("\n\n\n\n\n\n\n\n\n" + nombrePallet.Split('.')[0] + "\n\n\n\n" + nombrePallet.Split('.')[1].Substring(1)), newFont);
                        doc.Add(pallet);
                    }
                    else
                    {
                        Chunk pallet = new Chunk(("\n\n\n\n\n\n\n\n\n" + nombrePallet.Split('.')[0] + "\n\n\n\n" + nombrePallet.Replace(nombrePallet.Split('.')[0], "").Substring(1)), newFont);
                        doc.Add(pallet);
                    }
                }
                else
                {
                    Chunk pallet = new Chunk(("\n\n\n\n\n\n\n\n\n" + nombrePallet), newFont);
                    doc.Add(pallet);
                }
                

                doc.Add(spacer);

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String usuario = "Personal apertura pallet: " + idUsuario.ToString();

                newFont = new Font(Font.FontFamily.HELVETICA, 18.0f);
                Chunk persona = new Chunk((usuario + "\n"), newFont);
                doc.Add(persona);

                Chunk hora = new Chunk(("Hora apertura pallet: " + DateTime.Now.ToString()), newFont);
                doc.Add(hora);

                doc.Close();

                MessageBox.Show("Cartela generada correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = path;
                process.Start();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al generar la cartela del pallet recién abierto.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void generaCartelaNoSeb(String nombreCartela, String bultos, String rma, String mercancia, String cliente)
        {
            try
            {
                String path = Directory.GetCurrentDirectory() + "\\Resources\\Cartelas\\NoSeb\\" + nombreCartela + ".pdf";
                PdfReader reader = new PdfReader(Directory.GetCurrentDirectory() + "\\Resources\\plantillas\\plantilla_cartela_no_seb.pdf");
                // Crear un objeto PdfStamper para escribir en el PDF

                PdfStamper stamper = new PdfStamper(reader, new FileStream(path, FileMode.Create));

                // Obtener el objeto PdfContentByte del PdfStamper
                PdfContentByte pcb = stamper.GetOverContent(1);

                // Agregar texto al PDF
                BaseFont bf = BaseFont.CreateFont(BaseFont.HELVETICA, BaseFont.CP1252, BaseFont.NOT_EMBEDDED);
                pcb.BeginText();
                pcb.SetFontAndSize(bf, 28);

                pcb.ShowTextAligned(Element.ALIGN_LEFT, DateTime.Now.ToString("dd"), 230, 658, 0);
                pcb.ShowTextAligned(Element.ALIGN_LEFT, DateTime.Now.ToString("MMMM"), 290, 658, 0);
                pcb.ShowTextAligned(Element.ALIGN_LEFT, DateTime.Now.ToString("yyyy"), 450, 658, 0);

                pcb.ShowTextAligned(Element.ALIGN_LEFT, bultos, 178, 568, 0);
                pcb.ShowTextAligned(Element.ALIGN_LEFT, mercancia, 100, 520, 0);
                pcb.ShowTextAligned(Element.ALIGN_LEFT, rma, 265, 342, 0);
                pcb.ShowTextAligned(Element.ALIGN_LEFT, cliente, 50, 300, 0);

                pcb.EndText();
                stamper.Close();
                reader.Close();

                MessageBox.Show("Cartela generada correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = path;
                process.Start();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error al generar la cartela del pallet recién abierto.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
