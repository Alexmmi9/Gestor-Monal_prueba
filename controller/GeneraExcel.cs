 using System;
using System.Collections.Generic;
using OfficeOpenXml;
using System.IO;
using OfficeOpenXml.Style;
using System.Windows.Forms;
using Microsoft.Office.Interop.Excel;
using System.Drawing;
using System.Diagnostics;
using MySql.Data.MySqlClient;
using Gestor_Monal.view;
using Gestor_Monal_prueba.utilities;
using Gestor_Monal.model;
using Gestor_Monal_prueba.model;

namespace Gestor_Monal.controller
{
    class GeneraExcel
    {

        private String[] letras_columnas = { "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R" };
        private String[] letras_columnasFacturacion = { "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P" };
        private Consultar consultar = new Consultar();


        private System.Windows.Forms.TextBox tbObservaciones_consultarTest, tbObservacionesTest_consultarTest;
        private System.Windows.Forms.ComboBox cmbNumAlbaran_consultarTest;
        private DateTimePicker dtpFechaAbono_consultarTest;

        public GeneraExcel(System.Windows.Forms.TextBox tbObservaciones_consultarTest, System.Windows.Forms.TextBox tbObservacionesTest_consultarTest,
            System.Windows.Forms.ComboBox cmbNumAlbaran_consultarTest, DateTimePicker dtpFechaAbono_consultarTest)
        {
            this.tbObservaciones_consultarTest = tbObservaciones_consultarTest;
            this.tbObservacionesTest_consultarTest = tbObservacionesTest_consultarTest;
            this.cmbNumAlbaran_consultarTest = cmbNumAlbaran_consultarTest;
            this.dtpFechaAbono_consultarTest = dtpFechaAbono_consultarTest;
        }

        public GeneraExcel(){}

        public int genera_excel(ComboBox cmbRMA_consultarTest, System.Windows.Forms.TextBox tbCamion_consultarTest,
            System.Windows.Forms.TextBox tbNombre_consultarTest, System.Windows.Forms.ComboBox cmbDiaTest_consultarTest,
            System.Windows.Forms.ComboBox cmbManipulador_consultarTest, System.Windows.Forms.TextBox tbMoPed_consultarTest,
            DataGridView dgvConsultarTest, System.Windows.Forms.TextBox tbNDevolucion_consultarTest,
            System.Windows.Forms.ComboBox cmbFechaEntrada_consultarTest, String[] arrayRMAs, int imprimir)
        {

            try
            {
                //Importante, si no da fallos de licencia
                ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
                ExcelPackage package;
                DataGridViewRow rowAnterior = null;
                Boolean error = true;

                String path = Directory.GetCurrentDirectory();
                String ruta = path + "\\Resources\\plantilla_hojaTest.xlsx";
                String ruta_excel = "";
                String ruta_pdf = "";

                
                if(imprimir == 1)
                {
                    ruta_excel = path + "\\Resources\\RMAs\\RMAs_agrupados\\" + arrayRMAs[0] + ".xlsx";
                    ruta_pdf = path + "\\Resources\\RMAs\\RMAs_agrupados\\" + arrayRMAs[0] + ".pdf";
                }
                else
                {
                    ruta_excel = path + "\\Resources\\RMAs\\" + arrayRMAs[0] + ".xlsx";
                    ruta_pdf = path + "\\Resources\\RMAs\\" + arrayRMAs[0] + ".pdf";
                }

                int fila = 2, rmasTratados = 0, contFilas2 = 0;
                
                File.Copy(ruta, ruta_excel, true);

                using (package = new ExcelPackage(new FileInfo(ruta_excel)))
                {
                    ExcelWorksheet hoja = package.Workbook.Worksheets[0];

                    foreach (String rma in arrayRMAs)
                    {
                        int contObservaciones = 0;

                        DateTime fechaUno = Convert.ToDateTime("2000-01-01 00:00:00");
                        DateTime fechaDos = Convert.ToDateTime(DateTime.Now);

                        TimeSpan difFechas = fechaDos - fechaUno;

                        hoja.Cells["A" + (fila + 2)].Value = difFechas.TotalMinutes;

                        //Imprimimos la cabecera del rma 
                        hoja.Cells["B" + (fila)].Value = "  " + tbCamion_consultarTest.Text;
                        hoja.Cells["B" + (fila + 1)].Value = "  " + cmbFechaEntrada_consultarTest.Text;
                        hoja.Cells["E" + (fila)].Value = "  " + tbNombre_consultarTest.Text;
                        hoja.Cells["P" + (fila)].Value = "  " + cmbDiaTest_consultarTest.Text;
                        hoja.Cells["P" + (fila + 1)].Value = "  " + cmbManipulador_consultarTest.Text;
                        hoja.Cells["G" + (fila + 1)].Value = "  " + tbNDevolucion_consultarTest.Text;
                        hoja.Cells["P" + (fila + 2)].Value = "  " + tbMoPed_consultarTest.Text;
                        hoja.Cells["Q" + (fila + 6)].Value = "  " + cmbRMA_consultarTest.Text;

                        if (cmbRMA_consultarTest.Text.Contains("AMZ") || cmbRMA_consultarTest.Text.Contains("HB"))
                        {
                            hoja.Cells["Q" + (fila + 6)].Style.Font.Size = 10;
                        }
                        else
                        {
                            hoja.Cells["Q" + (fila + 6)].Style.Font.Size = 16;
                        }

                        hoja.Cells["Q" + (fila + 6)].Style.Font.Bold = true;
                        hoja.Cells["D" + (fila + 3)].Value = tbObservacionesTest_consultarTest.Text;

                        int unidades = 0, cont = 0, contFilas = 0, unidadesTotales = 0;
                        //Empezaremos a escribir en la fila 9 de cada página
                        fila += 7;
                        String cmmfAux = "";
                        Boolean colorear;

                        //imprimimos todas las lineas dentro del dgv
                        foreach (DataGridViewRow row in dgvConsultarTest.Rows)
                        {
                            colorear = false;
                            hoja.InsertRow(fila, 1);
                            contFilas2++;

                            try
                            {
                                hoja.Cells["A" + fila].Value = row.Cells["orden_consultarTest"].Value.ToString();
                            }
                            catch (NullReferenceException)
                            {
                                hoja.Cells["A" + fila].Value = "";
                            }

                            hoja.Cells["A" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                            hoja.Cells["B" + fila].Value = row.Cells["cmmf_consultarTest"].Value.ToString();
                            hoja.Cells["B" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                            if (cmmfAux != row.Cells["cmmf_consultarTest"].Value.ToString())
                            {
                                unidades = 0;
                                cont = 0;
                            }
                            else
                            {
                                cont++;
                            }

                            try
                            {
                                hoja.Cells["D" + fila].Value = row.Cells["referencia_consultarTest"].Value.ToString();
                                hoja.Cells["D" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                                String[] idFamilia = row.Cells["familia_consultarTest"].Value.ToString().Split('.');
                                hoja.Cells["G" + fila].Value = idFamilia[0];
                                hoja.Cells["G" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                            }
                            catch (NullReferenceException) { }
                            
                            if (row.Cells["fechaCompra_consultarTest"].Style.BackColor != System.Drawing.Color.FromArgb(255, 245, 183, 177))
                            {
                                try
                                {
                                    hoja.Cells["H" + fila].Value = row.Cells["fechaCompra_consultarTest"].Value.ToString();
                                    hoja.Cells["H" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                                    hoja.Cells["I" + fila].Value = row.Cells["fechaFabrik_consultarTest"].Value.ToString();
                                    hoja.Cells["I" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                                    hoja.Cells["J" + fila].Value = row.Cells["garantia_consultarTest"].Value.ToString();
                                    hoja.Cells["J" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                }
                                catch (NullReferenceException) { }

                                try
                                {
                                    String codigo = row.Cells["testIris_consultarTest"].Value.ToString();

                                    if (codigo != "")
                                    {
                                        if (codigo.ToLower() == "no")
                                        {
                                            hoja.Cells["K" + fila].Value = codigo;
                                            hoja.Cells["K" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                        }
                                        else
                                        {
                                            String[] codigoIris = codigo.Split(' ');

                                            hoja.Cells["K" + fila].Value = codigoIris[0];
                                            hoja.Cells["K" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                            hoja.Cells["L" + fila].Value = codigoIris[1];
                                            hoja.Cells["L" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                            hoja.Cells["M" + fila].Value = codigoIris[2];
                                            hoja.Cells["M" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                            hoja.Cells["N" + fila].Value = codigoIris[3];
                                            hoja.Cells["N" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                        }
                                    }

                                    hoja.Cells["O" + fila].Value = row.Cells["conclusion_consultarTest"].Value.ToString();
                                    hoja.Cells["O" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                }
                                catch (NullReferenceException) { }
                            }
                            try
                            {
                                hoja.Cells["P" + fila].Value = row.Cells["unidades_consultarTest"].Value.ToString();
                                hoja.Cells["P" + fila].Value = row.Cells["unidades_consultarTest"].Value.ToString();
                            }
                            catch (NullReferenceException) { }
                            
                            try
                            {
                                if(row.Cells["cmmf_consultarTest"].Style.BackColor != System.Drawing.Color.FromArgb(255, 245, 183, 177))
                                {
                                    unidades += int.Parse(hoja.Cells["P" + fila].Value.ToString());
                                }
                                /*
                                if (row.Cells["palletDestino_consultarTest"].Value.ToString() != "Eliminado")
                                {
                                    unidades += int.Parse(hoja.Cells["P" + fila].Value.ToString());
                                }
                                */
                            }
                            catch (NullReferenceException) { }

                            try
                            {
                                unidadesTotales += int.Parse(hoja.Cells["P" + fila].Value.ToString());
                            }
                            catch (Exception) { }

                            if (row.Cells["fechaCompra_consultarTest"].Style.BackColor == System.Drawing.Color.FromArgb(255, 245, 183, 177))
                            {
                                hoja.Cells["Q" + fila].Value = "ANULADA";
                                colorear = true;
                            }
                            else if (row.Cells["fechaCompra_consultarTest"].Style.BackColor == System.Drawing.Color.FromArgb(255, 210, 180, 222))
                            {
                                try
                                {
                                    if (rowAnterior.Cells["observaciones_consultarTest"].Value.ToString() == row.Cells["cmmf_consultarTest"].Value.ToString())
                                    {
                                        hoja.Cells["Q" + fila].Value = "REEMPLAZADA";
                                    }
                                    else
                                    {
                                        hoja.Cells["Q" + fila].Value = "NUEVA";
                                    }
                                }
                                catch (NullReferenceException) { }
                                catch (ArgumentOutOfRangeException)
                                {
                                    hoja.Cells["Q" + fila].Value = "NUEVA";
                                }
                                colorear = true;
                            }
                            else
                            {
                                hoja.Cells["Q" + fila].Value = "";
                            }

                            if (dgvConsultarTest.Columns["numEntrada_consultarTest"].Visible == true)
                            {
                                if(row.Cells["numEntrada_consultarTest"].Value.ToString() != "0")
                                {
                                    hoja.Cells["S" + fila].Value = row.Cells["numEntrada_consultarTest"].Value.ToString();
                                }
                            }

                            hoja.Cells["Q" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                            hoja.Cells["B" + fila + ":C" + fila].Merge = true;
                            hoja.Cells["D" + fila + ":F" + fila].Merge = true;
                            hoja.Cells["Q" + fila + ":R" + fila].Merge = true;

                            //Damos formato a las celdas de la fila
                            foreach (String letra_columna in letras_columnas)
                            {
                                hoja.Row(fila).Height = 22;
                                hoja.Row(fila).Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                                hoja.Cells[letra_columna + fila].Style.Font.Size = 12;
                                hoja.Cells[letra_columna + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                                if (letra_columna.Equals("D"))
                                {
                                    hoja.Cells[letra_columna + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                }
                                else if (letra_columna.Equals("E"))
                                {
                                    hoja.Cells[letra_columna + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                }
                                else
                                {
                                    hoja.Cells[letra_columna + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells[letra_columna + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                }
                                hoja.Cells[letra_columna + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra_columna + fila].Style.Border.Top.Style = ExcelBorderStyle.Thin;
                            }

                            //Cambiamos el System.Drawing.Color del fondo de la fila cuando esta sea par, para que sea más fácil la lectura del archivo
                            /*
                            Comentamos la función, ya no quieren que aparezca fila si fila no para distinguir fácilmente
                            if (fila % 2 == 0)
                            {
                                String range = "A" + fila.ToString() + ":R" + fila.ToString();
                                System.Drawing.Color colFromHex = System.Drawing.ColorTranslator.FromHtml("#D5DBDB");
                                hoja.Cells[range].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                hoja.Cells[range].Style.Fill.BackgroundColor.SetColor(colFromHex);
                            }
                            */

                            String observaciones = "";

                            try
                            {
                                observaciones = row.Cells["observaciones_consultarTest"].Value.ToString();
                            }
                            catch (NullReferenceException) { }
                            

                            if (observaciones != "")
                            {
                                colorear = true;
                            }

                            //Ahora quieren que salga coloreada la que tenga algún cambio o la que tenga observaciones
                            if (colorear)
                            {
                                String range = "A" + fila.ToString() + ":R" + fila.ToString();
                                System.Drawing.Color colFromHex = System.Drawing.ColorTranslator.FromHtml("#D5DBDB");
                                hoja.Cells[range].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                hoja.Cells[range].Style.Fill.BackgroundColor.SetColor(colFromHex);
                            }


                            rowAnterior = row;

                            if (observaciones != "" && (row.Index == (dgvConsultarTest.RowCount - 1) || observaciones != dgvConsultarTest.Rows[row.Index + 1].Cells["cmmf_consultarTest"].Value.ToString()))
                            {
                                fila++;
                                hoja.InsertRow(fila, 1);
                                hoja.Cells["A" + fila].Value = observaciones;
                                hoja.Cells["A" + fila + ":R" + fila].Merge = true;
                                hoja.Cells["A" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                hoja.Cells["A" + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                hoja.Cells["R" + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;

                                String range = "A" + fila.ToString() + ":R" + fila.ToString();
                                System.Drawing.Color colFromHex = System.Drawing.ColorTranslator.FromHtml("#D5DBDB");
                                hoja.Cells[range].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                hoja.Cells[range].Style.Fill.BackgroundColor.SetColor(colFromHex);

                                contObservaciones ++;
                            }

                            try
                            {
                                if (cont >= 1 && (row.Index == (dgvConsultarTest.RowCount - 1) || dgvConsultarTest.Rows[row.Index + 1].Cells["orden_consultarTest"].Value.ToString() != ""))
                                {
                                    fila++;
                                    hoja.InsertRow(fila, 1);
                                    hoja.Cells["A" + fila].Value = "TOTAL: " + unidades;
                                    hoja.Cells["A" + fila + ":R" + fila].Merge = true;
                                    hoja.Cells["A" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                    hoja.Cells["A" + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells["R" + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;

                                    String range = "A" + fila.ToString() + ":R" + fila.ToString();
                                    System.Drawing.Color colFromHex = System.Drawing.ColorTranslator.FromHtml("#D5DBDB");
                                    hoja.Cells[range].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                    hoja.Cells[range].Style.Fill.BackgroundColor.SetColor(colFromHex);

                                    contObservaciones++;
                                }
                            }
                            catch (NullReferenceException) { }



                            cmmfAux = row.Cells["cmmf_consultarTest"].Value.ToString();

                            fila++;

                            contFilas++;
                        }

                        int unidadesDGV = 0;
                        foreach(DataGridViewRow row in dgvConsultarTest.Rows)
                        {
                            try
                            {
                                unidadesDGV += int.Parse(row.Cells["unidades_consultarTest"].Value.ToString());
                            }
                            catch (Exception) { }
                        }

                        if(unidadesTotales != unidadesDGV)
                        {
                            MessageBox.Show("Las unidades impresas con las de la tabla no coinciden, revisa si el pdf se ha generado correctamente.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }

                        //Pintamos la linea final del cuerpo
                        hoja.Cells["A" + (fila - 1) + ":R" + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                        rmasTratados++;

                        /*
                        if(rmasTratados <= arrayRMAs.Length)
                        {
                            int contLineasRma = 0;
                            contFilas += 9;

                            for (int j = 0; j < contObservaciones; j++)
                            {
                                hoja.InsertRow(fila, 1);
                                contLineasRma++;
                                hoja.Row(fila).Height = 7;
                                fila++;
                            }

                            for (int i = contFilas; i <= (27 - contObservaciones); i++)
                            {
                                hoja.InsertRow(fila, 1);
                                contLineasRma++;
                                contFilas++;
                                hoja.Row(fila).Height = 22;
                                fila++;
                            }

                            int tope = numHojas;

                            if(tope > 4)
                            {
                                tope = 4;
                            }

                            for(int k = 0; k < tope; k++)
                            {
                                hoja.InsertRow(fila, 1);
                                hoja.Row(fila).Height = 4;
                                fila++;
                            }

                            numHojas++;
                        }
                        */
                        Stream stream = File.Create(ruta_excel);
                        package.SaveAs(stream);
                        stream.Close();

                        error = convertirExcelAPdf(ruta_excel, ruta_pdf);
                    }
                    /*
                    Stream stream = File.Create(ruta_excel);
                    package.SaveAs(stream);
                    stream.Close();

                    Boolean error = convertirExcelAPdf(ruta_excel, ruta_pdf);
                    */
                    if (imprimir == 2)
                    {
                        //llamamos al métoaldo que convierte el excel a pdf y después borra el excel.
                        if (!error)
                        {
                            if (arrayRMAs.Length == 1)
                            {
                                //si devuelve false, mostramos un mensaje por pantalla.
                                MessageBox.Show("No se pudo generar el pdf del RMA: " + cmbRMA_consultarTest + ".\n" +
                                    "Por favor, contacte con FTP Computers.", "Error de generación de ficheros", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            }
                            else
                            {
                                MessageBox.Show("No se pudo generar el pdf de los RMA's seleccionados\n" +
                                    "Por favor, contacte con FTP Computers.", "Error de generación de ficheros", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            }
                        }
                        MessageBox.Show("PDF generado correctamente.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        Process process = new Process();
                        if (arrayRMAs.Length == 1)
                        {
                            process.StartInfo.FileName = Directory.GetCurrentDirectory() + "\\Resources\\RMAs\\" + cmbRMA_consultarTest.Text + ".pdf";
                        }
                        else
                        {
                            process.StartInfo.FileName = Directory.GetCurrentDirectory() + "\\Resources\\RMAs\\RMAs_agrupados";
                        }
                        process.Start();
                    }
                }

                return contFilas2;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al generar el pdf.\nPor favor, contacte con FTP Computers.\n\nError: " + ex.Message,
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return -1;
            }

        }

        //Método que recibe como parámetro la ruta de un excel generado y la ruta de un pdf a generar, convirtiendo el excel.
        //Primero convierte el excel a pdf y posteriormente borra los excels.
        //Devuelve un boolean true si la ejecución fue correcta y un boolean false si salió mal la ejecución.
        public Boolean convertirExcelAPdf(string ruta_excel, string ruta_pdf)
        {
            try
            {
                Microsoft.Office.Interop.Excel.Application excelApplication = new Microsoft.Office.Interop.Excel.Application();
                Workbook excelWorkBook = null;

                string paramExportFilePath = ruta_pdf;
                XlFixedFormatType paramExportFormat = XlFixedFormatType.xlTypePDF;
                XlFixedFormatQuality paramExportQuality = XlFixedFormatQuality.xlQualityStandard;
                bool paramOpenAfterPublish = false;
                bool paramIncludeDocProps = true;
                bool paramIgnorePrintAreas = true;
                object paramFromPage = Type.Missing;
                object paramToPage = Type.Missing;

                // Open the source workbook.
                excelWorkBook = excelApplication.Workbooks.Open(ruta_excel);

                // Save it in the target format.
                if (excelWorkBook != null)
                {
                    excelWorkBook.ExportAsFixedFormat(paramExportFormat,
                    paramExportFilePath, paramExportQuality,
                    paramIncludeDocProps, paramIgnorePrintAreas, paramFromPage,
                    paramToPage, paramOpenAfterPublish);
                }

                // Close the workbook object.
                if (excelWorkBook != null)
                {
                    excelWorkBook.Close(false);
                    excelWorkBook = null;
                }

                // Quit Excel and release the ApplicationClass object.
                if (excelApplication != null)
                {
                    excelApplication.Quit();
                    excelApplication = null;
                }

                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
                File.Delete(ruta_excel);

                return true;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error al generar el pdf para la impresión.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        //______________________________________________________________FACTURACIÓN____________________________________________________________________________

        private MySqlConnection mySqlConection = null, mySqlConection2 = null, mySqlConection3 = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand, mySqlCommand2, mySqlCommand3;
        private MySqlDataReader mySqlDataReader, mySqlDataReader2, mySqlDataReader3;

        private String query;

        public void genera_excelFacturacion(String fechaDesde, String fechaHasta, Panel pnlFacturarMes, EspecificacionFamilia especificacionFamilia, String campo)
        {
            pnlFacturarMes.Cursor = Cursors.WaitCursor;

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;
            System.Drawing.Color colFromHex;

            int PBT_totalE = 0, CH3_totalE = 0, CHNoAbono_totalE = 0, CHVarios_totalE = 0, PNT_totalE = 0, C_totalE = 0, PA_totalE = 0, AgoraManual_totalE = 0, IST_totalE = 0;
            int PBT_totalP = 0, CH3_totalP = 0, CHNoAbono_totalP = 0, CHVarios_totalP = 0, PNT_totalP = 0, C_totalP = 0, PA_totalP = 0, AgoraManual_totalP = 0, IST_totalP = 0;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_facturacion.xlsx";
            string ruta_excel = path + "\\Resources\\Facturacion\\facturacion_" + fechaDesde.Replace('/', '-') + "_" + fechaHasta.Replace('/', '-') + ".xlsx";
            File.Copy(ruta, ruta_excel, true);

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];
                hoja.Name = "Relación RMA's";

                query = "SELECT COUNT(*) AS total FROM cabeceras_rma " +
                    "WHERE cabeceras_rma." + campo + " >= '" + fechaDesde + "' AND cabeceras_rma." + campo + " <= '" + fechaHasta + "' ORDER BY cabeceras_rma." + campo;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                int filas = 0;
                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    filas = int.Parse(mySqlDataReader["total"].ToString());
                }
                mySqlDataReader.Close();

                Progreso progreso = new Progreso(filas, "Generando excel de facturación (Puede tardar unos segundos)");
                progreso.Show();
                ProgressBar pbEstado = progreso.progressBarEstado;

                int fila = 2, idTransporte = 0, numEntrada = 0;
                String campoFiltroSegundasEntradas = "", queryWhereNumEntrada = "", campoObservaciones = "", campoFechaEntrega = "";

                for (int i = 1; i <= 6; i++)
                {
                    switch (i)
                    {
                        case 1:
                        case 3:

                            if (i == 1)
                            {
                                idTransporte = 1;
                            }
                            else
                            {
                                idTransporte = 2;
                            }

                            query = "SELECT cabeceras_rma.rma, cabeceras_rma.moPed, cabeceras_rma.fechaEntrega, cabecera_camion.idTransporte, cabeceras_rma.fechaAbono, cabeceras_rma.observaciones, clientes.nombre " +
                               "FROM cabeceras_rma " +
                               "INNER JOIN linea_camion ON cabeceras_rma.rma = linea_camion.rma " +
                               "INNER JOIN cabecera_camion ON linea_camion.idCamion = cabecera_camion.idCamion " +
                               "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                               "WHERE cabeceras_rma." + campo + " >= '" + fechaDesde + "' AND cabeceras_rma." + campo + " <= '" + fechaHasta + "' " +
                               "AND clientes.nombre NOT LIKE '%AMAZON%' AND clientes.nombre NOT LIKE '%PC COMPONENTES%' AND clientes.nombre NOT LIKE '%PRIVEE%' " +
                               "AND cabeceras_rma.numAlbaran != 'F1' AND cabeceras_rma.numAlbaran != 'NO LLEGA' AND cabeceras_rma.numAlbaran != 'NO VIENE' AND cabeceras_rma.rma LIKE '182%' " +
                               "AND cabecera_camion.idTransporte = '" + idTransporte + "' " +
                               "ORDER BY cabeceras_rma." + campo;
                            break;

                        case 2:
                        case 4:

                            if (i == 2)
                            {
                                idTransporte = 1;
                            }
                            else
                            {
                                idTransporte = 2;
                            }

                            if (campo == "fechaEntrega")
                            {
                                campoFiltroSegundasEntradas = "fecha";
                            }
                            else
                            {
                                campoFiltroSegundasEntradas = campo;
                            }

                            query = "SELECT cabeceras_rma.rma, cabeceras_rma.moPed, entradas.fecha, cabecera_camion.idTransporte, entradas.fechaAbono, entradas.observacionesAbono, entradas.numEntrada, clientes.nombre " +
                                "FROM cabeceras_rma " +
                                "INNER JOIN linea_camion ON cabeceras_rma.rma = linea_camion.rma " +
                                "INNER JOIN cabecera_camion ON linea_camion.idCamion = cabecera_camion.idCamion " +
                                "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                                "INNER JOIN entradas ON cabeceras_rma.rma = entradas.rma " +
                                "WHERE entradas." + campoFiltroSegundasEntradas + " >= '" + fechaDesde + "' AND entradas." + campoFiltroSegundasEntradas + " <= '" + fechaHasta + "' " +
                                "AND entradas.rma LIKE '182%' AND cabecera_camion.idTransporte = '" + idTransporte + "' " +
                                "AND clientes.nombre NOT LIKE '%AMAZON%' AND clientes.nombre NOT LIKE '%PC COMPONENTES%' AND clientes.nombre NOT LIKE '%PRIVEE%'" +
                                "GROUP BY cabeceras_rma.rma, entradas.numEntrada " +
                                "ORDER BY entradas." + campoFiltroSegundasEntradas + " ASC";
                            break;

                        case 5:
                            query = "SELECT cabeceras_rma.rma, cabeceras_rma.moPed, cabeceras_rma.fechaEntrega, cabeceras_rma.fechaAbono, cabeceras_rma.observaciones, clientes.nombre " +
                               "FROM cabeceras_rma " +
                               "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                               "WHERE cabeceras_rma." + campo + " >= '" + fechaDesde + "' AND cabeceras_rma." + campo + " <= '" + fechaHasta + "' AND cabeceras_rma.rma LIKE '182%' AND (clientes.nombre LIKE '%AMAZON%' OR clientes.nombre LIKE '%PC COMPONENTES%' OR clientes.nombre LIKE '%PRIVEE%') " +
                               "ORDER BY cabeceras_rma." + campo;
                            break;

                        case 6:

                            if (campo == "fechaEntrega")
                            {
                                campoFiltroSegundasEntradas = "fecha";
                            }
                            else
                            {
                                campoFiltroSegundasEntradas = campo;
                            }

                            query = "SELECT cabeceras_rma.rma, cabeceras_rma.moPed, entradas.fecha, entradas.fechaAbono, entradas.observacionesAbono, entradas.numEntrada, clientes.nombre " +
                                "FROM cabeceras_rma " +
                                "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                                "INNER JOIN entradas ON cabeceras_rma.rma = entradas.rma " +
                                "WHERE entradas." + campoFiltroSegundasEntradas + " >= '" + fechaDesde + "' AND entradas." + campoFiltroSegundasEntradas + " <= '" + fechaHasta + "' AND entradas.rma LIKE '182%' AND (clientes.nombre LIKE '%AMAZON%' OR clientes.nombre LIKE '%PC COMPONENTES%' OR clientes.nombre LIKE '%PRIVEE%') " +
                                "GROUP BY cabeceras_rma.rma, entradas.numEntrada " +
                                "ORDER BY entradas." + campoFiltroSegundasEntradas + " ASC";
                            break;
                    }
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            String cuenta = "", rma = mySqlDataReader["rma"].ToString(), moPed = mySqlDataReader["moPed"].ToString();

                            if (i == 2 || i == 4 || i == 6)
                            {
                                numEntrada = int.Parse(mySqlDataReader["numEntrada"].ToString());
                                queryWhereNumEntrada = " AND linea_test_productos.numEntrada = '" + numEntrada + "'";
                                campoObservaciones = "observacionesAbono";
                                campoFechaEntrega = "fecha";
                            }
                            else
                            {
                                numEntrada = 1;
                                queryWhereNumEntrada = " AND (linea_test_productos.numEntrada = '1' OR linea_test_productos.numEntrada = '0')";
                                campoObservaciones = "observaciones";
                                campoFechaEntrega = "fechaEntrega";
                            }

                            if (mySqlDataReader[campoObservaciones].ToString().Contains("CAMPAÑA"))
                            {
                                goto finWhile;
                            }

                            if (i <= 2)
                            {
                                cuenta = "ESPAÑA";
                            }
                            else if (i <= 4)
                            {
                                cuenta = "PORTUGAL";
                            }

                            String observaciones = "";

                            switch (mySqlDataReader["nombre"].ToString())
                            {
                                case String mm when mm.ToUpper().Contains("MEDIA MARKT"):
                                    if (moPed == "82H")
                                    {
                                        observaciones = "MM-DOA";
                                    }
                                    break;

                                case String ammazon when ammazon.ToUpper().Contains("AMAZON"):
                                    observaciones = "AMAZON";
                                    break;

                                case String eci when eci.ToUpper().Contains("ECI"):
                                    observaciones = "ECI";
                                    break;

                                case String eci when eci.ToUpper().Contains("PC COMP"):
                                    observaciones = "PCCOMPONENTES";
                                    break;
                                case String veepee when veepee.ToUpper().Contains("PRIVEE"):
                                    observaciones = "VEEPEE";
                                    break;
                            }

                            hoja.InsertRow(fila, 1);

                            hoja.Cells["A" + fila].Value = cuenta;
                            hoja.Cells["B" + fila].Value = mySqlDataReader[campoFechaEntrega].ToString().Substring(0, 10);
                            hoja.Cells["C" + fila].Value = rma;
                            hoja.Cells["D" + fila].Value = observaciones;
                            hoja.Cells["Q" + fila].Value = numEntrada;

                            try
                            {
                                hoja.Cells["O" + fila].Value = mySqlDataReader["fechaAbono"].ToString().Substring(0, 10);
                            }
                            catch (Exception) { }

                            query = "SELECT referenciaProductoTest, codigoIris, conclusion, conclusionFinal, COUNT(*) as Unidades, lineas_rma.noAbono " +
                                "FROM linea_test_productos " +
                                "INNER JOIN lineas_rma ON linea_test_productos.idTest_linea = lineas_rma.idLineas_rma " +
                                "WHERE linea_test_productos.rma = '" + rma + "'  AND linea_test_productos.idPallet != '1'" + queryWhereNumEntrada + " " +
                                "GROUP BY conclusion, referenciaProductoTest, fechaTest " +
                                "ORDER BY diaTest ASC";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                int PBT = 0, CH3 = 0, CHNoAbono = 0, CHVarios = 0, PNT = 0, C = 0, PA = 0, AgoraManual = 0, IST = 0, unidades = 0;

                                while (mySqlDataReader2.Read())
                                {
                                    unidades = int.Parse(mySqlDataReader2["Unidades"].ToString());

                                    if ((moPed == "82J" || moPed == "82K" || moPed == "840" || moPed == "82I") && (mySqlDataReader2["codigoIris"].ToString().ToUpper() != "NO" && mySqlDataReader2["codigoIris"].ToString() != ""))
                                    {
                                        AgoraManual += unidades;
                                        if (cuenta == "PORTUGAL")
                                        {
                                            AgoraManual_totalP += unidades;
                                        }
                                        else
                                        {
                                            AgoraManual_totalE += unidades;
                                        }
                                    }
                                    else if (mySqlDataReader2["referenciaProductoTest"].ToString().StartsWith("HF") && (mySqlDataReader2["codigoIris"].ToString().ToUpper() == "NO" || mySqlDataReader2["codigoIris"].ToString().ToUpper() == "")
                                        && mySqlDataReader2["conclusion"].ToString() != "CH" && mySqlDataReader2["conclusion"].ToString() != "CH3" && mySqlDataReader2["conclusion"].ToString() != "PA")
                                    {
                                        PNT += unidades;
                                        if (cuenta == "PORTUGAL")
                                        {
                                            PNT_totalP += unidades;
                                        }
                                        else
                                        {
                                            PNT_totalE += unidades;
                                        }
                                    }
                                    else if (mySqlDataReader2["conclusionFinal"].ToString() == "4")
                                    {
                                        PBT += unidades;
                                        if (cuenta == "PORTUGAL")
                                        {
                                            PBT_totalP += unidades;
                                        }
                                        else
                                        {
                                            PBT_totalE += unidades;
                                        }
                                    }
                                    else if (mySqlDataReader2["noAbono"].ToString() != "")
                                    {
                                        CHNoAbono += unidades;
                                        if (cuenta == "PORTUGAL")
                                        {
                                            CHNoAbono_totalP += unidades;
                                        }
                                        else
                                        {
                                            CHNoAbono_totalE += unidades;
                                        }
                                    }
                                    else
                                    {
                                        switch (mySqlDataReader2["conclusion"].ToString())
                                        {
                                            case "4":
                                            case "PBT":
                                            case "B":
                                                PBT += unidades;
                                                if (cuenta == "PORTUGAL")
                                                {
                                                    PBT_totalP += unidades;
                                                }
                                                else
                                                {
                                                    PBT_totalE += unidades;
                                                }
                                                break;

                                            case "CH3":
                                            case "CH":
                                                if (mySqlDataReader2["codigoIris"].ToString().ToUpper() == "NO" || mySqlDataReader2["codigoIris"].ToString() == "")
                                                {
                                                    CHVarios += unidades;
                                                    if (cuenta == "PORTUGAL")
                                                    {
                                                        CHVarios_totalP += unidades;
                                                    }
                                                    else
                                                    {
                                                        CHVarios_totalE += unidades;
                                                    }
                                                }
                                                else
                                                {
                                                    CH3 += unidades;
                                                    if (cuenta == "PORTUGAL")
                                                    {
                                                        CH3_totalP += unidades;
                                                    }
                                                    else
                                                    {
                                                        CH3_totalE += unidades;
                                                    }
                                                }
                                                break;

                                            case "ST":
                                            case "PNT":
                                                PNT += unidades;
                                                if (cuenta == "PORTUGAL")
                                                {
                                                    PNT_totalP += unidades;
                                                }
                                                else
                                                {
                                                    PNT_totalE += unidades;
                                                }
                                                break;

                                            case "R4":
                                            case "R3":
                                            case "C":
                                                C += unidades;
                                                if (cuenta == "PORTUGAL")
                                                {
                                                    C_totalP += unidades;
                                                }
                                                else
                                                {
                                                    C_totalE += unidades;
                                                }
                                                break;

                                            case "PA":
                                                PA += unidades;
                                                if (cuenta == "PORTUGAL")
                                                {
                                                    PA_totalP += unidades;
                                                }
                                                else
                                                {
                                                    PA_totalE += unidades;
                                                }
                                                break;
                                            case "IST":
                                                IST += unidades;
                                                if (cuenta == "PORTUGAL")
                                                {
                                                    IST_totalP += unidades;
                                                }
                                                else
                                                {
                                                    IST_totalE += unidades;
                                                }
                                                break;

                                            case "PPA":
                                                if (moPed == "82J")
                                                {
                                                    PNT += unidades;
                                                    if (cuenta == "PORTUGAL")
                                                    {
                                                        PNT_totalP += unidades;
                                                    }
                                                    else
                                                    {
                                                        PNT_totalE += unidades;
                                                    }
                                                }
                                                break;
                                        }
                                    }
                                }

                                if (PA != 0)
                                {
                                    hoja.Cells["F" + fila].Value = PA;
                                }

                                if (PNT != 0)
                                {
                                    hoja.Cells["G" + fila].Value = PNT;
                                }

                                if (IST != 0)
                                {
                                    hoja.Cells["K" + fila].Value = IST;
                                }

                                //PPA con motivo de pedido 82J se factura en PN Conserto.
                                if (AgoraManual != 0)
                                {
                                    hoja.Cells["L" + fila].Value = AgoraManual;
                                }

                                if (CH3 != 0)
                                {
                                    hoja.Cells["J" + fila].Value = CH3;
                                }

                                if (C != 0)
                                {
                                    hoja.Cells["I" + fila].Value = C;
                                }

                                if (PBT != 0)
                                {
                                    hoja.Cells["H" + fila].Value = PBT;
                                }

                                //Si es un artículo con referencia HF y no tiene código iris se abona como CH varios.
                                if (CHVarios != 0)
                                {
                                    hoja.Cells["M" + fila].Value = CHVarios;
                                }

                                //Artículos con destino a chatarra pero con observaciones Z5, no se abona.
                                if (CHNoAbono != 0)
                                {
                                    hoja.Cells["N" + fila].Value = CHNoAbono;
                                }
                            }

                            colFromHex = System.Drawing.ColorTranslator.FromHtml("#33CCCC");
                            hoja.Cells["M" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                            hoja.Cells["M" + fila].Style.Fill.BackgroundColor.SetColor(colFromHex);

                            colFromHex = System.Drawing.ColorTranslator.FromHtml("#FFFFCC");
                            hoja.Cells["N" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                            hoja.Cells["N" + fila].Style.Fill.BackgroundColor.SetColor(colFromHex);

                            hoja.Columns[4].AutoFit();

                            mySqlDataReader2.Close();

                            foreach (String letra_columna in letras_columnasFacturacion)
                            {
                                hoja.Row(fila).Height = 22;
                                hoja.Row(fila).Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                                hoja.Cells[letra_columna + fila].Style.Font.Size = 12;
                                hoja.Cells[letra_columna + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                                hoja.Cells[letra_columna + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra_columna + fila].Style.Border.Top.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra_columna + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra_columna + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                            }

                            fila++;

                        finWhile:
                            pbEstado.Increment(1);
                        }
                    }
                    mySqlDataReader.Close();
                }

                //Pintamos la linea final del cuerpo
                hoja.Cells["A" + (fila - 1) + ":Q" + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;

                int totalRoturas = 0;
                int totalDtc = 0;
                int totalParcel = 0;
                int totalMarketPlace = 0;

                colFromHex = ColorTranslator.FromHtml("#ffc000");
                Color colorNaranja = Color.FromArgb(255, 192, 0);
                hoja.Cells["A" + (fila + 2)].Style.Fill.PatternType = ExcelFillStyle.Solid;
                hoja.Cells["A" + (fila + 2)].Style.Fill.BackgroundColor.SetColor(colFromHex);
                hoja.Cells["A" + (fila + 3)].Style.Fill.PatternType = ExcelFillStyle.Solid;
                hoja.Cells["A" + (fila + 3)].Style.Fill.BackgroundColor.SetColor(colFromHex);

                query = "SELECT COUNT(*) AS totalRoturas FROM lineas_roturas WHERE diaTest >= '" + fechaDesde + "' AND diaTest <= '" + fechaHasta + "' AND rma NOT LIKE '%DTC%'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    if (mySqlDataReader["totalRoturas"].ToString() != "0")
                    {
                        totalRoturas = int.Parse(mySqlDataReader["totalRoturas"].ToString());
                        hoja.Cells["E" + (fila + 1)].Value = mySqlDataReader["totalRoturas"].ToString();
                        hoja.Cells["E" + (fila + 1)].Style.Fill.PatternType = ExcelFillStyle.Solid;
                        hoja.Cells["E" + (fila + 1)].Style.Fill.BackgroundColor.SetColor(colorNaranja);
                    }
                    else
                    {
                        hoja.Cells["E" + (fila + 1)].Value = 0;
                        totalRoturas = 0;
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT COUNT(*) AS totalRoturas FROM lineas_roturas WHERE diaTest >= '" + fechaDesde + "' AND diaTest <= '" + fechaHasta + "' AND rma LIKE '%DTC%'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    if (mySqlDataReader["totalRoturas"].ToString() != "0")
                    {
                        totalDtc = int.Parse(mySqlDataReader["totalRoturas"].ToString());
                        hoja.Cells["E" + (fila + 1)].Value = mySqlDataReader["totalRoturas"].ToString();
                        hoja.Cells["E" + (fila + 1)].Style.Fill.PatternType = ExcelFillStyle.Solid;
                        hoja.Cells["E" + (fila + 1)].Style.Fill.BackgroundColor.SetColor(colorNaranja);
                    }
                    else
                    {
                        hoja.Cells["E" + (fila + 1)].Value = 0;
                        totalDtc = 0;
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT SUM(unidadesPunteadas) AS totalAcer FROM lineas_acer WHERE diaTest >= '" + fechaDesde + "' AND diaTest <= '" + fechaHasta + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    if (mySqlDataReader["totalAcer"].ToString() != "0")
                    {
                        hoja.Cells["E" + (fila + 2)].Value = mySqlDataReader["totalAcer"].ToString();
                        hoja.Cells["E" + (fila + 2)].Style.Fill.PatternType = ExcelFillStyle.Solid;
                        hoja.Cells["E" + (fila + 2)].Style.Fill.BackgroundColor.SetColor(colorNaranja);
                    }
                    else
                    {
                        hoja.Cells["E" + (fila + 2)].Value = 0;
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT COUNT(*) AS totalMarketPlace FROM linea_test_productos WHERE (rma LIKE 'MKPAM%' OR rma LIKE '%HOJMS%') AND (diaTest >= '" + fechaDesde + "' AND diaTest <= '" + fechaHasta + "') AND idPallet != 1";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    if (mySqlDataReader["totalMarketPlace"].ToString() != "0")
                    {
                        totalMarketPlace = int.Parse(mySqlDataReader["totalMarketPlace"].ToString());
                        hoja.Cells["E" + (fila + 3)].Value = mySqlDataReader["totalMarketPlace"].ToString();
                        hoja.Cells["E" + (fila + 3)].Style.Fill.PatternType = ExcelFillStyle.Solid;
                        hoja.Cells["E" + (fila + 3)].Style.Fill.BackgroundColor.SetColor(colorNaranja);
                    }
                    else
                    {
                        hoja.Cells["E" + (fila + 3)].Value = 0;
                        totalMarketPlace = 0;
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT COUNT(*) AS totalParcel FROM mercancia_parcel WHERE (fechaRevision >= '" + fechaDesde + "' AND fechaRevision <= '" + fechaHasta + "')";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    if (mySqlDataReader["totalParcel"].ToString() != "0")
                    {
                        totalParcel = int.Parse(mySqlDataReader["totalParcel"].ToString());
                        hoja.Cells["E" + (fila + 4)].Value = mySqlDataReader["totalParcel"].ToString();
                        hoja.Cells["E" + (fila + 4)].Style.Fill.PatternType = ExcelFillStyle.Solid;
                        hoja.Cells["E" + (fila + 4)].Style.Fill.BackgroundColor.SetColor(colorNaranja);
                    }
                    else
                    {
                        hoja.Cells["E" + (fila + 4)].Value = 0;
                        totalParcel = 0;
                    }
                }
                mySqlDataReader.Close();

                ExcelWorksheet hoja2 = package.Workbook.Worksheets[1];
                hoja2.Name = "Datos facturación";

                hoja2.Cells["K2"].Value = totalParcel;
                hoja2.Cells["K5"].Value = totalRoturas;
                hoja2.Cells["K6"].Value = totalMarketPlace;
                hoja2.Cells["K7"].Value = 0;
                hoja2.Cells["K8"].Value = totalDtc;
                hoja2.Cells["K9"].Value = 0;

                //Totales por destino España
                hoja2.Cells["B3"].Value = PA_totalE;
                hoja2.Cells["C3"].Value = PNT_totalE;
                hoja2.Cells["H3"].Value = AgoraManual_totalE;
                hoja2.Cells["F3"].Value = CH3_totalE;
                hoja2.Cells["G3"].Value = IST_totalE;
                hoja2.Cells["E3"].Value = C_totalE;
                hoja2.Cells["D3"].Value = PBT_totalE;
                hoja2.Cells["I3"].Value = CHVarios_totalE;
                hoja2.Cells["J3"].Value = CHNoAbono_totalE;

                //Totales por destino Portugal
                hoja2.Cells["B4"].Value = PA_totalP;
                hoja2.Cells["C4"].Value = PNT_totalP;
                hoja2.Cells["H4"].Value = AgoraManual_totalP;
                hoja2.Cells["F4"].Value = CH3_totalP;
                hoja2.Cells["G4"].Value = IST_totalP;
                hoja2.Cells["E4"].Value = C_totalP;
                hoja2.Cells["D4"].Value = PBT_totalP;
                hoja2.Cells["I4"].Value = CHVarios_totalP;
                hoja2.Cells["J4"].Value = CHNoAbono_totalP;

                //Totales por destino
                hoja2.Cells["B10"].Value = PA_totalE + PA_totalP;
                hoja2.Cells["C10"].Value = PNT_totalE + PNT_totalP;
                hoja2.Cells["H10"].Value = AgoraManual_totalE + AgoraManual_totalP;
                hoja2.Cells["F10"].Value = CH3_totalE + CH3_totalP;
                hoja2.Cells["G10"].Value = IST_totalE + IST_totalP;
                hoja2.Cells["E10"].Value = C_totalE + C_totalP;
                hoja2.Cells["D10"].Value = PBT_totalE + PBT_totalP;
                hoja2.Cells["I10"].Value = CHVarios_totalE + CHVarios_totalP;
                hoja2.Cells["J10"].Value = CHNoAbono_totalE + CHVarios_totalP;

                //___________________Información dos tablas inferiores_____________________

                //___________________Tabla izquierda españa________________________________
                int totalConserto = CH3_totalE + C_totalE + PBT_totalE;

                hoja2.Cells["B17"].Value = totalConserto;
                hoja2.Cells["C17"].Value = totalConserto;
                hoja2.Cells["D17"].Value = totalConserto;
                hoja2.Cells["E17"].Value = totalConserto;

                hoja2.Cells["B18"].Value = PNT_totalE;
                hoja2.Cells["C18"].Value = PNT_totalE;
                hoja2.Cells["F18"].Value = PNT_totalE;

                hoja2.Cells["B19"].Value = PA_totalE;
                hoja2.Cells["C19"].Value = PA_totalE;
                hoja2.Cells["F19"].Value = PA_totalE;

                hoja2.Cells["B20"].Value = IST_totalE;
                hoja2.Cells["C20"].Value = IST_totalE;
                hoja2.Cells["D20"].Value = IST_totalE;
                hoja2.Cells["E20"].Value = IST_totalE;

                hoja2.Cells["B21"].Value = AgoraManual_totalE;
                hoja2.Cells["C21"].Value = AgoraManual_totalE;
                hoja2.Cells["D21"].Value = AgoraManual_totalE;

                hoja2.Cells["B22"].Value = CHVarios_totalE;
                hoja2.Cells["C22"].Value = CHVarios_totalE;
                hoja2.Cells["D22"].Value = CHVarios_totalE;

                hoja2.Cells["B23"].Value = CHNoAbono_totalE;
                hoja2.Cells["C23"].Value = CHNoAbono_totalE;
                hoja2.Cells["D23"].Value = CHNoAbono_totalE;

                hoja2.Cells["B24"].Value = totalRoturas;
                hoja2.Cells["C24"].Value = totalRoturas;
                hoja2.Cells["D24"].Value = totalRoturas;

                hoja2.Cells["B25"].Value = totalDtc;
                hoja2.Cells["C25"].Value = totalDtc;
                hoja2.Cells["D25"].Value = totalDtc;

                hoja2.Cells["B28"].Value = totalMarketPlace;
                hoja2.Cells["C28"].Value = totalMarketPlace;
                hoja2.Cells["D28"].Value = totalMarketPlace;

                hoja2.Cells["B29"].Value = totalParcel;
                hoja2.Cells["C29"].Value = totalParcel;
                hoja2.Cells["D29"].Value = totalParcel;

                hoja2.Cells["B30"].Value = PA_totalE + PNT_totalE + IST_totalE + AgoraManual_totalE + CHVarios_totalE + CHNoAbono_totalE + totalConserto + totalRoturas + totalDtc + totalParcel + totalMarketPlace;
                hoja2.Cells["C30"].Value = PA_totalE + PNT_totalE + IST_totalE + AgoraManual_totalE + CHVarios_totalE + CHNoAbono_totalE + totalConserto + totalRoturas + totalDtc + totalParcel + totalMarketPlace;
                hoja2.Cells["D30"].Value = totalConserto + IST_totalE + AgoraManual_totalE + CHVarios_totalE + CHNoAbono_totalE + totalRoturas + totalDtc + totalParcel + totalMarketPlace;
                hoja2.Cells["E30"].Value = totalConserto + IST_totalE;
                hoja2.Cells["F30"].Value = PA_totalE + PNT_totalE;

                //___________________Tabla derecha portugal________________________________
                totalConserto = CH3_totalP + C_totalP + PBT_totalP;

                hoja2.Cells["I17"].Value = totalConserto;
                hoja2.Cells["J17"].Value = totalConserto;
                hoja2.Cells["K17"].Value = totalConserto;
                hoja2.Cells["L17"].Value = totalConserto;

                hoja2.Cells["I18"].Value = PNT_totalP;
                hoja2.Cells["J18"].Value = PNT_totalP;
                hoja2.Cells["M18"].Value = PNT_totalP;

                hoja2.Cells["I19"].Value = PA_totalP;
                hoja2.Cells["J19"].Value = PA_totalP;
                hoja2.Cells["M19"].Value = PA_totalP;

                hoja2.Cells["I20"].Value = IST_totalP;
                hoja2.Cells["J20"].Value = IST_totalP;
                hoja2.Cells["K20"].Value = IST_totalP;
                hoja2.Cells["L20"].Value = IST_totalP;

                hoja2.Cells["I21"].Value = AgoraManual_totalP;
                hoja2.Cells["J21"].Value = AgoraManual_totalP;
                hoja2.Cells["K21"].Value = AgoraManual_totalP;

                hoja2.Cells["I22"].Value = CHVarios_totalP;
                hoja2.Cells["J22"].Value = CHVarios_totalP;
                hoja2.Cells["K22"].Value = CHVarios_totalP;

                hoja2.Cells["I23"].Value = CHNoAbono_totalP;
                hoja2.Cells["J23"].Value = CHNoAbono_totalP;
                hoja2.Cells["K23"].Value = CHNoAbono_totalP;

                hoja2.Cells["I24"].Value = PA_totalP + PNT_totalP + totalConserto + AgoraManual_totalP + IST_totalP + CHVarios_totalP + CHNoAbono_totalP;
                hoja2.Cells["J24"].Value = PA_totalP + PNT_totalP + totalConserto + AgoraManual_totalP + IST_totalP + CHVarios_totalP + CHNoAbono_totalP;
                hoja2.Cells["K24"].Value = totalConserto + CHVarios_totalP + CHNoAbono_totalP + AgoraManual_totalP + IST_totalP;
                hoja2.Cells["L24"].Value = totalConserto + IST_totalP;
                hoja2.Cells["M24"].Value = PA_totalP + PNT_totalP;

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                pnlFacturarMes.Cursor = Cursors.Default;

                MessageBox.Show("Excel de facturación creado correctamente.",
                "GESTOR MONAL 2021", MessageBoxButtons.OK, MessageBoxIcon.Information);

                progreso.Close();
                especificacionFamilia.Close();

                Process process = new Process();
                process.StartInfo.FileName = Directory.GetCurrentDirectory() + "\\Resources\\Facturacion\\facturacion_" + fechaDesde.Replace('/', '-') + "_" + fechaHasta.Replace('/', '-') + ".xlsx";
                process.Start();

                /*
                pnlFacturarMes.Cursor = Cursors.Default;
                MessageBox.Show("No se ha encontrado ningún registro que esté dentro del rango de fechas introducido.",
                "GESTOR MONAL 2021", MessageBoxButtons.OK, MessageBoxIcon.Error);
                */
            }
        }

        public void genera_excelInfoPallet(DataGridView dgv_consultarPallet, int tipo)
        {
            //Tipo = 1: AGRUPADO
            //Tipo = 2: DESAGRUPADO

            int error = 0;

            /*
            if(dgv_consultarPallet.SelectedRows.Count > 1)
            {
                error = 1; goto finGeneraExcel;
            }
            */

            if(dgv_consultarPallet.SelectedRows.Count == 0)
            {
                error = 2; goto finGeneraExcel;
            }

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String nombrePallet = "", idPallet = "", idArticulo = "";
            Boolean stNoFisicio = false;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_infoPallet.xlsx";
            string ruta_excel = path + "\\Resources\\Informacion_pallets\\packinList_" + DateTime.Now.ToString("dd-MM-y-H-m-ss") + ".xlsx";
            File.Copy(ruta, ruta_excel, true);

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];

                /*
                String groupByQuery = "GROUP BY linea_test_productos.idTest_linea ";

                if(tipo == 1)
                {
                    groupByQuery = "GROUP BY linea_test_productos.CMMF, linea_test_productos.rma ";
                }
                */

                foreach(DataGridViewRow row in dgv_consultarPallet.SelectedRows)
                {
                    nombrePallet = row.Cells["nombre_consultarPallet"].Value.ToString();
                    idPallet = row.Cells["id_consultarPallet"].Value.ToString();

                    String cmmf = "", referencia = "", descripcion = "", unidades = "", rma = "";
                    int fila = 2;
                    System.Drawing.Color colorCelda = System.Drawing.Color.FromArgb(255, 255, 0);

                    if (tipo == 2)
                    {
                        query = "SELECT idArticulo, numOrden " +
                        "FROM relacion_num_orden " +
                        "WHERE idPallet = '" + idPallet + "' " +
                        "ORDER BY numOrden ASC";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            while (mySqlDataReader.Read())
                            {
                                idArticulo = mySqlDataReader["idArticulo"].ToString();
                                unidades = "1";

                                query = "SELECT linea_test_productos.CMMF, linea_test_productos.referenciaProductoTest, lineas_rma.descripcion, linea_test_productos.rma, linea_test_productos.idPalletPNT " +
                                    "FROM linea_test_productos " +
                                    "INNER JOIN lineas_rma ON linea_test_productos.idTest_linea = lineas_rma.idLineas_rma " +
                                    "WHERE linea_test_productos.idTest_linea = '" + idArticulo + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();

                                    if (nombrePallet.StartsWith("ST") && idPallet == mySqlDataReader2["idPalletPNT"].ToString())
                                    {
                                        stNoFisicio = true;
                                        mySqlDataReader2.Close();
                                        goto finBlucle;
                                    }

                                    cmmf = mySqlDataReader2["CMMF"].ToString();
                                    referencia = mySqlDataReader2["referenciaProductoTest"].ToString();
                                    descripcion = mySqlDataReader2["descripcion"].ToString();
                                    rma = mySqlDataReader2["rma"].ToString();

                                    mySqlDataReader2.Close();
                                }
                                else
                                {
                                    mySqlDataReader2.Close();

                                    query = "SELECT cmmf, referencia, rma " +
                                        "FROM mercancia_parcel " +
                                        "WHERE idProducto = '" + idArticulo + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                    if (mySqlDataReader2.HasRows)
                                    {
                                        mySqlDataReader2.Read();

                                        cmmf = mySqlDataReader2["cmmf"].ToString();
                                        referencia = mySqlDataReader2["referencia"].ToString();
                                        descripcion = "";
                                        rma = mySqlDataReader2["rma"].ToString();

                                        mySqlDataReader2.Close();
                                    }
                                    else
                                    {
                                        mySqlDataReader2.Close();

                                        query = "SELECT cmmf, referencia, descripcion, rma " +
                                            "FROM lineas_roturas " +
                                            "WHERE idLineasRoturas = '" + idArticulo + "'";
                                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                        if (mySqlDataReader2.HasRows)
                                        {
                                            mySqlDataReader2.Read();

                                            cmmf = mySqlDataReader2["cmmf"].ToString();
                                            referencia = mySqlDataReader2["referencia"].ToString();
                                            descripcion = mySqlDataReader2["descripcion"].ToString();
                                            rma = mySqlDataReader2["rma"].ToString();

                                            mySqlDataReader2.Close();
                                        }
                                        else
                                        {
                                            mySqlDataReader2.Close();

                                            query = "SELECT referencia, productModel, rma " +
                                                "FROM lineas_acer " +
                                                "WHERE idLineasAcer = '" + idArticulo + "'";
                                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                            if (mySqlDataReader2.HasRows)
                                            {
                                                mySqlDataReader2.Read();

                                                cmmf = "";
                                                referencia = mySqlDataReader2["referencia"].ToString();
                                                descripcion = mySqlDataReader2["productModel"].ToString();
                                                rma = mySqlDataReader2["rma"].ToString();

                                                mySqlDataReader2.Close();
                                            }
                                            else
                                            {
                                                mySqlDataReader2.Close();

                                                query = "SELECT mercancia, rma " +
                                                    "FROM mercancia_no_seb " +
                                                    "WHERE idMercancia = '" + idArticulo + "'";
                                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                                if (mySqlDataReader2.HasRows)
                                                {
                                                    mySqlDataReader2.Read();

                                                    cmmf = "";
                                                    referencia = "";
                                                    descripcion = mySqlDataReader2["mercancia"].ToString();
                                                    rma = mySqlDataReader2["rma"].ToString();

                                                    mySqlDataReader2.Close();
                                                }
                                                else
                                                {
                                                    mySqlDataReader2.Close();
                                                }
                                            }
                                        }
                                    }
                                }

                                hoja.InsertRow(fila, 1);

                                hoja.Cells["A" + fila].Value = mySqlDataReader["numOrden"].ToString();
                                hoja.Cells["B" + fila].Value = idArticulo;
                                hoja.Cells["C" + fila].Value = cmmf;
                                hoja.Cells["D" + fila].Value = referencia;
                                hoja.Cells["E" + fila].Value = descripcion;
                                hoja.Cells["F" + fila].Value = unidades;
                                hoja.Cells["G" + fila].Value = nombrePallet;
                                hoja.Cells["H" + fila].Value = rma;

                                hoja.Cells["F" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                hoja.Cells["F" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                hoja.Cells["F" + fila].Style.Fill.BackgroundColor.SetColor(colorCelda);

                                fila++;

                            finBlucle:
                                fila++;
                                fila--;
                            }
                        }
                        mySqlDataReader.Close();
                    }
                    else if (tipo == 1)
                    {

                        for (int i = 1; i <= 5; i++)
                        {
                            switch (i)
                            {
                                case 1:
                                    query = "SELECT linea_test_productos.CMMF AS cmmf, linea_test_productos.referenciaProductoTest AS referencia, lineas_rma.descripcion, COUNT(*) AS unidades, linea_test_productos.rma " +
                                        "FROM linea_test_productos " +
                                        "INNER JOIN lineas_rma ON linea_test_productos.idTest_linea = lineas_rma.idLineas_rma " +
                                        "WHERE linea_test_productos.idPallet = '" + idPallet + "' " +
                                        "GROUP BY linea_test_productos.CMMF, linea_test_productos.rma";
                                    break;
                                case 2:
                                    query = "SELECT cmmf, referencia, rma, COUNT(*) AS unidades " +
                                        "FROM mercancia_parcel " +
                                        "WHERE idPallet = '" + idPallet + "' " +
                                        "GROUP BY cmmf, rma";
                                    break;
                                case 3:
                                    query = "SELECT cmmf, referencia, descripcion, rma, COUNT(*) AS unidades " +
                                            "FROM lineas_roturas " +
                                        "WHERE palletDestino = '" + idPallet + "' " +
                                        "GROUP BY cmmf, rma";
                                    break;
                                case 4:
                                    query = "SELECT referencia, productModel AS descripcion, rma, COUNT(*) AS unidades " +
                                        "FROM lineas_acer " +
                                        "WHERE palletDestino = '" + idPallet + "' " +
                                        "GROUP BY referencia, rma";
                                    break;
                                case 5:
                                    query = "SELECT mercancia AS descripcion, rma, COUNT(*) AS unidades " +
                                        "FROM mercancia_no_seb " +
                                        "WHERE idPalletCh = '" + idPallet + "'";
                                    break;
                            }

                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                while (mySqlDataReader2.Read())
                                {
                                    cmmf = ""; referencia = ""; descripcion = "";


                                    if (i < 4)
                                    {
                                        cmmf = mySqlDataReader2["cmmf"].ToString();
                                    }

                                    if (i != 5)
                                    {
                                        referencia = mySqlDataReader2["referencia"].ToString();
                                    }

                                    if (i != 2)
                                    {
                                        descripcion = mySqlDataReader2["descripcion"].ToString();
                                    }

                                    unidades = mySqlDataReader2["unidades"].ToString();
                                    rma = mySqlDataReader2["rma"].ToString();

                                    if (rma != "")
                                    {
                                        hoja.InsertRow(fila, 1);

                                        hoja.Cells["C" + fila].Value = cmmf;
                                        hoja.Cells["D" + fila].Value = referencia;
                                        hoja.Cells["E" + fila].Value = descripcion;
                                        hoja.Cells["F" + fila].Value = unidades;
                                        hoja.Cells["G" + fila].Value = nombrePallet;
                                        hoja.Cells["H" + fila].Value = rma;

                                        hoja.Cells["F" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                        hoja.Cells["F" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                        hoja.Cells["F" + fila].Style.Fill.BackgroundColor.SetColor(colorCelda);

                                        fila++;
                                    }
                                }
                            }
                            mySqlDataReader2.Close();
                        }
                    }
                }
                /*
                query = "SELECT linea_test_productos.idTest_linea, linea_test_productos.CMMF, linea_test_productos.referenciaProductoTest, linea_test_productos.numOrden, lineas_rma.descripcion, COUNT(*) AS unidades, linea_test_productos.rma " +
                    "FROM linea_test_productos " +
                    "INNER JOIN lineas_rma ON linea_test_productos.idTest_linea = lineas_rma.idLineas_rma " +
                    "WHERE linea_test_productos.idPallet = " + idPallet + " " +
                    groupByQuery  +
                    "ORDER BY linea_test_productos.numOrden";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int fila = 2;
                    System.Drawing.Color colorCelda = System.Drawing.Color.FromArgb(255, 255, 0);

                    while (mySqlDataReader.Read())
                    {
                        hoja.InsertRow(fila, 1);

                        if(tipo == 2)
                        {
                            hoja.Cells["A" + fila].Value = mySqlDataReader["numOrden"].ToString();
                            hoja.Cells["B" + fila].Value = mySqlDataReader["idTest_linea"].ToString();
                        }
                        
                        hoja.Cells["C" + fila].Value = mySqlDataReader["CMMF"].ToString();
                        hoja.Cells["D" + fila].Value = mySqlDataReader["referenciaProductoTest"].ToString();
                        hoja.Cells["E" + fila].Value = mySqlDataReader["referenciaProductoTest"].ToString() + " " + mySqlDataReader["descripcion"].ToString();
                        hoja.Cells["F" + fila].Value = mySqlDataReader["unidades"].ToString();
                        hoja.Cells["G" + fila].Value = nombrePallet;
                        hoja.Cells["H" + fila].Value = mySqlDataReader["rma"].ToString();

                        hoja.Cells["F" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                        hoja.Cells["F" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                        hoja.Cells["F" + fila].Style.Fill.BackgroundColor.SetColor(colorCelda);

                        fila++;
                    }
                }
                mySqlDataReader.Close();
                */

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                if (stNoFisicio)
                {
                    MessageBox.Show("Se han encontrado aparatos que ya no se encuentras físicamente dentro del ST, por lo que dichos aparatos se han retirado para poder pasarle a DHL " +
                        "el informe con los artículos físicos correctos.\n\nSi veis unidades distintas entre la vista de las líneas del pallet y el Excel generado ES NORMAL, se han QUITADO UNIDADES.",
                        "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }

                MessageBox.Show("Excel con la información del pallet creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

            finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Has seleccionado más de una línea.\n\nActualmente solo puedes imprimir la información de los pallets individualmente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("No se ha seleccionado ninguna línea.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
        }

        public void genera_excelPackingListCamion(DataGridView dgv_consultarPallet, String camion, int idCamion)
        {
            //Tipo = 2: DESAGRUPADO

            int error = 0;

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }
            if (mySqlConection3 == null) { mySqlConection3 = connection.conectar_mysql(); }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String nombrePallet = "";
            String idPallet = "";
            String idArticulo = "";
            Boolean stNoFisicio = false;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_infoPallet.xlsx";
            string ruta_excel = path + "\\Resources\\Informacion_pallets\\packingList_" + nombrePallet + ".xlsx";
            File.Copy(ruta, ruta_excel, true);

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];

                String cmmf = "", referencia = "", descripcion = "", unidades = "", rma = "";
                int fila = 2;
                System.Drawing.Color colorCelda = System.Drawing.Color.FromArgb(255, 255, 0);

                String query = "SELECT idPallet, nombrePallet FROM pallets WHERE idCamionSalida = '" + idCamion + "'";
                mySqlCommand3 = new MySqlCommand(query, mySqlConection3);
                mySqlDataReader3 = mySqlCommand3.ExecuteReader();

                if (mySqlDataReader3.HasRows)
                {
                    while (mySqlDataReader3.Read())
                    {
                        idPallet = mySqlDataReader2["idPallet"].ToString();
                        nombrePallet = mySqlDataReader2["nombrePallet"].ToString();

                        query = "SELECT idArticulo, numOrden " +
                            "FROM relacion_num_orden " +
                            "WHERE idPallet = '" + idPallet + "' " +
                            "ORDER BY numOrden ASC";
                        mySqlCommand = new MySqlCommand(query, mySqlConection);
                        mySqlDataReader = mySqlCommand.ExecuteReader();

                        if (mySqlDataReader.HasRows)
                        {
                            while (mySqlDataReader.Read())
                            {
                                idArticulo = mySqlDataReader["idArticulo"].ToString();
                                unidades = "1";

                                query = "SELECT linea_test_productos.CMMF, linea_test_productos.referenciaProductoTest, lineas_rma.descripcion, linea_test_productos.rma, linea_test_productos.idPalletPNT " +
                                    "FROM linea_test_productos " +
                                    "INNER JOIN lineas_rma ON linea_test_productos.idTest_linea = lineas_rma.idLineas_rma " +
                                    "WHERE linea_test_productos.idTest_linea = '" + idArticulo + "'";
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();

                                    if (nombrePallet.StartsWith("ST") && idPallet == mySqlDataReader2["idPalletPNT"].ToString())
                                    {
                                        stNoFisicio = true;
                                        mySqlDataReader2.Close();
                                        goto finBlucle;
                                    }

                                    cmmf = mySqlDataReader2["CMMF"].ToString();
                                    referencia = mySqlDataReader2["referenciaProductoTest"].ToString();
                                    descripcion = mySqlDataReader2["descripcion"].ToString();
                                    rma = mySqlDataReader2["rma"].ToString();

                                    mySqlDataReader2.Close();
                                }
                                else
                                {
                                    mySqlDataReader2.Close();

                                    query = "SELECT cmmf, referencia, rma " +
                                        "FROM mercancia_parcel " +
                                        "WHERE idProducto = '" + idArticulo + "'";
                                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                    if (mySqlDataReader2.HasRows)
                                    {
                                        mySqlDataReader2.Read();

                                        cmmf = mySqlDataReader2["cmmf"].ToString();
                                        referencia = mySqlDataReader2["referencia"].ToString();
                                        descripcion = "";
                                        rma = mySqlDataReader2["rma"].ToString();

                                        mySqlDataReader2.Close();
                                    }
                                    else
                                    {
                                        mySqlDataReader2.Close();

                                        query = "SELECT cmmf, referencia, descripcion, rma " +
                                            "FROM lineas_roturas " +
                                            "WHERE idLineasRoturas = '" + idArticulo + "'";
                                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                        if (mySqlDataReader2.HasRows)
                                        {
                                            mySqlDataReader2.Read();

                                            cmmf = mySqlDataReader2["cmmf"].ToString();
                                            referencia = mySqlDataReader2["referencia"].ToString();
                                            descripcion = mySqlDataReader2["descripcion"].ToString();
                                            rma = mySqlDataReader2["rma"].ToString();

                                            mySqlDataReader2.Close();
                                        }
                                        else
                                        {
                                            mySqlDataReader2.Close();

                                            query = "SELECT referencia, productModel, rma " +
                                                "FROM lineas_acer " +
                                                "WHERE idLineasAcer = '" + idArticulo + "'";
                                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                            if (mySqlDataReader2.HasRows)
                                            {
                                                mySqlDataReader2.Read();

                                                cmmf = "";
                                                referencia = mySqlDataReader2["referencia"].ToString();
                                                descripcion = mySqlDataReader2["productModel"].ToString();
                                                rma = mySqlDataReader2["rma"].ToString();

                                                mySqlDataReader2.Close();
                                            }
                                            else
                                            {
                                                mySqlDataReader2.Close();

                                                query = "SELECT mercancia, rma " +
                                                    "FROM mercancia_no_seb " +
                                                    "WHERE idMercancia = '" + idArticulo + "'";
                                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                                if (mySqlDataReader2.HasRows)
                                                {
                                                    mySqlDataReader2.Read();

                                                    cmmf = "";
                                                    referencia = "";
                                                    descripcion = mySqlDataReader2["mercancia"].ToString();
                                                    rma = mySqlDataReader2["rma"].ToString();

                                                    mySqlDataReader2.Close();
                                                }
                                                else
                                                {
                                                    mySqlDataReader2.Close();
                                                }
                                            }
                                        }
                                    }
                                }

                                hoja.InsertRow(fila, 1);

                                hoja.Cells["A" + fila].Value = mySqlDataReader["numOrden"].ToString();
                                hoja.Cells["B" + fila].Value = idArticulo;
                                hoja.Cells["C" + fila].Value = cmmf;
                                hoja.Cells["D" + fila].Value = referencia;
                                hoja.Cells["E" + fila].Value = descripcion;
                                hoja.Cells["F" + fila].Value = unidades;
                                hoja.Cells["G" + fila].Value = nombrePallet;
                                hoja.Cells["H" + fila].Value = rma;

                                hoja.Cells["F" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                hoja.Cells["F" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                hoja.Cells["F" + fila].Style.Fill.BackgroundColor.SetColor(colorCelda);

                                fila++;

                            finBlucle:
                                fila++;
                                fila--;
                            }
                        }
                    }
                }
            }

            Stream stream = File.Create(ruta_excel);
            package.SaveAs(stream);
            stream.Close();

            if (stNoFisicio)
            {
                MessageBox.Show("Se han encontrado aparatos que ya no se encuentras físicamente dentro del ST, por lo que dichos aparatos se han retirado para poder pasarle a DHL " +
                    "el informe con los artículos físicos correctos.\n\nSi veis unidades distintas entre la vista de las líneas del pallet y el Excel generado ES NORMAL, se han QUITADO UNIDADES.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }

            MessageBox.Show("Excel con la información del pallet creado correctamente.",
            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

            Process process = new Process();
            process.StartInfo.FileName = Directory.GetCurrentDirectory() + "\\Resources\\Informacion_pallets\\infoPallet_" + nombrePallet + ".xlsx";
            process.Start();

            finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("Has seleccionado más de una línea.\n\nActualmente solo puedes imprimir la información de los pallets individualmente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("No se ha seleccionado ninguna línea.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
        }

        public void generaExcelSEB(String whereQuery, String whereQueryRefCMMF, String innerQuery, String whereQueryParcel, String whereQueryRefCMMFParcel, String innerQueryParcel,
                        String whereQueryAcer, String whereQueryRefCMMFAcer, String innerQueryAcer, String whereQueryRoturas, String whereQueryRefCMMFRoturas, String innerQueryRoturas)
        {
            int error = 0;
            int fila = 2, inicio = 0, final = 0;
            String[] letras_cabeceraSEB = { "A", "B", "C", "D", "E", "F", "G", "H", "I" };
            String[] letras_lineasSEB = { "J", "K", "L", "M", "N", "O" };

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_excelSeb.xlsx";
            string ruta_excel = path + "\\Resources\\SEB\\excelSEB.xlsx";
            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }
            
            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];
                
                query = "SELECT cabeceras_rma.idCliente, clientes.nombre, cabeceras_rma.rma, cabeceras_rma.creadoEl, cabeceras_rma.fechaEntrega, cabeceras_rma.fechaTest, cabeceras_rma.fechaAbono, cabeceras_rma.moPed " +
                    "FROM cabeceras_rma " +
                    "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente" + innerQuery +
                    " WHERE 1=1" + whereQuery + whereQueryRefCMMF + " GROUP BY cabeceras_rma.rma";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        inicio = fila;
                        hoja.InsertRow(fila, 1);

                        query = "SELECT linea_test_productos.conclusion, ref_cmmf_fam.codigoSubFamilia, linea_test_productos.CMMF, linea_test_productos.referenciaProductoTest, COUNT(*) AS unidades, pallets.nombrePallet, pallets.fechaCerrado " +
                            "FROM linea_test_productos " +
                            "INNER JOIN ref_cmmf_fam ON linea_test_productos.CMMF = ref_cmmf_fam.cmmf " +
                            "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                            "WHERE linea_test_productos.rma = '" + mySqlDataReader["rma"].ToString() + "' AND linea_test_productos.idPallet != '1'" + whereQueryRefCMMF +
                            "GROUP BY linea_test_productos.rma, linea_test_productos.CMMF, linea_test_productos.idPallet";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            foreach (String letra in letras_lineasSEB)
                            {
                                hoja.Cells[letra + fila].Style.Border.Top.Style = ExcelBorderStyle.Thin;
                            }

                            while (mySqlDataReader2.Read())
                            {
                                hoja.Cells["A" + fila].Value = mySqlDataReader["idCliente"].ToString();
                                hoja.Cells["B" + fila].Value = mySqlDataReader["nombre"].ToString();
                                hoja.Cells["C" + fila].Value = "";
                                hoja.Cells["D" + fila].Value = mySqlDataReader["rma"].ToString();

                                try
                                {
                                    hoja.Cells["E" + fila].Value = mySqlDataReader["creadoEl"].ToString().Substring(0, 10);
                                    hoja.Cells["F" + fila].Value = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                                }
                                catch (Exception) { }
                                
                                hoja.Cells["G" + fila].Value = mySqlDataReader["fechaTest"].ToString();

                                try
                                {
                                    hoja.Cells["H" + fila].Value = mySqlDataReader["fechaAbono"].ToString().Substring(0, 10);
                                }
                                catch (MySql.Data.Types.MySqlConversionException) { }
                                
                                hoja.Cells["I" + fila].Value = mySqlDataReader["moPed"].ToString();

                                hoja.Cells["J" + fila].Value = mySqlDataReader2["conclusion"].ToString();
                                hoja.Cells["K" + fila].Value = mySqlDataReader2["codigoSubFamilia"].ToString();
                                hoja.Cells["L" + fila].Value = mySqlDataReader2["CMMF"].ToString();
                                hoja.Cells["M" + fila].Value = mySqlDataReader2["referenciaProductoTest"].ToString();
                                hoja.Cells["N" + fila].Value = mySqlDataReader2["unidades"].ToString();
                                hoja.Cells["O" + fila].Value = mySqlDataReader2["nombrePallet"].ToString();

                                try
                                {
                                    hoja.Cells["P" + fila].Value = mySqlDataReader2["fechaCerrado"].ToString();
                                }
                                catch (Exception) { }
                                

                                foreach (String letra in letras_lineasSEB)
                                {
                                    hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                }

                                foreach (String letra in letras_cabeceraSEB)
                                {
                                    hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                }

                                final = fila;

                                fila++;
                                hoja.InsertRow(fila, 1);
                            }

                            foreach (String letra in letras_lineasSEB)
                            {
                                hoja.Cells[letra + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            }

                            
                            foreach (String letra in letras_cabeceraSEB)
                            {
                                hoja.Cells[letra + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            }
                        }
                        else
                        {
                            hoja.DeleteRow(fila);
                        }
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT cabecera_parcel.numSitelicon, cabecera_parcel.fechaEmail, cabecera_parcel.fechaEntrada, cabecera_parcel.fechaCierre, cabecera_parcel.fechaAbono " +
                    "FROM cabecera_parcel " + innerQueryParcel +
                    " WHERE 1=1" + whereQueryParcel + whereQueryRefCMMFParcel + " GROUP BY cabecera_parcel.numSitelicon";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        inicio = fila;
                        hoja.InsertRow(fila, 1);

                        query = "SELECT mercancia_parcel.destino, ref_cmmf_fam.codigoSubFamilia, mercancia_parcel.cmmf, mercancia_parcel.referencia, COUNT(*) AS unidades, pallets.nombrePallet " +
                            "FROM mercancia_parcel " +
                            "INNER JOIN ref_cmmf_fam ON mercancia_parcel.cmmf = ref_cmmf_fam.cmmf " +
                            "INNER JOIN pallets ON mercancia_parcel.idPallet = pallets.idPallet " +
                            "WHERE mercancia_parcel.rma = '" + mySqlDataReader["numSitelicon"].ToString() + "' AND mercancia_parcel.idPallet != '1'" + whereQueryRefCMMFParcel +
                            "GROUP BY mercancia_parcel.rma, mercancia_parcel.cmmf, mercancia_parcel.idPallet";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            foreach (String letra in letras_lineasSEB)
                            {
                                hoja.Cells[letra + fila].Style.Border.Top.Style = ExcelBorderStyle.Thin;
                            }

                            while (mySqlDataReader2.Read())
                            {
                                hoja.Cells["B" + fila].Value = "Parcel";
                                hoja.Cells["D" + fila].Value = mySqlDataReader["numSitelicon"].ToString();
                                hoja.Cells["E" + fila].Value = mySqlDataReader["fechaEmail"].ToString();
                                hoja.Cells["G" + fila].Value = mySqlDataReader["fechaCierre"].ToString();

                                try
                                {
                                    hoja.Cells["F" + fila].Value = mySqlDataReader["fechaEntrada"].ToString().Substring(0, 10);
                                    hoja.Cells["H" + fila].Value = mySqlDataReader["fechaAbono"].ToString().Substring(0, 10);
                                }
                                catch (Exception) { }

                                hoja.Cells["J" + fila].Value = mySqlDataReader2["destino"].ToString();
                                hoja.Cells["K" + fila].Value = mySqlDataReader2["codigoSubFamilia"].ToString();
                                hoja.Cells["L" + fila].Value = mySqlDataReader2["cmmf"].ToString();
                                hoja.Cells["M" + fila].Value = mySqlDataReader2["referencia"].ToString();
                                hoja.Cells["N" + fila].Value = mySqlDataReader2["unidades"].ToString();
                                hoja.Cells["O" + fila].Value = mySqlDataReader2["nombrePallet"].ToString();

                                foreach (String letra in letras_lineasSEB)
                                {
                                    hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                }

                                foreach (String letra in letras_cabeceraSEB)
                                {
                                    hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                }

                                final = fila;

                                fila++;
                                hoja.InsertRow(fila, 1);
                            }

                            foreach (String letra in letras_lineasSEB)
                            {
                                hoja.Cells[letra + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            }


                            foreach (String letra in letras_cabeceraSEB)
                            {
                                hoja.Cells[letra + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            }
                        }
                        else
                        {
                            hoja.DeleteRow(fila);
                        }
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT cabeceras_acer.rma, cabeceras_acer.fechaCreacion, cabeceras_acer.fechaEntrega, cabeceras_acer.tipo " +
                    "FROM cabeceras_acer " + innerQueryAcer +
                    " WHERE 1=1" + whereQueryAcer + whereQueryRefCMMFAcer + " GROUP BY cabeceras_acer.rma";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        inicio = fila;
                        hoja.InsertRow(fila, 1);

                        query = "SELECT lineas_acer.referencia, COUNT(*) AS unidades, pallets.nombrePallet " +
                            "FROM lineas_acer " +
                            "INNER JOIN pallets ON lineas_acer.palletDestino = pallets.idPallet " +
                            "WHERE lineas_acer.rma = '" + mySqlDataReader["rma"].ToString() + "' AND lineas_acer.palletDestino != '1'" + whereQueryRefCMMFAcer +
                            "GROUP BY lineas_acer.rma, lineas_acer.referencia, lineas_acer.palletDestino";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            foreach (String letra in letras_lineasSEB)
                            {
                                hoja.Cells[letra + fila].Style.Border.Top.Style = ExcelBorderStyle.Thin;
                            }

                            while (mySqlDataReader2.Read())
                            {
                                hoja.Cells["B" + fila].Value = mySqlDataReader["tipo"].ToString();
                                hoja.Cells["D" + fila].Value = mySqlDataReader["rma"].ToString();

                                try
                                {
                                    hoja.Cells["E" + fila].Value = mySqlDataReader["fechaCreacion"].ToString().Substring(0, 10);
                                    hoja.Cells["F" + fila].Value = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                                }
                                catch (Exception) { }

                                hoja.Cells["M" + fila].Value = mySqlDataReader2["referencia"].ToString();
                                hoja.Cells["N" + fila].Value = mySqlDataReader2["unidades"].ToString();
                                hoja.Cells["O" + fila].Value = mySqlDataReader2["nombrePallet"].ToString();

                                foreach (String letra in letras_lineasSEB)
                                {
                                    hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                }

                                foreach (String letra in letras_cabeceraSEB)
                                {
                                    hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                }

                                final = fila;

                                fila++;
                                hoja.InsertRow(fila, 1);
                            }

                            foreach (String letra in letras_lineasSEB)
                            {
                                hoja.Cells[letra + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            }


                            foreach (String letra in letras_cabeceraSEB)
                            {
                                hoja.Cells[letra + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            }
                        }
                        else
                        {
                            hoja.DeleteRow(fila);
                        }
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT cabeceras_roturas.rma, cabeceras_roturas.fechaCreacion, cabeceras_roturas.fechaEntrada, cabeceras_roturas.fechaTest " +
                    "FROM cabeceras_roturas " + innerQueryRoturas +
                    " WHERE 1=1" + whereQueryRoturas + whereQueryRefCMMFRoturas + " GROUP BY cabeceras_roturas.rma";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        inicio = fila;
                        hoja.InsertRow(fila, 1);

                        query = "SELECT lineas_roturas.conclusion, ref_cmmf_fam.codigoSubFamilia, lineas_roturas.cmmf, lineas_roturas.referencia, COUNT(*) AS unidades, pallets.nombrePallet " +
                            "FROM lineas_roturas " +
                            "INNER JOIN ref_cmmf_fam ON lineas_roturas.cmmf = ref_cmmf_fam.cmmf " +
                            "INNER JOIN pallets ON lineas_roturas.palletDestino = pallets.idPallet " +
                            "WHERE lineas_roturas.rma = '" + mySqlDataReader["rma"].ToString() + "' AND lineas_roturas.palletDestino != '1'" + whereQueryRefCMMFRoturas +
                            "GROUP BY lineas_roturas.rma, lineas_roturas.cmmf, lineas_roturas.palletDestino";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            foreach (String letra in letras_lineasSEB)
                            {
                                hoja.Cells[letra + fila].Style.Border.Top.Style = ExcelBorderStyle.Thin;
                            }

                            while (mySqlDataReader2.Read())
                            {
                                hoja.Cells["B" + fila].Value = "Roturas";
                                hoja.Cells["D" + fila].Value = mySqlDataReader["rma"].ToString();

                                try
                                {
                                    hoja.Cells["E" + fila].Value = mySqlDataReader["fechaCreacion"].ToString().Substring(0, 10);
                                    hoja.Cells["F" + fila].Value = mySqlDataReader["fechaEntrada"].ToString().Substring(0, 10);
                                    hoja.Cells["G" + fila].Value = mySqlDataReader["fechaTest"].ToString().Substring(0, 10);
                                }
                                catch (Exception) { }

                                hoja.Cells["J" + fila].Value = mySqlDataReader2["conclusion"].ToString();
                                hoja.Cells["K" + fila].Value = mySqlDataReader2["codigoSubFamilia"].ToString();
                                hoja.Cells["L" + fila].Value = mySqlDataReader2["cmmf"].ToString();
                                hoja.Cells["M" + fila].Value = mySqlDataReader2["referencia"].ToString();
                                hoja.Cells["N" + fila].Value = mySqlDataReader2["unidades"].ToString();
                                hoja.Cells["O" + fila].Value = mySqlDataReader2["nombrePallet"].ToString();

                                foreach (String letra in letras_lineasSEB)
                                {
                                    hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                }

                                foreach (String letra in letras_cabeceraSEB)
                                {
                                    hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                }

                                final = fila;

                                fila++;
                                hoja.InsertRow(fila, 1);
                            }

                            foreach (String letra in letras_lineasSEB)
                            {
                                hoja.Cells[letra + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            }


                            foreach (String letra in letras_cabeceraSEB)
                            {
                                hoja.Cells[letra + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            }
                        }
                        else
                        {
                            hoja.DeleteRow(fila);
                        }
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel SEB creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = Directory.GetCurrentDirectory() + "\\Resources\\SEB\\excelSEB.xlsx";
                process.Start();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
                case 2:
                    MessageBox.Show("No se ha seleccionado ninguna línea.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelRelacionRMA_CMMF_Ref(String cmmf, String referencia, String rangoFechas, String whereQueryCabecera, String whereQueryLineas, String orderQuery)
        {
            int error = 0;
            String[] letras_columnas_relacion = { "B", "C", "D", "E", "F", "G", "H" };

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }
            if (mySqlConection3 == null) { mySqlConection3 = connection.conectar_mysql(); }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_rel_rma_refCmmf.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\Relacion_RMA-CMMF-REF\\" + cmmf + "_" + rangoFechas + ".xlsx";

            if(cmmf == "")
            {
                ruta_excel = path + "\\Resources\\informes\\Relacion_RMA-CMMF-REF\\" + referencia + "_" + rangoFechas + ".xlsx";
            }

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];

                String titulo = "CMMF: " + cmmf + ", " + rangoFechas;

                if (cmmf == "")
                {
                    titulo = "Referencia: " + referencia + ", " + rangoFechas;
                }

                hoja.Cells["A1"].Value = titulo;

                if (whereQueryCabecera.Contains("fechaEntrada"))
                {
                    hoja.Cells["B3"].Value = "POR FECHA DE ENTRADA";
                }
                else
                {
                    hoja.Cells["B3"].Value = "POR FECHA DE ABONO";
                }

                query = "SELECT cabeceras_rma.rma, fechaEntrega, fechaAbono " +
                    "FROM cabeceras_rma " +
                    "INNER JOIN linea_test_productos ON cabeceras_rma.rma = linea_test_productos.rma " +
                    "WHERE 1=1 " + whereQueryCabecera + whereQueryLineas + " GROUP BY cabeceras_rma.rma" + orderQuery;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                int fila = 5;

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        query = "SELECT COUNT(*) AS totalUnidades, linea_test_productos.conclusion, pallets.nombrePallet, pallets.idCamionSalida, pallets.fechaSalida " +
                            "FROM linea_test_productos INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet WHERE linea_test_productos.idPallet != '1' AND " +
                            "rma = '" + mySqlDataReader["rma"].ToString() + "'" + whereQueryLineas + " GROUP BY linea_test_productos.idPallet";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();
                        //MessageBox.Show("Query: " + query);
                        if (mySqlDataReader2.HasRows)
                        {
                            while (mySqlDataReader2.Read())
                            {
                                //hoja.InsertRow(fila, 1);
                                /*
                                MessageBox.Show("Inserto los siguientes datos:\nrma: " + mySqlDataReader["rma"].ToString() + "\nTotal unidades: " + mySqlDataReader2["totalUnidades"].ToString() + 
                                    "\nConclusión: " + mySqlDataReader2["conclusion"].ToString() + "\nNombre pallet: " + mySqlDataReader2["nombrePallet"].ToString() + "\nEn la fila núm. " + fila);
                                */
                                hoja.Cells["B" + fila].Value = mySqlDataReader["rma"].ToString();
                                hoja.Cells["C" + fila].Value = mySqlDataReader2["totalUnidades"].ToString();

                                try
                                {
                                    hoja.Cells["D" + fila].Value = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                                }
                                catch (Exception) 
                                {
                                    hoja.Cells["D" + fila].Value = "SIN FECHA ENTREGA";
                                }

                                try
                                {
                                    hoja.Cells["E" + fila].Value = mySqlDataReader["fechaAbono"].ToString().Substring(0, 10);
                                }
                                catch (Exception)
                                {
                                    hoja.Cells["E" + fila].Value = "SIN FECHA ABONO";
                                }
                               
                                hoja.Cells["F" + fila].Value = mySqlDataReader2["conclusion"].ToString();
                                hoja.Cells["G" + fila].Value = mySqlDataReader2["nombrePallet"].ToString();

                                if (mySqlDataReader2["fechaSalida"].ToString() != "")
                                {
                                    try
                                    {
                                        hoja.Cells["H" + fila].Value = mySqlDataReader2["fechaSalida"].ToString().Substring(0, 10);
                                    }
                                    catch (Exception)
                                    {
                                        hoja.Cells["H" + fila].Value = "SIN FECHA SALIDA";
                                    }
                                }
                                else if (mySqlDataReader2["idCamionSalida"].ToString() != "0")
                                {
                                    String idCamion = mySqlDataReader2["idCamionSalida"].ToString();

                                    query = "SELECT fechaSalida FROM cabecera_camion WHERE idCamion = '" + idCamion + "'";
                                    mySqlCommand3 = new MySqlCommand(query, mySqlConection3);
                                    mySqlDataReader3 = mySqlCommand3.ExecuteReader();

                                    if (mySqlDataReader3.HasRows)
                                    {
                                        mySqlDataReader3.Read();

                                        try
                                        {
                                            hoja.Cells["H" + fila].Value = mySqlDataReader3["fechaSalida"].ToString().Substring(0, 10);
                                        }
                                        catch (Exception)
                                        {
                                            hoja.Cells["H" + fila].Value = "";
                                        }
                                    }
                                    mySqlDataReader3.Close();
                                }

                                foreach (String letra in letras_columnas_relacion)
                                {
                                    hoja.Cells[letra + (fila)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells[letra + (fila)].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells[letra + (fila)].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                }

                                fila++;
                            }
                        }
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel de relación entre RMAs y referencias o CMMF creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }
            if (mySqlConection3 != null) { connection.desconectar_mysql(mySqlConection3); mySqlConection3 = null; }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelMovimientosCH_varios(String rangoFechas, String whereQueryCabecera, String whereQueryLineas)
        {
            int error = 0;
            String[] letras_columnas_relacion = { "D", "E", "F" };

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_moviento_ch_varios.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\Movimientos_CH_Varios\\Mov_" + rangoFechas + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];

                String titulo = "REFERENCIAS VARIAS SIN TEST\nENVÍO NO SEB\nCamiones Coral " + rangoFechas;

                hoja.Cells["B1"].Value = titulo;

                query = "SELECT cabeceras_rma.rma, fechaEntrega " +
                    "FROM cabeceras_rma " +
                    "INNER JOIN linea_test_productos ON cabeceras_rma.rma = linea_test_productos.rma " +
                    "WHERE 1=1 " + whereQueryCabecera + whereQueryLineas + " GROUP BY cabeceras_rma.rma ORDER BY cabeceras_rma.fechaEntrega ASC";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                int fila = 3, inicioRMA = 0, inicioFecha = 0;
                String fecha = "", rma = "";


                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        query = "SELECT rma FROM cabeceras_acer WHERE rma = '" + mySqlDataReader["rma"].ToString() + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (!mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Close();

                            query = "SELECT COUNT(*) AS totalUnidades, CMMF, referenciaProductoTest FROM linea_test_productos WHERE rma = '" + mySqlDataReader["rma"].ToString() + "'" + whereQueryLineas + " GROUP BY rma, CMMF";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                while (mySqlDataReader2.Read())
                                {
                                    hoja.InsertRow(fila, 1);

                                    if (fecha != mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10))
                                    {
                                        if (fila != 3)
                                        {
                                            hoja.Cells["B" + inicioFecha + ":B" + (fila - 1)].Merge = true;

                                            for (int i = inicioFecha; i < fila; i++)
                                            {
                                                hoja.Cells["B" + inicioFecha].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                                hoja.Cells["B" + inicioFecha].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                            }
                                            hoja.Cells["B" + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;

                                            hoja.Cells["B" + inicioFecha].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                                            hoja.Cells["B" + inicioFecha].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                        }

                                        inicioFecha = fila;

                                        fecha = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                                        hoja.Cells["B" + fila].Value = fecha;
                                    }

                                    if (rma != mySqlDataReader["rma"].ToString())
                                    {
                                        if (fila != 3)
                                        {
                                            hoja.Cells["C" + inicioRMA + ":C" + (fila - 1)].Merge = true;

                                            for (int i = inicioRMA; i < fila; i++)
                                            {
                                                hoja.Cells["C" + inicioRMA].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                                hoja.Cells["C" + inicioRMA].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                            }

                                            hoja.Cells["C" + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;

                                            hoja.Cells["C" + inicioRMA].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                                            hoja.Cells["C" + inicioRMA].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                        }

                                        inicioRMA = fila;
                                        rma = mySqlDataReader["rma"].ToString();
                                        hoja.Cells["C" + fila].Value = mySqlDataReader["rma"].ToString();
                                    }

                                    hoja.Cells["D" + fila].Value = mySqlDataReader2["CMMF"].ToString();
                                    hoja.Cells["E" + fila].Value = mySqlDataReader2["referenciaProductoTest"].ToString();
                                    hoja.Cells["F" + fila].Value = mySqlDataReader2["totalUnidades"].ToString();

                                    foreach (String letra in letras_columnas_relacion)
                                    {
                                        hoja.Cells[letra + (fila)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                        hoja.Cells[letra + (fila)].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                        hoja.Cells[letra + (fila)].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                    }

                                    fila++;
                                }
                            }
                            mySqlDataReader2.Close();
                        }
                        else
                        {
                            mySqlDataReader2.Close();
                        }
                    }
                }
                mySqlDataReader.Close();

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel de movimiento de CH varios creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelCampana(String rangoFechas, String whereQuery, String orderQuery)
        {
            int error = 0;
            String[] letras_columnas_campana = { "A", "B", "C", "D", "E", "F", "G", "H", "I", "J" };

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_campana.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\Campaña\\Campaña_" + rangoFechas + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];
                hoja.Name = "CRF Menaje, Desglose por RMA";

                query = "SELECT cabeceras_rma.rma, fechaEntrega " +
                    "FROM cabeceras_rma " +
                    "INNER JOIN clientes ON cabeceras_rma.idCliente = clientes.idCliente " +
                    "INNER JOIN linea_test_productos ON cabeceras_rma.rma = linea_test_productos.rma " +
                    "WHERE 1=1 " + whereQuery + " GROUP BY cabeceras_rma.rma" + orderQuery;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                int fila = 3, cont = 0;
                Boolean articuloIntroducido = false;

                System.Drawing.Color colorCH = System.Drawing.ColorTranslator.FromHtml("#FFC300");
                System.Drawing.Color colorCeldas = System.Drawing.ColorTranslator.FromHtml("#F9E79F");

                Articulo articulo;
                int listIndex = 0, listIndexAux = 0;
                List<Articulo> listArticulos = new List<Articulo>();

                String cmmf = "", referencia = "", referenciaAux = "";
                int pa = 0, ppa = 0, st = 0, ch = 0, total = 0;

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        cont++;

                        pa = 0; ppa = 0; st = 0; ch = 0; total = 0;

                        query = "SELECT COUNT(*) AS totalPorDestino, CMMF, referenciaProductoTest, conclusion, conclusionFinal FROM linea_test_productos WHERE rma = '" + mySqlDataReader["rma"].ToString() + "' AND idPallet != '1' GROUP BY rma, CMMF, conclusion";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            while (mySqlDataReader2.Read())
                            {
                                cmmf = mySqlDataReader2["CMMF"].ToString();
                                referencia = mySqlDataReader2["referenciaProductoTest"].ToString();

                                if (referenciaAux != referencia)
                                {
                                    fila++;
                                    hoja.InsertRow(fila, 1);

                                    hoja.Cells["A" + fila].Value = cont;

                                    try
                                    {
                                        hoja.Cells["B" + fila].Value = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                                    }
                                    catch (MySql.Data.Types.MySqlConversionException) { }

                                    hoja.Cells["C" + fila].Value = mySqlDataReader["rma"].ToString();
                                    hoja.Cells["D" + fila].Value = cmmf;
                                    hoja.Cells["E" + fila].Value = referencia;

                                    listIndexAux = 0;
                                    articuloIntroducido = false;
                                    foreach (Articulo art in listArticulos)
                                    {
                                        if (art.Referencia == referencia)
                                        {
                                            articuloIntroducido = true;
                                            listIndex = listIndexAux;
                                        }
                                        listIndexAux++;
                                    }

                                    referenciaAux = referencia;

                                    if (articuloIntroducido == false)
                                    {
                                        articulo = new Articulo(cmmf, referencia, pa, ppa, st, ch, total);
                                        listIndex = listIndexAux;
                                        listArticulos.Add(articulo);
                                    }
                                }

                                
                                switch (mySqlDataReader2["conclusion"].ToString())
                                {
                                    case "PA":
                                        pa = int.Parse(mySqlDataReader2["totalPorDestino"].ToString());
                                        hoja.Cells["F" + fila].Value = pa;
                                        listArticulos[listIndex].Pa += pa;
                                        listArticulos[listIndex].Total += pa;
                                        hoja.Cells["F" + fila].Style.Font.Size = 14;
                                        break;
                                    case "PPA":
                                        ppa = int.Parse(mySqlDataReader2["totalPorDestino"].ToString());
                                        hoja.Cells["G" + fila].Value = ppa;
                                        listArticulos[listIndex].Ppa += ppa;
                                        listArticulos[listIndex].Total += ppa;
                                        hoja.Cells["G" + fila].Style.Font.Size = 14;
                                        break;
                                    case "ST":
                                        st = int.Parse(mySqlDataReader2["totalPorDestino"].ToString());
                                        hoja.Cells["H" + fila].Value = st;
                                        listArticulos[listIndex].St += st;
                                        listArticulos[listIndex].Total += st;
                                        hoja.Cells["H" + fila].Style.Font.Size = 14;
                                        break;
                                    case "CH":
                                    case "CH3":
                                        ch = int.Parse(mySqlDataReader2["totalPorDestino"].ToString());
                                        hoja.Cells["I" + fila].Value = ch;
                                        listArticulos[listIndex].Ch += ch;
                                        listArticulos[listIndex].Total += ch;
                                        hoja.Cells["I" + fila].Style.Font.Size = 14;
                                        break;
                                }

                                hoja.Cells["A" + fila].Style.Font.Size = 14;
                                hoja.Cells["A" + fila].Style.Font.Bold = true;
                                hoja.Cells["B" + fila].Style.Font.Size = 14;
                                hoja.Cells["C" + fila].Style.Font.Size = 14;
                                hoja.Cells["D" + fila].Style.Font.Size = 20;
                                hoja.Cells["E" + fila].Style.Font.Size = 20;
                                hoja.Cells["E" + fila].Style.Font.Bold = true;
                                
                                hoja.Cells["I" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                hoja.Cells["I" + fila].Style.Fill.BackgroundColor.SetColor(colorCH);

                                if(cont%2 == 0)
                                {
                                    foreach (String letra in letras_columnas_campana)
                                    {
                                        if(letra != "I")
                                        {
                                            hoja.Cells[letra + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                            hoja.Cells[letra + fila].Style.Fill.BackgroundColor.SetColor(colorCeldas);
                                        }   
                                    }
                                }

                                foreach (String letra in letras_columnas_campana)
                                {
                                    hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                }
                            }
                        }
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();

                //_________SEGUNDA HOJA___________
                hoja = package.Workbook.Worksheets[1];
                hoja.Name = "Detalles generales";

                fila = 5;

                String[] letra_totales = { "A", "B", "C", "D", "E", "F", "G" };
                System.Drawing.Color colorCH2Hoja = System.Drawing.ColorTranslator.FromHtml("#F37827");
                System.Drawing.Color colorPpa = System.Drawing.ColorTranslator.FromHtml("#CFF1FC");
                System.Drawing.Color colorGris = System.Drawing.ColorTranslator.FromHtml("#C7C7C7");

                int totalPA = 0, totalPpa = 0, totalSt = 0, totalCh = 0, totalTotal = 0;

                foreach (Articulo art in listArticulos)
                {
                    hoja.Cells["A" + fila].Value = art.Cmmf;
                    hoja.Cells["B" + fila].Value = art.Referencia;
                    hoja.Cells["C" + fila].Value = art.Pa;
                    hoja.Cells["D" + fila].Value = art.Ppa;
                    hoja.Cells["E" + fila].Value = art.St;
                    hoja.Cells["F" + fila].Value = art.Ch;
                    hoja.Cells["G" + fila].Value = art.Pa + art.Ppa + art.St + art.Ch;

                    totalPA += art.Pa;
                    totalPpa += art.Ppa;
                    totalSt += art.St;
                    totalCh += art.Ch;
                    totalTotal += art.Pa + art.Ppa + art.St + art.Ch;

                    foreach (String letra in letra_totales)
                    {
                        hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                        hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                        hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                        hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    }

                    hoja.Cells["D" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    hoja.Cells["D" + fila].Style.Fill.BackgroundColor.SetColor(colorPpa);

                    hoja.Cells["F" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    hoja.Cells["F" + fila].Style.Fill.BackgroundColor.SetColor(colorCH2Hoja);

                    hoja.Cells["G" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    hoja.Cells["G" + fila].Style.Fill.BackgroundColor.SetColor(colorGris);

                    fila++;
                }

                hoja.Cells["C" + fila].Value = totalPA;
                hoja.Cells["C" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                hoja.Cells["C" + fila].Style.Fill.BackgroundColor.SetColor(colorGris);

                hoja.Cells["D" + fila].Value = totalPpa;
                hoja.Cells["D" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                hoja.Cells["D" + fila].Style.Fill.BackgroundColor.SetColor(colorGris);

                hoja.Cells["E" + fila].Value = totalSt;
                hoja.Cells["E" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                hoja.Cells["E" + fila].Style.Fill.BackgroundColor.SetColor(colorGris);

                hoja.Cells["F" + fila].Value = totalCh;
                hoja.Cells["F" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                hoja.Cells["F" + fila].Style.Fill.BackgroundColor.SetColor(colorGris);

                hoja.Cells["G" + fila].Value = totalTotal;
                hoja.Cells["G" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                hoja.Cells["G" + fila].Style.Fill.BackgroundColor.SetColor(colorCeldas);

                foreach (String letra in letra_totales)
                {
                    if(letra != "A" && letra != "B")
                    {
                        hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                        hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                        hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                        hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    }
                }

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel de campaña creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelPB(String rangoFechas, String whereQuery, String orderQuery, String whereQueryRefCMMF) 
        {
            int error = 0;
            String[] letras_columnas_pb = { "B", "C", "D", "E", "F", "G" };

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_pb.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\Detalles PB\\Detalle_PB_" + rangoFechas + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];
                hoja.Name = "Detalle PB";

                query = "SELECT cabeceras_rma.rma, fechaEntrega " +
                    "FROM cabeceras_rma " +
                    "INNER JOIN linea_test_productos ON cabeceras_rma.rma = linea_test_productos.rma " +
                    "WHERE 1=1 " + whereQuery + whereQueryRefCMMF + " GROUP BY cabeceras_rma.rma" + orderQuery;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                int fila = 2;

                System.Drawing.Color colorCH = System.Drawing.ColorTranslator.FromHtml("#FFC300");
                System.Drawing.Color colorCeldas = System.Drawing.ColorTranslator.FromHtml("#F9E79F");

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {

                        query = "SELECT COUNT(*) AS total, linea_test_productos.CMMF, referenciaProductoTest, lineas_rma.descripcion, pallets.nombrePallet " +
                            "FROM linea_test_productos " +
                            "INNER JOIN lineas_rma ON linea_test_productos.idTest_linea = lineas_rma.idLineas_rma " +
                            "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                            "WHERE linea_test_productos.rma = '" + mySqlDataReader["rma"].ToString() + "' AND linea_test_productos.idPallet != '1'" + whereQueryRefCMMF + " GROUP BY linea_test_productos.rma, CMMF, linea_test_productos.idPallet";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            while (mySqlDataReader2.Read())
                            {
                                hoja.Cells["B" + fila].Value = mySqlDataReader["rma"].ToString();
                                hoja.Cells["C" + fila].Value = mySqlDataReader2["CMMF"].ToString();
                                hoja.Cells["D" + fila].Value = mySqlDataReader2["referenciaProductoTest"].ToString();
                                hoja.Cells["E" + fila].Value = mySqlDataReader2["descripcion"].ToString();
                                hoja.Cells["F" + fila].Value = mySqlDataReader2["total"].ToString();
                                hoja.Cells["G" + fila].Value = mySqlDataReader2["nombrePallet"].ToString();

                                foreach (String letra in letras_columnas_pb)
                                {
                                    hoja.Cells[letra + fila].Style.Font.Size = 13;

                                    hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                }
                                fila++;
                            }
                        }
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel de campaña creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelParcel(String rangoFechas, String whereQuery, String innerQuery, String orderQuery)
        {
            int error = 0;
            String[] letras_columnas_parcel = { "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X"};
            String[] letras_columnas_datosTest = { "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U" };

            System.Drawing.Color colorCh = System.Drawing.ColorTranslator.FromHtml("#EF6415");
            System.Drawing.Color colorLineasHechas = System.Drawing.ColorTranslator.FromHtml("#D5FFC5");
            

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_parcel.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\Parcel\\Parcel_" + rangoFechas + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];

                query = "SELECT fechaEmail, fechaEntrada, albaran, cabecera_parcel.referencia, numSitelicon, nombreCliente, autorizado " +
                    "FROM cabecera_parcel" + innerQuery + " " +
                    "WHERE 1=1" + whereQuery + orderQuery;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                int fila = 5;

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        try
                        {
                            hoja.Cells["B" + fila].Value = mySqlDataReader["fechaEmail"].ToString().Substring(0, 10);
                        }
                        catch (ArgumentOutOfRangeException) { }
                        catch (MySql.Data.Types.MySqlConversionException) { }
                        
                        hoja.Cells["C" + fila].Value = mySqlDataReader["albaran"].ToString();
                        hoja.Cells["D" + fila].Value = mySqlDataReader["referencia"].ToString();
                        hoja.Cells["E" + fila].Value = mySqlDataReader["numSitelicon"].ToString();

                        try
                        {
                            hoja.Cells["G" + fila].Value = mySqlDataReader["fechaEntrada"].ToString().Substring(0, 10);
                        }
                        catch (ArgumentOutOfRangeException) { }
                        catch (MySql.Data.Types.MySqlConversionException) { }

                        query = "SELECT cmmf, referencia, unidades, cajaOriginal, accesorio, estado, destino, destinoFinal " +
                            "FROM mercancia_parcel " +
                            "WHERE rma = '" + mySqlDataReader["numSitelicon"].ToString() + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            while (mySqlDataReader2.Read())
                            {
                                hoja.Cells["H" + fila].Value = mySqlDataReader2["cmmf"].ToString();
                                hoja.Cells["I" + fila].Value = mySqlDataReader2["referencia"].ToString();
                                hoja.Cells["J" + fila].Value = mySqlDataReader2["unidades"].ToString();

                                switch (mySqlDataReader2["cajaOriginal"].ToString())
                                {
                                    case "Caja blanca C":
                                        hoja.Cells["K" + fila].Value = "S(BC)";
                                        break;
                                    case "Caja blanca M":
                                        hoja.Cells["K" + fila].Value = "S(BM)";
                                        break;
                                    case "Si":
                                        hoja.Cells["K" + fila].Value = "S";
                                        break;
                                    case "No":
                                        hoja.Cells["K" + fila].Value = "N";
                                        break;
                                }

                                if(mySqlDataReader2["accesorio"].ToString() != "")
                                {
                                    hoja.Cells["L" + fila].Value = mySqlDataReader2["accesorio"].ToString().Substring(0, 1);
                                }
                                
                                switch (mySqlDataReader2["estado"].ToString())
                                {
                                    case "Sin usar":
                                        hoja.Cells["M" + fila].Value = "X";
                                        break;
                                    case "Usado sin daños aparentes":
                                        hoja.Cells["N" + fila].Value = "X";
                                        break;
                                    case "Usado con daños aparentes":
                                        hoja.Cells["O" + fila].Value = "X";
                                        break;
                                    case "No es el producto comprado":
                                        hoja.Cells["P" + fila].Value = "X";
                                        break;
                                }

                                foreach (String letra in letras_columnas_datosTest)
                                {
                                    hoja.Cells[letra + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                    hoja.Cells[letra + fila].Style.Fill.BackgroundColor.SetColor(colorLineasHechas);
                                }

                                switch (mySqlDataReader2["destino"].ToString())
                                {
                                    case "4":
                                    case "B":
                                    case "C":
                                        hoja.Cells["Q" + fila].Value = "X";
                                        break;
                                    case "PA":
                                    case "PPA":
                                    case "PNT":
                                        hoja.Cells["R" + fila].Value = "X";
                                        break;
                                    case "R3":
                                        hoja.Cells["S" + fila].Value = "X";
                                        break;
                                    case "CH3":
                                        hoja.Cells["U" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                        hoja.Cells["U" + fila].Style.Fill.BackgroundColor.SetColor(colorCh);
                                        hoja.Cells["V" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                        hoja.Cells["V" + fila].Style.Fill.BackgroundColor.SetColor(colorCh);
                                        hoja.Cells["U" + fila].Value = "X";
                                        break;
                                }

                                foreach (String letra in letras_columnas_parcel)
                                {
                                    hoja.Cells[letra + fila].Style.Font.Size = 13;

                                    hoja.Cells[letra + (fila)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells[letra + (fila)].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                    hoja.Cells[letra + (fila)].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                }

                                fila++;
                            }
                        }
                        else
                        {
                            foreach (String letra in letras_columnas_parcel)
                            {
                                hoja.Cells[letra + fila].Style.Font.Size = 13;

                                hoja.Cells[letra + (fila)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + (fila)].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + (fila)].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                            }

                            fila++;
                        }
                        mySqlDataReader2.Close();
                    }
                }
                mySqlDataReader.Close();

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel con la información de parcel creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelAcer(DataGridView dgvLineas_consultarAcer, String rma)
        {
            int error = 0;
            String[] letras_columnas_acer = { "A", "B", "C", "D", "E", "F" };

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_acer.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\Acer\\Acer_" + rma + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];
                hoja.Name = "Detalles Acer";

                int fila = 4;

                hoja.Cells["B1"].Value = rma;

                foreach (DataGridViewRow row in dgvLineas_consultarAcer.Rows)
                {
                    hoja.Cells["A" + fila].Value = row.Cells["referencia_consultarAcer"].Value.ToString();
                    hoja.Cells["B" + fila].Value = row.Cells["udAlbaran_consultarAcer"].Value.ToString();
                    hoja.Cells["C" + fila].Value = row.Cells["udTratadas_consultarAcer"].Value.ToString();

                    try
                    {
                        hoja.Cells["E" + fila].Value = row.Cells["palletDestino_consultarAcer"].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    try
                    {
                        hoja.Cells["F" + fila].Value = row.Cells["observacionesLineas_consultarAcer"].Value.ToString();
                    }
                    catch (NullReferenceException) { }

                    foreach (String letra in letras_columnas_acer)
                    {
                        hoja.Cells[letra + fila].Style.Font.Size = 13;

                        hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                        hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                        hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                        hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    }
                    fila++;
                }

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel de acer creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelPortugal(String whereQuery)
        {
            int error = 0, cont = 0;
            String[] letras_columnas_portugal = { "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N" };
            System.Drawing.Color colorLineasPerfectas = System.Drawing.ColorTranslator.FromHtml("#B4C6E7");
            System.Drawing.Color colorLineaCamion = System.Drawing.ColorTranslator.FromHtml("#00B0F0");

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_portugal.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\Portugal\\RMAs_pendientes_de_modificacion_SIMOES_" + DateTime.Now.ToString("yy") + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];
                hoja.Name = "RMA's pendientes de modificación";

                int fila = 3, totalUdSAP = 0, totalUdFisico = 0, filaInicio = 0, idCamionAux = 0;
                String cmmf = "", referencia = "", rma = "", cantidadPallets = "";
                Boolean perfecto = true;

                MySqlConnection mySqlConection3 = null;
                MySqlCommand mySqlCommand3;
                MySqlDataReader mySqlDataReader3;

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
                if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }
                if (mySqlConection3 == null) { mySqlConection3 = connection.conectar_mysql(); }

                query = "SELECT cabeceras_rma.rma, cabecera_camion.idCamion, cabecera_camion.fechaEntrega, cabecera_camion.NCamion FROM cabeceras_rma " +
                    "INNER JOIN linea_camion ON cabeceras_rma.rma = linea_camion.rma " +
                    "INNER JOIN cabecera_camion ON linea_camion.idCamion = cabecera_camion.idCamion " +
                    "WHERE idTransporte = '2' " + whereQuery + " " + 
                    "ORDER BY idCamion";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        perfecto = true;
                        cont++;
                        rma = mySqlDataReader["rma"].ToString();

                        if (idCamionAux != int.Parse(mySqlDataReader["idCamion"].ToString()))
                        {
                            idCamionAux = int.Parse(mySqlDataReader["idCamion"].ToString());

                            query = "SELECT numero_pallet " +
                                   "FROM pallet_lote " +
                                   "WHERE rma = '" + rma + "' LIMIT 1";
                            mySqlCommand3 = new MySqlCommand(query, mySqlConection3);
                            mySqlDataReader3 = mySqlCommand3.ExecuteReader();

                            if (mySqlDataReader3.HasRows)
                            {
                                mySqlDataReader3.Read();

                                try
                                {
                                    cantidadPallets = mySqlDataReader3["numero_pallet"].ToString().Split('/')[1] + " PALLETS";
                                }
                                catch (Exception) 
                                {
                                    cantidadPallets = "";
                                }
                                
                            }
                            mySqlDataReader3.Close();

                            hoja.Cells["A" + fila].Value = mySqlDataReader["NCamion"].ToString() + "º" + "ENTREGA SIMOES " + 
                                mySqlDataReader["fechaEntrega"].ToString() + cantidadPallets;

                            hoja.Cells["A" + fila].Style.Font.Size = 15;
                            hoja.Cells["A" + fila].Style.Font.Bold = true;

                            foreach (String letra in letras_columnas_portugal)
                            {
                                hoja.Cells[letra + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                hoja.Cells[letra + fila].Style.Fill.BackgroundColor.SetColor(colorLineaCamion);
                            }

                            hoja.Cells["A" + fila + ":N" + fila].Merge = true;

                            fila++;
                        }

                        hoja.Cells["A" + fila].Value = cont;
                        hoja.Cells["B" + fila].Value = rma;
                        filaInicio = fila;

                        query = "SELECT CMMF, referencia " +
                            "FROM lineas_rma " +
                            "WHERE rma = '" + rma + "' " +
                            "GROUP BY CMMF";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            while (mySqlDataReader2.Read())
                            {
                                totalUdFisico = 0;
                                totalUdSAP = 0;

                                cmmf = mySqlDataReader2["CMMF"].ToString();
                                referencia = mySqlDataReader2["referencia"].ToString();

                                query = "SELECT COUNT(*) AS totalUnidades " +
                                    "FROM lineas_rma " +
                                    "WHERE rma = '" + rma + "' AND cmmf = '" + cmmf + "' AND llegada != 'Incidencia'" +
                                    "GROUP BY llegada";
                                mySqlCommand3 = new MySqlCommand(query, mySqlConection3);
                                mySqlDataReader3 = mySqlCommand3.ExecuteReader();

                                if (mySqlDataReader3.HasRows)
                                {
                                    mySqlDataReader3.Read();
                                    totalUdFisico = int.Parse(mySqlDataReader3["totalUnidades"].ToString());
                                }
                                mySqlDataReader3.Close();

                                query = "SELECT COUNT(*) AS totalUnidades " +
                                    "FROM lineas_rma " +
                                    "WHERE rma = '" + rma + "' AND cmmf = '" + cmmf + "' AND llegada != 'Insertada'";
                                mySqlCommand3 = new MySqlCommand(query, mySqlConection3);
                                mySqlDataReader3 = mySqlCommand3.ExecuteReader();

                                if (mySqlDataReader3.HasRows)
                                {
                                    mySqlDataReader3.Read();
                                    totalUdSAP = int.Parse(mySqlDataReader3["totalUnidades"].ToString());
                                }
                                mySqlDataReader3.Close();

                                query = "SELECT numAlbaran, fechaAbono, observaciones " +
                                   "FROM cabeceras_rma " +
                                   "WHERE rma = '" + rma + "'";
                                mySqlCommand3 = new MySqlCommand(query, mySqlConection3);
                                mySqlDataReader3 = mySqlCommand3.ExecuteReader();

                                if (mySqlDataReader3.HasRows)
                                {
                                    mySqlDataReader3.Read();

                                    if (totalUdSAP != totalUdFisico)
                                    {
                                        hoja.Cells["J" + fila].Value = mySqlDataReader3["observaciones"].ToString();
                                    }
                                        
                                    hoja.Cells["K" + fila].Value = mySqlDataReader3["numAlbaran"].ToString();

                                    try
                                    {
                                        hoja.Cells["L" + fila].Value = mySqlDataReader3["fechaAbono"].ToString().Substring(0, 10);
                                    }
                                    catch (Exception) { }

                                }
                                mySqlDataReader3.Close();

                                if (totalUdSAP != totalUdFisico)
                                {
                                    try
                                    {
                                        if (hoja.Cells["C" + fila].Value.ToString() != "")
                                        {
                                            fila++;
                                        }
                                    }
                                    catch (NullReferenceException) { }
                                    
                                    perfecto = false;

                                    hoja.Cells["C" + fila].Value = cmmf;
                                    hoja.Cells["D" + fila].Value = referencia;
                                    hoja.Cells["F" + fila].Value = totalUdSAP;
                                    hoja.Cells["G" + fila].Value = totalUdFisico;

                                    foreach (String letra in letras_columnas_portugal)
                                    {
                                        if(letra != "A" && letra != "B")
                                        {
                                            hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                            hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                            hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                        }                                        
                                    }
                                }
                            }
                        }
                        mySqlDataReader2.Close();

                        if (perfecto)
                        {
                            foreach (String letra in letras_columnas_portugal)
                            {
                                hoja.Cells[letra + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                hoja.Cells[letra + fila].Style.Fill.BackgroundColor.SetColor(colorLineasPerfectas);

                                hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            }
                        }

                        if(filaInicio != fila)
                        {
                            hoja.Cells["B" + filaInicio + ":B" + fila].Merge = true;
                            hoja.Cells["A" + filaInicio + ":A" + fila].Merge = true;

                            for (int i = filaInicio; i < fila; i++)
                            {
                                hoja.Cells["A" + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                hoja.Cells["B" + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                            }

                            hoja.Cells["A" + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            hoja.Cells["B" + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                        }

                        fila++;
                    }
                }
                mySqlDataReader.Close();

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel de portugal creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelMarketPlace(String whereQuery, String orderQuery)
        {
            int error = 0;
            String[] letras_columnas_marketPlace = { "B", "C", "D", "E", "F", "G", "H", "I", "J", "K" };

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_MarketPlace.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\MarketPlace\\MARKET PLACE " + DateTime.Now.ToString("yyyy") + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];
                hoja.Name = "Registro general MKP Año " + DateTime.Now.ToString("yyyy");

                int fila = 2, filaInicio = 2;
                String rmaAux = "";

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                query = "SELECT cabeceras_rma.fechaEntrega, cabeceras_rma.rma, cabeceras_rma.numAlbaran, linea_test_productos.CMMF, linea_test_productos.referenciaProductoTest, " +
                    "COUNT(*) AS unidades, linea_test_productos.tipoEnvio, linea_test_productos.conclusion, lineas_rma.movChManual, lineas_rma.fechaMovChManual, pallets.nombrePallet " +
                    "FROM cabeceras_rma " +
                    "INNER JOIN linea_test_productos ON cabeceras_rma.rma = linea_test_productos.rma " +
                    "INNER JOIN lineas_rma ON linea_test_productos.idTest_linea = lineas_rma.idLineas_rma " +
                    "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                    "WHERE cabeceras_rma.rma LIKE 'MKPAM%'" + whereQuery + " " + 
                    "GROUP BY linea_test_productos.CMMF, linea_test_productos.rma, linea_test_productos.tipoEnvio, linea_test_productos.conclusion" + orderQuery;
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        if(rmaAux != mySqlDataReader["rma"].ToString())
                        {
                            if(rmaAux != "")
                            {
                                hoja.Cells["B" + filaInicio + ":B" + (fila - 1)].Merge = true;
                                hoja.Cells["C" + filaInicio + ":C" + (fila - 1)].Merge = true;
                                hoja.Cells["J" + filaInicio + ":J" + (fila - 1)].Merge = true;

                                filaInicio = fila;

                                foreach (String letra in letras_columnas_marketPlace)
                                {
                                    hoja.Cells[letra + (fila-1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                }
                            }

                            rmaAux = mySqlDataReader["rma"].ToString();
                        }

                        hoja.Cells["B" + fila].Value = mySqlDataReader["fechaEntrega"].ToString().Substring(0, 10);
                        hoja.Cells["C" + fila].Value = mySqlDataReader["rma"].ToString();
                        hoja.Cells["D" + fila].Value = mySqlDataReader["CMMF"].ToString();
                        hoja.Cells["E" + fila].Value = mySqlDataReader["referenciaProductoTest"].ToString();
                        hoja.Cells["F" + fila].Value = mySqlDataReader["unidades"].ToString();
                        hoja.Cells["G" + fila].Value = mySqlDataReader["tipoEnvio"].ToString();
                        hoja.Cells["J" + fila].Value = mySqlDataReader["numAlbaran"].ToString();

                        if (mySqlDataReader["conclusion"].ToString().Contains("CH"))
                        {
                            hoja.Cells["H" + fila].Value = mySqlDataReader["nombrePallet"].ToString();
                        }
                        
                        hoja.Cells["I" + fila].Value = mySqlDataReader["movChManual"].ToString() + "\n" + mySqlDataReader["fechaMovChManual"].ToString();

                        foreach (String letra in letras_columnas_marketPlace)
                        {

                            hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                            hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                            hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                            hoja.Cells[letra + fila].Style.VerticalAlignment = ExcelVerticalAlignment.Center;

                            if (letra == "B" || letra == "C")
                            {
                                hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            }
                        }

                        fila++;
                    }

                    foreach (String letra in letras_columnas_marketPlace)
                    {
                        hoja.Cells[letra + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                    }
                }
                mySqlDataReader.Close();

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel de Market Place creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

            finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelRouturas(String rma, DataGridView dgvConsultarRoturas)
        {
            int error = 0, cont = 1, diferencia = 0;
            String[] letras_columnas_roturas = { "A", "B", "C", "D", "E", "F", "G" };

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_roturas.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\Roturas\\Roturas_" + rma.Replace("/", "-") + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];
                hoja.Name = "Información roturas general";

                int fila = 4;

                hoja.Cells["C1"].Value = rma;

                foreach (DataGridViewRow row in dgvConsultarRoturas.Rows)
                {
                    if(row.Cells["cmmf_consultarRoturas"].Style.BackColor == Color.Gainsboro)
                    {
                        hoja.Cells["A" + fila].Value = cont;
                        hoja.Cells["B" + fila].Value = row.Cells["cmmf_consultarRoturas"].Value.ToString();
                        hoja.Cells["C" + fila].Value = row.Cells["referencia_consultarRoturas"].Value.ToString();
                        hoja.Cells["D" + fila].Value = row.Cells["descripcion_consultarRoturas"].Value.ToString();
                        hoja.Cells["E" + fila].Value = row.Cells["unidadesAlbaran_consultarRoturas"].Value.ToString();
                        hoja.Cells["F" + fila].Value = row.Cells["unidadesRecibidas_consultarRoturas"].Value.ToString();

                        diferencia = (int.Parse(row.Cells["unidadesRecibidas_consultarRoturas"].Value.ToString()) - int.Parse(row.Cells["unidadesAlbaran_consultarRoturas"].Value.ToString()));
                        hoja.Cells["G" + fila].Value = diferencia;

                        foreach (String letra in letras_columnas_roturas)
                        {

                            hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                            hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                            hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                            hoja.Cells[letra + fila].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                        }

                        hoja.Cells["G" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;

                        if (diferencia == 0)
                        {
                            hoja.Cells["G" + fila].Style.Fill.BackgroundColor.SetColor(Color.PaleGreen);
                        }
                        else if(diferencia > 0)
                        {
                            hoja.Cells["G" + fila].Style.Fill.BackgroundColor.SetColor(Color.Plum);
                        }
                        else
                        {
                            hoja.Cells["G" + fila].Style.Fill.BackgroundColor.SetColor(Color.LightCoral);
                        }

                        fila++; cont++;
                    }
                }

                foreach (String letra in letras_columnas_roturas)
                {
                    hoja.Cells[letra + (fila-1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                }

                Color color = Color.Gainsboro;
                String cmmf = "", referencia = "", descripcion = "";
                hoja = package.Workbook.Worksheets[1];
                hoja.Name = "Información roturas por pallets";
                fila = 4; cont = 1;
                hoja.Cells["C1"].Value = rma;

                foreach (DataGridViewRow row in dgvConsultarRoturas.Rows)
                {
                    if (row.Cells["cmmf_consultarRoturas"].Style.BackColor == Color.Gainsboro)
                    {
                        cmmf = row.Cells["cmmf_consultarRoturas"].Value.ToString();
                        referencia = row.Cells["referencia_consultarRoturas"].Value.ToString();
                        descripcion = row.Cells["descripcion_consultarRoturas"].Value.ToString();

                        if(color == Color.White)
                        {
                            color = Color.Gainsboro;
                        }
                        else
                        {
                            color = Color.White;
                        }
                    }
                    else
                    {
                        hoja.Cells["A" + fila].Value = cont;
                        hoja.Cells["B" + fila].Value = cmmf;
                        hoja.Cells["C" + fila].Value = referencia;
                        hoja.Cells["D" + fila].Value = descripcion;
                        hoja.Cells["E" + fila].Value = row.Cells["unidadesRecibidas_consultarRoturas"].Value.ToString();

                        try
                        {
                            hoja.Cells["F" + fila].Value = row.Cells["palletDestino_consultarRoturas"].Value.ToString();
                        }
                        catch (NullReferenceException) { }

                        foreach (String letra in letras_columnas_roturas)
                        {
                            if(letra != "G")
                            {
                                hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                hoja.Cells[letra + fila].Style.VerticalAlignment = ExcelVerticalAlignment.Center;

                                hoja.Cells[letra + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                hoja.Cells[letra + fila].Style.Fill.BackgroundColor.SetColor(color);
                            }
                        }         

                        fila++; cont++;
                    }                    
                }

                foreach (String letra in letras_columnas_roturas)
                {
                    hoja.Cells[letra + (fila - 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                }

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel de roturas creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaInventario(String fecha)
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            //____________________________________________________________________PROCESO DE CREACIÓN DEL EXCEL DE INVENTARIO__________________________________________________________________
            int error = 0;
            String[] letras_columnas_inventario = { "A", "B", "C", "D", "E", "F", "G", "H" };
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_inventario.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\Inventario\\Inventario_" + fecha + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                query = "SELECT COUNT(*) AS filas FROM inventario_aux";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                int filas = 0;
                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    filas = int.Parse(mySqlDataReader["filas"].ToString());
                }
                mySqlDataReader.Close();

                Progreso progreso = new Progreso(filas, "Generando excel de inventario (Puede tardar unos minutos)");
                progreso.Show();
                ProgressBar pbEstado = progreso.progressBarEstado;

                ExcelWorksheet hojaTotal = package.Workbook.Worksheets[0];
                ExcelWorksheet hojaPallets = package.Workbook.Worksheets[1];
                hojaTotal.Name = "Total artículos";
                hojaPallets.Name = "Artículos detallados por pallets";
                int filaTotal = 4, filaPallets = 2;

                hojaTotal.Cells["B1"].Value = fecha;

                query = "SELECT cmmf, referencia, unidades FROM inventario_aux ORDER BY referencia";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    String cmmf = "", referencia = "";
                    int unidades = 0;

                    while (mySqlDataReader.Read())
                    {
                        referencia = mySqlDataReader["referencia"].ToString();
                        cmmf = mySqlDataReader["cmmf"].ToString();
                        unidades = int.Parse(mySqlDataReader["unidades"].ToString());

                        hojaTotal.Cells["A" + filaTotal].Value = referencia;
                        hojaTotal.Cells["B" + filaTotal].Value = cmmf;
                        hojaTotal.Cells["C" + filaTotal].Value = unidades;

                        filaTotal++;

                        query = "SELECT pallets.nombrePallet, pallets.cerrado, COUNT(*) AS totalUnidadesPallet " +
                            "FROM linea_test_productos " +
                            "INNER JOIN pallets ON linea_test_productos.idPallet = pallets.idPallet " +
                            "INNER JOIN cabecera_camion ON pallets.idCamionSalida = cabecera_camion.idCamion " +
                            "INNER JOIN cabeceras_rma ON linea_test_productos.rma = cabeceras_rma.rma " +
                            "INNER JOIN lineas_rma ON linea_test_productos.idTest_linea = lineas_rma.idLineas_rma " +
                            "WHERE linea_test_productos.CMMF = '" + cmmf + "' AND linea_test_productos.referenciaProductoTest = '" + referencia + "' AND cabecera_camion.cerrado != 'Si' " +
                            "AND pallets.tipoPallet != 'CH' AND (cabeceras_rma.estado = 'Abonado' OR cabeceras_rma.fechaAbono != '0000-00-00') AND lineas_rma.noAbono = '' " +
                            "GROUP BY linea_test_productos.idPallet";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            while (mySqlDataReader2.Read())
                            {
                                hojaPallets.Cells["A" + filaPallets].Value = referencia;
                                hojaPallets.Cells["B" + filaPallets].Value = cmmf;
                                hojaPallets.Cells["C" + filaPallets].Value = int.Parse(mySqlDataReader2["totalUnidadesPallet"].ToString());
                                hojaPallets.Cells["D" + filaPallets].Value = mySqlDataReader2["nombrePallet"].ToString();

                                if (mySqlDataReader2["cerrado"].ToString() == "True")
                                {
                                    hojaPallets.Cells["E" + filaPallets].Value = "Cerrado";
                                }
                                else
                                {
                                    hojaPallets.Cells["E" + filaPallets].Value = "En formación";
                                }

                                filaPallets++;
                            }
                        }
                        mySqlDataReader2.Close();

                        query = "SELECT pallets.nombrePallet, pallets.cerrado, COUNT(*) AS totalUnidadesPallet " +
                            "FROM mercancia_parcel " +
                            "INNER JOIN pallets ON mercancia_parcel.idPallet = pallets.idPallet " +
                            "INNER JOIN cabecera_camion ON pallets.idCamionSalida = cabecera_camion.idCamion " +
                            "INNER JOIN cabecera_parcel ON mercancia_parcel.rma = cabecera_parcel.numSitelicon " +
                            "WHERE mercancia_parcel.cmmf = '" + cmmf + "' AND mercancia_parcel.referencia = '" + referencia + "' AND cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH' AND cabecera_parcel.abonado = 'Si' " +
                            "GROUP BY mercancia_parcel.idPallet";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            while (mySqlDataReader2.Read())
                            {
                                hojaPallets.Cells["A" + filaPallets].Value = referencia;
                                hojaPallets.Cells["B" + filaPallets].Value = cmmf;
                                hojaPallets.Cells["C" + filaPallets].Value = int.Parse(mySqlDataReader2["totalUnidadesPallet"].ToString());
                                hojaPallets.Cells["D" + filaPallets].Value = mySqlDataReader2["nombrePallet"].ToString();

                                if (mySqlDataReader2["cerrado"].ToString() == "True")
                                {
                                    hojaPallets.Cells["E" + filaPallets].Value = "Cerrado";
                                }
                                else
                                {
                                    hojaPallets.Cells["E" + filaPallets].Value = "En formación";
                                }

                                filaPallets++;
                            }
                        }
                        mySqlDataReader2.Close();

                        query = "SELECT pallets.nombrePallet, pallets.cerrado, COUNT(*) AS totalUnidadesPallet " +
                            "FROM lineas_acer " +
                            "INNER JOIN pallets ON lineas_acer.palletDestino = pallets.idPallet " +
                            "INNER JOIN cabecera_camion ON pallets.idCamionSalida = cabecera_camion.idCamion " +
                            "INNER JOIN cabeceras_acer ON lineas_acer.rma = cabeceras_acer.rma " +
                            "WHERE lineas_acer.referencia = '" + referencia + "' AND cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH' AND cabeceras_acer.fechaAbono > '1111-11-11' " +
                            "GROUP BY lineas_acer.palletDestino";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            while (mySqlDataReader2.Read())
                            {
                                hojaPallets.Cells["A" + filaPallets].Value = referencia;
                                hojaPallets.Cells["B" + filaPallets].Value = cmmf;
                                hojaPallets.Cells["C" + filaPallets].Value = int.Parse(mySqlDataReader2["totalUnidadesPallet"].ToString());
                                hojaPallets.Cells["D" + filaPallets].Value = mySqlDataReader2["nombrePallet"].ToString();

                                if (mySqlDataReader2["cerrado"].ToString() == "True")
                                {
                                    hojaPallets.Cells["E" + filaPallets].Value = "Cerrado";
                                }
                                else
                                {
                                    hojaPallets.Cells["E" + filaPallets].Value = "En formación";
                                }

                                filaPallets++;
                            }
                        }
                        mySqlDataReader2.Close();

                        query = "SELECT pallets.nombrePallet, pallets.cerrado, COUNT(*) AS totalUnidadesPallet " +
                            "FROM lineas_roturas " +
                            "INNER JOIN pallets ON lineas_roturas.palletDestino = pallets.idPallet " +
                            "INNER JOIN cabecera_camion ON pallets.idCamionSalida = cabecera_camion.idCamion " +
                            "INNER JOIN cabeceras_roturas ON lineas_roturas.rma = cabeceras_roturas.rma " +
                            "WHERE lineas_roturas.cmmf = '" + cmmf + "' AND lineas_roturas.referencia = '" + referencia + "' AND cabecera_camion.cerrado != 'Si' AND pallets.tipoPallet != 'CH' AND cabeceras_roturas.fechaAbono > '1111-11-11' " +
                            "GROUP BY lineas_roturas.palletDestino";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            while (mySqlDataReader2.Read())
                            {
                                hojaPallets.Cells["A" + filaPallets].Value = referencia;
                                hojaPallets.Cells["B" + filaPallets].Value = cmmf;
                                hojaPallets.Cells["C" + filaPallets].Value = int.Parse(mySqlDataReader2["totalUnidadesPallet"].ToString());
                                hojaPallets.Cells["D" + filaPallets].Value = mySqlDataReader2["nombrePallet"].ToString();

                                if(mySqlDataReader2["cerrado"].ToString() == "True")
                                {
                                    hojaPallets.Cells["E" + filaPallets].Value = "Cerrado";
                                }
                                else
                                {
                                    hojaPallets.Cells["E" + filaPallets].Value = "En formación";
                                }
                                

                                filaPallets++;
                            }
                        }
                        mySqlDataReader2.Close();

                        pbEstado.Increment(1);
                    }
                }
                mySqlDataReader.Close();
                
                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                progreso.Close();

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
                if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

                MessageBox.Show("Excel de inventario creado correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelStatusSAP()
        {
            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

            //____________________________________________________________________PROCESO DE CREACIÓN DEL EXCEL DE INVENTARIO__________________________________________________________________
            int error = 0;
            String[] letras_columnas = { "A", "B", "C", "D" };
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_statusSAP.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\StatusSAP\\StatusSAP_" + DateTime.Now.ToString("dd-MM-yyyy") + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                query = "SELECT COUNT(*) AS filas FROM ref_cmmf_fam WHERE estadoSAP != ''";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                int filas = 0;
                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    filas = int.Parse(mySqlDataReader["filas"].ToString());
                }
                mySqlDataReader.Close();

                Progreso progreso = new Progreso(filas, "Generando excel de status SAP (Puede tardar unos minutos)");
                progreso.Show();
                ProgressBar pbEstado = progreso.progressBarEstado;

                ExcelWorksheet hoja = package.Workbook.Worksheets[0];
                hoja.Name = "Status artículos";
                int fila = 4, cont = 1;

                hoja.Cells["B1"].Value = DateTime.Now.ToString();

                query = "SELECT cmmf, referenciaProducto, estadoSAP FROM ref_cmmf_fam WHERE estadoSAP != '' ORDER BY cmmf ASC";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    String cmmf = "", referencia = "", estadoSAP = "";
                    while (mySqlDataReader.Read())
                    {
                        referencia = mySqlDataReader["referenciaProducto"].ToString();
                        cmmf = mySqlDataReader["cmmf"].ToString();
                        estadoSAP = mySqlDataReader["estadoSAP"].ToString();

                        hoja.Cells["A" + fila].Value = cont;
                        hoja.Cells["B" + fila].Value = cmmf;
                        hoja.Cells["C" + fila].Value = referencia;
                        hoja.Cells["D" + fila].Value = estadoSAP;

                        foreach (String letra in letras_columnas)
                        {
                            hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                            hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                            hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                        }

                        fila++; cont++;
                        pbEstado.Increment(1);
                    }
                }
                mySqlDataReader.Close();

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                progreso.Close();

                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

                MessageBox.Show("Excel de status SAP creado correctamente.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

            finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelDescatalogadosAbonados(String fechaDesde, String fechaHasta, Panel pnlFacturarMes, EspecificacionFamilia especificacionFamilia, String campo)
        {
            especificacionFamilia.Cursor = Cursors.WaitCursor;

            int error = 0;
            String[] letras_columnas = { "A", "B", "C", "D", "E", "F", "G" };

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_descatalogadosAbonados.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\DescatalogadosEnAbonados\\DescatalogadosAbonados_" + fechaDesde + "_" + fechaHasta + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];
                hoja.Name = "Descatalogados en abonados";

                for(int i=0; i<2; i++)
                {
                    if(i == 0)
                    {
                        query = "SELECT rma, numAlbaran, fechaAbono " +
                    "FROM cabeceras_rma " +
                    "WHERE cabeceras_rma.numAlbaran != '' AND cabeceras_rma." + campo + " >= '" + fechaDesde + "' AND " + "cabeceras_rma." + campo + " <= '" + fechaHasta + "'";
                    }
                    else
                    {
                        if (campo == "fechaEntrega")
                        {
                            campo = "fecha";
                        }

                        query = "SELECT rma, numAbono AS numAlbaran, fechaAbono " +
                            "FROM entradas " +
                            "WHERE numAbono != '' AND " + campo + " >= '" + fechaDesde + "' AND " + campo + " <= '" + fechaHasta + "'";
                    }

                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    int fila = 4;

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read())
                        {
                            query = "SELECT linea_test_productos.idTest_linea, linea_test_productos.CMMF, linea_test_productos.referenciaProductoTest, linea_test_productos.rma, ref_cmmf_fam.estadoSAP " +
                                "FROM linea_test_productos " +
                                "INNER JOIN ref_cmmf_fam ON linea_test_productos.CMMF = ref_cmmf_fam.cmmf " +
                                "WHERE ref_cmmf_fam.estadoSAP != '' AND rma = '" + mySqlDataReader["rma"].ToString() + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                while (mySqlDataReader2.Read())
                                {
                                    hoja.Cells["A" + fila].Value = mySqlDataReader2["idTest_linea"].ToString();
                                    hoja.Cells["B" + fila].Value = mySqlDataReader2["CMMF"].ToString();
                                    hoja.Cells["C" + fila].Value = mySqlDataReader2["referenciaProductoTest"].ToString();
                                    hoja.Cells["D" + fila].Value = mySqlDataReader["rma"].ToString();
                                    hoja.Cells["E" + fila].Value = mySqlDataReader["numAlbaran"].ToString();
                                    hoja.Cells["F" + fila].Value = mySqlDataReader["fechaAbono"].ToString();
                                    hoja.Cells["G" + fila].Value = mySqlDataReader2["estadoSAP"].ToString();

                                    foreach (String letra in letras_columnas)
                                    {
                                        hoja.Cells[letra + fila].Style.Font.Size = 10;

                                        hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                        hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                        hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                        hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                                    }
                                    fila++;
                                }
                            }
                            mySqlDataReader2.Close();
                        }
                    }
                    mySqlDataReader.Close();
                }

                especificacionFamilia.Cursor = Cursors.Default;

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                especificacionFamilia.Close();

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            if (mySqlConection2 != null) { connection.desconectar_mysql(mySqlConection2); mySqlConection2 = null; }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }

        public void generaExcelProduccion(String fecha, String fechaInglesa, EspecificacionFamilia especificacionFamilia, String idUser, String user)
        {
            especificacionFamilia.Cursor = Cursors.WaitCursor;

            int error = 0;
            List<User> userList = new List<User>();
            String[] letras_columnas = { "A", "B", "C", "D", "E", "F", "G", "H", "I", "J" };
            System.Drawing.Color colFromHex = System.Drawing.ColorTranslator.FromHtml("#2F75B5");

            if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }
            if (mySqlConection2 == null) { mySqlConection2 = connection.conectar_mysql(); }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package;

            String path = Directory.GetCurrentDirectory();
            string ruta = path + "\\Resources\\plantillas\\plantilla_produccion.xlsx";
            string ruta_excel = path + "\\Resources\\informes\\Produccion\\Produccion_" + fecha.Replace("/", "_") + ".xlsx";

            try
            {
                File.Copy(ruta, ruta_excel, true);
            }
            catch (IOException)
            {
                error = 1; goto finGeneraExcel;
            }

            if(idUser == "-1")
            {
                query = "SELECT idUser, username FROM usuarios";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        User newUser = new User();

                        newUser.IdUser = int.Parse(mySqlDataReader["idUser"].ToString());
                        newUser.Username = mySqlDataReader["username"].ToString();

                        userList.Add(newUser);
                    }
                }
                mySqlDataReader.Close();
            }
            else
            {
                User newUser = new User();

                newUser.IdUser = int.Parse(idUser);
                newUser.Username = user;

                userList.Add(newUser);
            }

            using (package = new ExcelPackage(new FileInfo(ruta_excel)))
            {
                ExcelWorksheet hoja = package.Workbook.Worksheets[0];
                hoja.Name = "Producción";

                int fila = 1, cont;

                foreach(User userAux in userList)
                {
                    TimeSpan tiempoTardadoTotal = TimeSpan.Zero;

                    cont = 0;

                    //Imprimimos y damos estilo a las celdas con la información de la fecha y el usuario
                    hoja.Cells["A" + fila].Value = "FECHA PRODUCCIÓN:";
                    hoja.Cells["A" + fila].Style.Font.Size = 12;
                    hoja.Cells["A" + fila].Style.Border.Top.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["A" + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["A" + fila].Style.Border.Right.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["A" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    hoja.Cells["A" + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    hoja.Cells["A" + fila].Style.Fill.BackgroundColor.SetColor(colFromHex);
                    hoja.Cells["A" + fila].Style.Font.Color.SetColor(Color.White);
                    hoja.Cells["A" + fila].Style.Font.Bold = true;

                    hoja.Cells["A" + (fila + 1)].Value = "USUARIO:";
                    hoja.Cells["A" + (fila + 1)].Style.Font.Size = 12;
                    hoja.Cells["A" + (fila + 1)].Style.Border.Top.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["A" + (fila + 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["A" + (fila + 1)].Style.Border.Right.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["A" + (fila + 1)].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    hoja.Cells["A" + (fila + 1)].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    hoja.Cells["A" + (fila + 1)].Style.Fill.BackgroundColor.SetColor(colFromHex);
                    hoja.Cells["A" + (fila + 1)].Style.Font.Color.SetColor(Color.White);
                    hoja.Cells["A" + (fila + 1)].Style.Font.Bold = true;

                    hoja.Cells["B" + fila].Value = fecha;
                    hoja.Cells["B" + fila].Style.Font.Size = 12;
                    hoja.Cells["B" + fila].Style.Border.Top.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["B" + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["B" + fila].Style.Border.Right.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["B" + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                    hoja.Cells["B" + (fila + 1)].Value = userAux.IdUser + ". " + userAux.Username;
                    hoja.Cells["B" + (fila + 1)].Style.Font.Size = 12;
                    hoja.Cells["B" + (fila + 1)].Style.Border.Top.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["B" + (fila + 1)].Style.Border.Bottom.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["B" + (fila + 1)].Style.Border.Right.Style = ExcelBorderStyle.Thick;
                    hoja.Cells["B" + (fila + 1)].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                    fila += 3;

                    //Imprimimos la cabecera de la tabla
                    hoja.Cells["A" + fila].Value = "Hora inicio";
                    hoja.Cells["B" + fila].Value = "Hora final";
                    hoja.Cells["F" + fila].Value = "ID";
                    hoja.Cells["G" + fila].Value = "RMA";
                    hoja.Cells["H" + fila].Value = "Motivo pedido";
                    hoja.Cells["I" + fila].Value = "Cliente";
                    hoja.Cells["E" + fila].Value = "Destino";
                    hoja.Cells["D" + fila].Value = "Referencia";
                    hoja.Cells["J" + fila].Value = "Familia";
                    hoja.Cells["C" + fila].Value = "Tiempo tardado";

                    foreach (String letra in letras_columnas)
                    {
                        hoja.Cells[letra + fila].Style.Font.Size = 12;

                        hoja.Cells[letra + fila].Style.Border.Top.Style = ExcelBorderStyle.Thick;
                        hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thick;
                        hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thick;
                        hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                        hoja.Cells[letra + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                        hoja.Cells[letra + fila].Style.Fill.BackgroundColor.SetColor(colFromHex);

                        hoja.Cells[letra + fila].Style.Font.Color.SetColor(Color.White);
                    }

                    hoja.Cells["I" + fila].Value = cont;

                    fila++;

                    query = "SELECT linea_test_productos.idTest_linea, linea_test_productos.referenciaProductoTest, linea_test_productos.rma, linea_test_productos.conclusion, " +
                        "familias.nombreFamilia, linea_test_productos.horaTest, linea_test_productos.tiempoTardado, linea_test_productos.horaInicioTest " +
                        "FROM linea_test_productos " +
                        "INNER JOIN familias ON linea_test_productos.idFamilia = familias.idFamilia " +
                        "WHERE idUser = '" + userAux.IdUser + "' AND diaTest = '" + fecha + "' AND idPallet != '1' " +
                        "ORDER BY horaInicioTest ASC";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        //Recorremos las líneas encontradas
                        while (mySqlDataReader.Read())
                        {
                            query = "SELECT moPed, idCliente FROM cabeceras_rma WHERE rma = '" + mySqlDataReader["rma"].ToString() + "'";
                            mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                            mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                            if (mySqlDataReader2.HasRows)
                            {
                                mySqlDataReader2.Read();

                                hoja.Cells["H" + fila].Value = mySqlDataReader2["moPed"].ToString();

                                query = "SELECT nombre FROM clientes WHERE idCliente = '" + mySqlDataReader2["idCliente"].ToString() + "'";

                                mySqlDataReader2.Close();
                                mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                                mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                                if (mySqlDataReader2.HasRows)
                                {
                                    mySqlDataReader2.Read();

                                    hoja.Cells["I" + fila].Value = mySqlDataReader2["nombre"].ToString();
                                }
                                mySqlDataReader2.Close();
                            }
                            else
                            {
                                mySqlDataReader2.Close();
                            }

                            hoja.Cells["A" + fila].Value = mySqlDataReader["horaInicioTest"].ToString();
                            hoja.Cells["B" + fila].Value = mySqlDataReader["horaTest"].ToString();
                            hoja.Cells["F" + fila].Value = mySqlDataReader["idTest_linea"].ToString();
                            hoja.Cells["G" + fila].Value = mySqlDataReader["rma"].ToString();
                            hoja.Cells["E" + fila].Value = mySqlDataReader["conclusion"].ToString();
                            hoja.Cells["D" + fila].Value = mySqlDataReader["referenciaProductoTest"].ToString();
                            hoja.Cells["J" + fila].Value = mySqlDataReader["nombreFamilia"].ToString();
                            hoja.Cells["C" + fila].Value = mySqlDataReader["tiempoTardado"].ToString();

                            foreach (String letra in letras_columnas)
                            {
                                hoja.Cells[letra + fila].Style.Font.Size = 10;

                                hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                            }
                            fila++;
                            cont++;
                        }

                        //Tiempo total test normal
                        query = "SELECT SEC_TO_TIME(SUM(TIME_TO_SEC(tiempoTardado))) AS totalTiempo FROM linea_test_productos " +
                                "WHERE idUser = '" + userAux.IdUser + "' AND diaTest = '" + fecha + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            tiempoTardadoTotal += TimeSpan.Parse(mySqlDataReader2["totalTiempo"].ToString());
                        }
                        mySqlDataReader2.Close();

                        hoja.Cells["A" + fila].Value = "TOTAL";
                        hoja.Cells["C" + fila].Value = tiempoTardadoTotal.ToString();

                        hoja.Cells["A" + fila].Style.Border.Left.Style = ExcelBorderStyle.Thick;
                        hoja.Cells["J" + fila].Style.Border.Right.Style = ExcelBorderStyle.Thick;

                        foreach (String letra in letras_columnas)
                        {
                            hoja.Cells[letra + fila].Style.Font.Size = 12;

                            hoja.Cells[letra + fila].Style.Border.Top.Style = ExcelBorderStyle.Thick;
                            hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thick;
                            hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                            hoja.Cells[letra + fila].Style.Fill.PatternType = ExcelFillStyle.Solid;
                            hoja.Cells[letra + fila].Style.Fill.BackgroundColor.SetColor(colFromHex);

                            hoja.Cells[letra + fila].Style.Font.Color.SetColor(Color.White);
                            hoja.Cells[letra + fila].Style.Font.Bold = true;
                        }

                        hoja.Cells["D" + fila].Value = cont;

                        fila += 3;
                    }
                    mySqlDataReader.Close();

                    //Limpieza test
                    query = "SELECT linea_test_productos.idTest_linea, linea_test_productos.referenciaProductoTest, linea_test_productos.rma, linea_test_productos.conclusionFinal, " +
                        "familias.nombreFamilia, linea_test_productos.horaFinLimpieza, linea_test_productos.tiempoTardadoLimpieza, linea_test_productos.horaInicioLimpieza " +
                        "FROM linea_test_productos " +
                        "INNER JOIN familias ON linea_test_productos.idFamilia = familias.idFamilia " +
                        "WHERE idUserLimpieza = '" + userAux.IdUser + "' AND fechaLimpieza = '" + fechaInglesa + "' AND idPallet != '1' " +
                        "ORDER BY horaInicioLimpieza ASC";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        while (mySqlDataReader2.Read())
                        {
                            hoja.Cells["A" + fila].Value = mySqlDataReader2["horaInicioLimpieza"].ToString();
                            hoja.Cells["B" + fila].Value = mySqlDataReader2["horaFinLimpieza"].ToString();
                            hoja.Cells["F" + fila].Value = mySqlDataReader2["idTest_linea"].ToString();
                            hoja.Cells["G" + fila].Value = mySqlDataReader2["rma"].ToString();
                            hoja.Cells["E" + fila].Value = mySqlDataReader2["conclusionFinal"].ToString();
                            hoja.Cells["D" + fila].Value = mySqlDataReader2["referenciaProductoTest"].ToString();
                            hoja.Cells["J" + fila].Value = mySqlDataReader2["nombreFamilia"].ToString();
                            hoja.Cells["C" + fila].Value = mySqlDataReader2["tiempoTardadoLimpieza"].ToString();

                            foreach (String letra in letras_columnas)
                            {
                                hoja.Cells[letra + fila].Style.Font.Size = 10;

                                hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                            }
                            fila++;
                            cont++;
                        }

                        mySqlDataReader2.Close();

                        query = "SELECT SEC_TO_TIME(SUM(TIME_TO_SEC(tiempoTardadoLimpieza))) AS totalTiempo FROM linea_test_productos " +
                            "WHERE idUserLimpieza = '" + userAux.IdUser + "' AND fechaLimpieza = '" + fechaInglesa + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            tiempoTardadoTotal += TimeSpan.Parse(mySqlDataReader2["totalTiempo"].ToString());
                        }
                        mySqlDataReader2.Close();
                    }
                    else
                    {
                        mySqlDataReader2.Close();
                    }

                    //Limpieza parcel
                    query = "SELECT mercancia_parcel.idProducto, mercancia_parcel.referencia, mercancia_parcel.rma, mercancia_parcel.destinoFinal, " +
                        "mercancia_parcel.horaFinLimpieza, mercancia_parcel.tiempoTardadoLimpieza, mercancia_parcel.horaInicioLimpieza " +
                        "FROM mercancia_parcel " +
                        "WHERE idUserLimpieza = '" + userAux.IdUser + "' AND fechaLimpieza = '" + fechaInglesa + "' AND idPallet != '1' " +
                        "ORDER BY horaInicioLimpieza ASC";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        while (mySqlDataReader2.Read())
                        {
                            hoja.Cells["A" + fila].Value = mySqlDataReader2["horaInicioLimpieza"].ToString();
                            hoja.Cells["B" + fila].Value = mySqlDataReader2["horaFinLimpieza"].ToString();
                            hoja.Cells["F" + fila].Value = mySqlDataReader2["idProducto"].ToString();
                            hoja.Cells["G" + fila].Value = mySqlDataReader2["rma"].ToString();
                            hoja.Cells["E" + fila].Value = mySqlDataReader2["destinoFinal"].ToString();
                            hoja.Cells["D" + fila].Value = mySqlDataReader2["referencia"].ToString();
                            hoja.Cells["J" + fila].Value = "";
                            hoja.Cells["C" + fila].Value = mySqlDataReader2["tiempoTardadoLimpieza"].ToString();

                            foreach (String letra in letras_columnas)
                            {
                                hoja.Cells[letra + fila].Style.Font.Size = 10;

                                hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                            }
                            fila++;
                            cont++;
                        }
                        mySqlDataReader2.Close();

                        query = "SELECT SEC_TO_TIME(SUM(TIME_TO_SEC(tiempoTardadoLimpieza))) AS totalTiempo FROM mercancia_parcel " +
                            "WHERE idUserLimpieza = '" + userAux.IdUser + "' AND fechaLimpieza = '" + fechaInglesa + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            tiempoTardadoTotal += TimeSpan.Parse(mySqlDataReader2["totalTiempo"].ToString());
                        }
                        mySqlDataReader2.Close();
                    }
                    else
                    {
                        mySqlDataReader2.Close();
                    }

                    //Limpieza roturas
                    query = "SELECT lineas_roturas.idLineasRoturas, lineas_roturas.referencia, lineas_roturas.rma, lineas_roturas.destinoLimpieza, " +
                        "lineas_roturas.horaFinLimpieza, lineas_roturas.tiempoTardadoLimpieza, lineas_roturas.horaInicioLimpieza " +
                        "FROM lineas_roturas " +
                        "WHERE idUserLimpieza = '" + userAux.IdUser + "' AND fechaLimpieza = '" + fechaInglesa + "' AND palletDestino != '1' " +
                        "ORDER BY horaInicioLimpieza ASC";
                    mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                    mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                    if (mySqlDataReader2.HasRows)
                    {
                        while (mySqlDataReader2.Read())
                        {
                            hoja.Cells["A" + fila].Value = mySqlDataReader2["horaInicioLimpieza"].ToString();
                            hoja.Cells["B" + fila].Value = mySqlDataReader2["horaFinLimpieza"].ToString();
                            hoja.Cells["F" + fila].Value = mySqlDataReader2["idLineasRoturas"].ToString();
                            hoja.Cells["G" + fila].Value = mySqlDataReader2["rma"].ToString();
                            hoja.Cells["E" + fila].Value = mySqlDataReader2["destinoLimpieza"].ToString();
                            hoja.Cells["D" + fila].Value = mySqlDataReader2["referencia"].ToString();
                            hoja.Cells["J" + fila].Value = "";
                            hoja.Cells["C" + fila].Value = mySqlDataReader2["tiempoTardadoLimpieza"].ToString();

                            foreach (String letra in letras_columnas)
                            {
                                hoja.Cells[letra + fila].Style.Font.Size = 10;

                                hoja.Cells[letra + fila].Style.Border.Right.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                hoja.Cells[letra + fila].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                            }
                            fila++;
                            cont++;
                        }
                        mySqlDataReader2.Close();

                        query = "SELECT SEC_TO_TIME(SUM(TIME_TO_SEC(tiempoTardadoLimpieza))) AS totalTiempo FROM lineas_roturas " +
                            "WHERE idUserLimpieza = '" + userAux.IdUser + "' AND fechaLimpieza = '" + fechaInglesa + "'";
                        mySqlCommand2 = new MySqlCommand(query, mySqlConection2);
                        mySqlDataReader2 = mySqlCommand2.ExecuteReader();

                        if (mySqlDataReader2.HasRows)
                        {
                            mySqlDataReader2.Read();

                            tiempoTardadoTotal += TimeSpan.Parse(mySqlDataReader2["totalTiempo"].ToString());
                        }
                        mySqlDataReader2.Close();
                    }
                    else
                    {
                        mySqlDataReader2.Close();
                    }
                }  

                especificacionFamilia.Cursor = Cursors.Default;

                Stream stream = File.Create(ruta_excel);
                package.SaveAs(stream);
                stream.Close();

                MessageBox.Show("Excel creado correctamente.",
                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                especificacionFamilia.Close();

                Process process = new Process();
                process.StartInfo.FileName = ruta_excel;
                process.Start();
            }

            if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

        finGeneraExcel:
            switch (error)
            {
                case 1:
                    especificacionFamilia.Cursor = Cursors.Default;
                    MessageBox.Show("El excel final se encuentra en uso, por favor cierrelo primero.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
        }
    }
}
