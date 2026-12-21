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
    public partial class AbrirArchivo : Form
    {
       
        private int idUsuario, tipo;
        private TextBox tbNumCamion;
        private DateTimePicker dtpFechaCamion;
        private ComboBox cmbEmpresaTransporte;
       
        
        //Tipo = 1: Información hojas de ruta, documentación (Corte Inglés, Acer Computers, etc.)
        //Tipo = 2: Actualización de destinos por CMMF.
        public AbrirArchivo(int idUsuario, int tipo, TextBox tbNumCamion, DateTimePicker dtpFechaCamion, ComboBox cmbEmpresaTransporte)
        {
            this.idUsuario = idUsuario;
            this.tipo = tipo;
            this.tbNumCamion = tbNumCamion;
            this.dtpFechaCamion = dtpFechaCamion;
            this.cmbEmpresaTransporte = cmbEmpresaTransporte;

            InitializeComponent();
        }
        
        private void btnAbrirArchivo_Click(object sender, EventArgs e)
        {
            if(openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                tbNombreArchivo.Text = openFileDialog1.FileName;
            }
        }

        private void btnConfirmarAbrirArchivo_Click(object sender, EventArgs e)
        {
            if(tipo == 1)
            {
                Boolean correcto = false;

                if (tbNombreArchivo.Text == "")
                {
                    MessageBox.Show("Es necesario seleccionar un archivo para importar.",
                                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else if (tbNombreArchivo.Text.ToLower().Contains("roturas"))
                {
                    if(cmbEmpresaTransporte.Text != "Roturas")
                    {
                        MessageBox.Show("Se está intentando cargar un Excel de roturas pero no se ha seleccionado ningún camión de roturas.\n\nPor favor, seleccione previamente el camión de roturas",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                        this.Close();
                    }
                    else
                    {
                        correcto = true;
                    }
                }
                else if (tbNombreArchivo.Text.ToLower().Contains("dtc"))
                {
                    if (cmbEmpresaTransporte.Text != "DTC")
                    {
                        MessageBox.Show("Se está intentando cargar un Excel de DTC pero no se ha seleccionado ningún camión de DTC.\n\nPor favor, seleccione previamente el camión de DTC",
                                           "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                        this.Close();
                    }
                    else
                    {
                        correcto = true;
                    }
                }
                else
                {
                    MySqlConnection mySqlConnection = null;
                    Connection connection = new Connection();
                    if (mySqlConnection == null) { mySqlConnection = connection.conectar_mysql(); }

                    String query = "SELECT nombreDocumento FROM tipo_documentos";
                    MySqlCommand mySqlCommand = new MySqlCommand(query, mySqlConnection);
                    MySqlDataReader mySqlDataReader = mySqlCommand.ExecuteReader();

                    if (mySqlDataReader.HasRows)
                    {
                        while (mySqlDataReader.Read() && !correcto)
                        {
                            if (tbNombreArchivo.Text.ToLower().Contains(mySqlDataReader["nombreDocumento"].ToString()))
                            {
                                correcto = true;
                            }
                        }
                    }
                    mySqlDataReader.Close();

                    if (mySqlConnection != null) { connection.desconectar_mysql(mySqlConnection); mySqlConnection = null; }
                }


                if (correcto)
                {
                    this.Cursor = Cursors.WaitCursor;
                    int error = 0;
                    ReadExcel readExcel = new ReadExcel(tbNombreArchivo.Text, idUsuario, error, tbNumCamion, dtpFechaCamion, cmbEmpresaTransporte);

                    if (error == 0)
                    {
                        this.Close();
                    }
                }
                else
                {
                    MessageBox.Show("El archivo seleccionado no se trata de ninguno de los archivos posibles.",
                                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                ReadExcel readExcel = new ReadExcel(tbNombreArchivo.Text);
                this.Close();
            }
        }
    }
}
