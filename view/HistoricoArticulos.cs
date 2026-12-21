using Gestor_Monal.controller;
using MySql.Data.MySqlClient;
using System;
using System.Drawing;
using System.Windows.Forms;

namespace Gestor_Monal.view
{
    public partial class HistoricoArticulos : Form
    {
        //Variables de conexion.
        private MySqlConnection mySqlConection = null;
        private Connection connection = new Connection();
        private MySqlCommand mySqlCommand;
        private MySqlDataReader mySqlDataReader;

        private int idUsuario;

        public HistoricoArticulos(int idUsuario)
        {
            this.idUsuario = idUsuario;
            InitializeComponent();
            cargaHistorico();

            pnlHistoricoArticulos.Visible = true;
            pnlPreguntas.Visible = false;

            this.Text = "Historico de artículos";
        }

        public HistoricoArticulos(int idUsuario, int i)
        {
            this.idUsuario = idUsuario;
            InitializeComponent();
            cargaPreguntas();

            pnlHistoricoArticulos.Visible = false;
            pnlPreguntas.Visible = true;

            this.Text = "Preguntas frecuentes";
        }

        public void cargaHistorico()
        {
            try
            {
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                DateTime today = DateTime.Today;
                String fechaHoy = today.ToString("dd/MM/yyyy");
                tbFecha.Text = fechaHoy;

                String query = "SELECT username FROM usuarios WHERE idUser = '" + idUsuario + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();
                    String username = mySqlDataReader["username"].ToString();
                    tbUsuario.Text = idUsuario + ". " + username;
                }
                mySqlDataReader.Close();

                query = "SELECT hora, CH, C, PNT, PBT, PA, PPA, ST, IST, noSeb, reintegrado FROM historial_articulos_hora " +
                    "WHERE idUsuario = '" + idUsuario + "' AND fecha = '" + fechaHoy + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    int totalCh = 0, totalC = 0, totalPnt = 0, totalPbt = 0, totalPa = 0, totalPpa = 0, totalSt = 0, totalIst = 0, totalNoSeb = 0, totalReintegrado = 0;
                    int index = 0;
                    String hora = "";
                    mySqlDataReader.Read();

                    for (int i = 6; i < 19; i++)
                    {
                        String[] horas = mySqlDataReader["hora"].ToString().Split(':');
                        /*if (int.Parse(horas[0]) < 7){
                            horas[0] = (int.Parse(horas[0]) + 12).ToString();
                        }*/
                        if (int.Parse(horas[0]) != i)
                        {
                            hora = i.ToString() + ":00";
                            index = dgvHistoricoArticulos.Rows.Add();
                            dgvHistoricoArticulos.Rows[index].Cells["hora_historicoArt"].Value = hora;
                            dgvHistoricoArticulos.Rows[index].Cells["ch_historicoArt"].Value = 0;
                            dgvHistoricoArticulos.Rows[index].Cells["c_historicoArt"].Value = 0;
                            dgvHistoricoArticulos.Rows[index].Cells["pnt_historicoArt"].Value = 0;
                            dgvHistoricoArticulos.Rows[index].Cells["pbt_historicoArt"].Value = 0;
                            dgvHistoricoArticulos.Rows[index].Cells["pa_historicoArt"].Value = 0;
                            dgvHistoricoArticulos.Rows[index].Cells["ppa_historicoArt"].Value = 0;
                            dgvHistoricoArticulos.Rows[index].Cells["st_historicoArt"].Value = 0;
                            dgvHistoricoArticulos.Rows[index].Cells["ist_historicoArt"].Value = 0;
                            dgvHistoricoArticulos.Rows[index].Cells["noSeb_historicoArt"].Value = 0;
                            dgvHistoricoArticulos.Rows[index].Cells["reintegrado_historicoArt"].Value = 0;
                            dgvHistoricoArticulos.Rows[index].Cells["totalLinea_historicoArt"].Value = 0;

                            pintarFila(index);
                        }
                        else
                        {
                            hora = mySqlDataReader["hora"].ToString();
                            int ch = int.Parse(mySqlDataReader["CH"].ToString());
                            int c = int.Parse(mySqlDataReader["C"].ToString());
                            int pnt = int.Parse(mySqlDataReader["PNT"].ToString());
                            int pbt = int.Parse(mySqlDataReader["PBT"].ToString());
                            int pa = int.Parse(mySqlDataReader["PA"].ToString());
                            int ppa = int.Parse(mySqlDataReader["PPA"].ToString());
                            int st = int.Parse(mySqlDataReader["ST"].ToString());
                            int ist = int.Parse(mySqlDataReader["IST"].ToString());
                            int noSeb = int.Parse(mySqlDataReader["noSeb"].ToString());
                            int reintegrado = int.Parse(mySqlDataReader["reintegrado"].ToString());

                            index = dgvHistoricoArticulos.Rows.Add();

                            dgvHistoricoArticulos.Rows[index].Cells["hora_historicoArt"].Value = hora;
                            dgvHistoricoArticulos.Rows[index].Cells["ch_historicoArt"].Value = ch;
                            dgvHistoricoArticulos.Rows[index].Cells["c_historicoArt"].Value = c;
                            dgvHistoricoArticulos.Rows[index].Cells["pnt_historicoArt"].Value = pnt;
                            dgvHistoricoArticulos.Rows[index].Cells["pbt_historicoArt"].Value = pbt;
                            dgvHistoricoArticulos.Rows[index].Cells["pa_historicoArt"].Value = pa;
                            dgvHistoricoArticulos.Rows[index].Cells["ppa_historicoArt"].Value = ppa;
                            dgvHistoricoArticulos.Rows[index].Cells["st_historicoArt"].Value = st;
                            dgvHistoricoArticulos.Rows[index].Cells["ist_historicoArt"].Value = ist;
                            dgvHistoricoArticulos.Rows[index].Cells["noSeb_historicoArt"].Value = noSeb;
                            dgvHistoricoArticulos.Rows[index].Cells["reintegrado_historicoArt"].Value = reintegrado;
                            dgvHistoricoArticulos.Rows[index].Cells["totalLinea_historicoArt"].Value = (ch + c + pnt + pbt + pa + ppa + st + ist+ noSeb);

                            totalCh += ch;
                            totalC += c;
                            totalPnt += pnt;
                            totalPbt += pbt;
                            totalPa += pa;
                            totalPpa += ppa;
                            totalSt += st;
                            totalIst += ist;
                            totalNoSeb += noSeb;
                            totalReintegrado += reintegrado;

                            mySqlDataReader.Read();

                            pintarFila(index);
                        }
                    }
                    mySqlDataReader.Close();

                    tbTotalCh.Text = totalCh.ToString();
                    tbTotalRe.Text = totalC.ToString();
                    tbTotalPnt.Text = totalPnt.ToString();
                    tbTotalPbt.Text = totalPbt.ToString();
                    tbTotalPa.Text = totalPa.ToString();
                    tbTotalPpa.Text = totalPpa.ToString();
                    tbTotalSt.Text = totalSt.ToString();
                    tbTotalIst.Text = totalIst.ToString();
                    tbTotalNoSeb.Text = totalNoSeb.ToString();
                    tbTotalReintegrado.Text = totalReintegrado.ToString();

                    tbTotalTodos.Text = (totalCh + totalC + totalPnt + totalPbt + totalPa + totalPpa + totalSt + totalIst + totalNoSeb + totalReintegrado).ToString();
                }
                else 
                {
                    mySqlDataReader.Close();
                    tbTotalTodos.Text = "0";
                }

                query = "SELECT COUNT(*) as totalFallos FROM errores_test " +
                        "WHERE idUsuario = '" + idUsuario + "' AND fechaNotificacion = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    tbFallosRealizados.Text = mySqlDataReader["totalFallos"].ToString();

                    if(tbFallosRealizados.Text == "0")
                    {
                        tbFallosRealizados.BackColor = SystemColors.Control;
                    }
                    else
                    {
                        tbFallosRealizados.BackColor = Color.Red;
                    }
                }
                mySqlDataReader.Close();

                query = "SELECT observacionDia FROM entradas_personal " +
                        "WHERE idUsuario = '" + idUsuario + "' AND fecha = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    tbObservaciones_historicoArt.Text = mySqlDataReader["observacionDia"].ToString();
                }
                else
                {
                    tbObservaciones_historicoArt.Text = "";
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar el histórico del dia de hoy. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            }
        }

        private void pintarFila(int index)
        {
            if (index % 2 == 0)
            {
                foreach (DataGridViewCell cell in dgvHistoricoArticulos.Rows[index].Cells)
                {
                    //Pone de fondo morado
                    if (cell != dgvHistoricoArticulos.Rows[index].Cells["totalLinea_historicoArt"])
                    {
                        cell.Style.BackColor = Color.FromArgb(255, 213, 219, 219);
                    }
                }
            }
        }

        private void btnGuardarObservaciones_historicoArt_Click(object sender, EventArgs e)
        {
            try
            {
                
                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "UPDATE entradas_personal SET observacionDia = '" + tbObservaciones_historicoArt.Text + "' " +
                    "WHERE idUsuario = '" + tbUsuario.Text.Split('.')[0] + "' AND fecha = '" + DateTime.Now.ToString("yyyy-MM-dd") + "'";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlCommand.ExecuteNonQuery();

                MessageBox.Show("Observación del día guardada correctamente.",
                            "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al guardar la observación. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }

        //_______________________________________________________PREGUNTAS FRECUENTES_________________________________________________________________

        private void cargaPreguntas()
        {
            try
            {
                dgvConsultaGeneral_preguntas.Rows.Clear();

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                if(idUsuario == 13)
                {
                    btnAddPregunta_preguntas.Visible = true;
                }
                else
                {
                    btnAddPregunta_preguntas.Visible = false;
                }


                String query = "SELECT idPregunta, pregunta, fecha FROM preguntas_frecuentes";
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    while (mySqlDataReader.Read())
                    {
                        int index = dgvConsultaGeneral_preguntas.Rows.Add();
                        dgvConsultaGeneral_preguntas.Rows[index].Cells["idPregunta_preguntas"].Value = mySqlDataReader["idPregunta"].ToString();
                        dgvConsultaGeneral_preguntas.Rows[index].Cells["pregunta_preguntas"].Value = mySqlDataReader["pregunta"].ToString();
                        dgvConsultaGeneral_preguntas.Rows[index].Cells["fecha_preguntas"].Value = mySqlDataReader["fecha"].ToString();
                    }       
                }
                mySqlDataReader.Close();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar las preguntas frecuentes. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            }
        }
        private int idPregunta;
        private void dgvConsultaGeneral_preguntas_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if(idUsuario == 13)
                {
                    rtbPregunta_preguntas.ReadOnly = false;
                    rtbRespuesta_preguntas.ReadOnly = false;

                    btnConfirmar_preguntas.Text = "Actualizar";
                    btnConfirmar_preguntas.Visible = true;
                    btnEliminar_preguntas.Visible = true;
                }
                else
                {
                    rtbPregunta_preguntas.ReadOnly = true;
                    rtbRespuesta_preguntas.ReadOnly = true;
                    tbFecha_preguntas.ReadOnly = true;

                    btnConfirmar_preguntas.Visible = false;
                    btnEliminar_preguntas.Visible = false;
                }

                idPregunta = int.Parse(dgvConsultaGeneral_preguntas.Rows[e.RowIndex].Cells["idPregunta_preguntas"].Value.ToString());

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "SELECT pregunta, respuesta, fecha FROM preguntas_frecuentes WHERE idPregunta = " +
                    dgvConsultaGeneral_preguntas.Rows[e.RowIndex].Cells["idPregunta_preguntas"].Value.ToString();
                mySqlCommand = new MySqlCommand(query, mySqlConection);
                mySqlDataReader = mySqlCommand.ExecuteReader();

                if (mySqlDataReader.HasRows)
                {
                    mySqlDataReader.Read();

                    rtbPregunta_preguntas.Text = mySqlDataReader["pregunta"].ToString();   
                    rtbRespuesta_preguntas.Text = mySqlDataReader["respuesta"].ToString();   
                    tbFecha_preguntas.Text = mySqlDataReader["fecha"].ToString();   
                }
                mySqlDataReader.Close();

                pnlConsultaGeneral_preguntas.Visible = false;
                pnlConsultaEspecifica_preguntas.Visible = true;
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al cargar la información específica de esta pregunta. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            }
        }

        private void btnAtras_preguntas_Click(object sender, EventArgs e)
        {
            pnlConsultaGeneral_preguntas.Visible = true;
            pnlConsultaEspecifica_preguntas.Visible = false;

            cargaPreguntas();
        }

        private void btnAddPregunta_preguntas_Click(object sender, EventArgs e)
        {
            pnlConsultaGeneral_preguntas.Visible = false;
            pnlConsultaEspecifica_preguntas.Visible = true;
            btnEliminar_preguntas.Visible = false;
            btnConfirmar_preguntas.Visible = true;
            btnConfirmar_preguntas.Text = "Confirmar";

            tbFecha_preguntas.Text = DateTime.Today.ToString("d");
            rtbPregunta_preguntas.Text = "";
            rtbRespuesta_preguntas.Text = "";
        }

        private void btnConfirmar_preguntas_Click(object sender, EventArgs e)
        {
            try
            {
                btnConfirmar_preguntas.Visible = false;

                if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                String query = "";

                if(btnConfirmar_preguntas.Text == "Confirmar")
                {
                    query = "INSERT INTO preguntas_frecuentes (pregunta, respuesta, fecha) VALUES " +
                    "('" + rtbPregunta_preguntas.Text + "', '" + rtbRespuesta_preguntas.Text + "', '" + tbFecha_preguntas.Text + "')";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    MessageBox.Show("Pregunta frecuente introducida correctamente.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if(btnConfirmar_preguntas.Text == "Actualizar")
                {
                    query = "UPDATE preguntas_frecuentes SET pregunta = '" + rtbPregunta_preguntas.Text + "', respuesta = '" + rtbRespuesta_preguntas.Text + "', " +
                        " fecha = '" + DateTime.Today.ToString("d") + "' WHERE idPregunta = '" + idPregunta + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    MessageBox.Show("Pregunta frecuente modificada correctamente.",
                                   "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                pnlConsultaGeneral_preguntas.Visible = true;
                pnlConsultaEspecifica_preguntas.Visible = false;

                cargaPreguntas();
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al introducir la pregunta frecuente. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }

            }
        }

        private void btnEliminar_preguntas_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult confirm = MessageBox.Show("¿Estás segura que deseas eliminar permanentemente esta pregunta?.",
                            "GESTOR MONAL", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if(confirm == DialogResult.Yes)
                {
                    if (mySqlConection == null) { mySqlConection = connection.conectar_mysql(); }

                    String query = "DELETE FROM preguntas_frecuentes WHERE idPregunta = '" + idPregunta + "'";
                    mySqlCommand = new MySqlCommand(query, mySqlConection);
                    mySqlCommand.ExecuteNonQuery();

                    MessageBox.Show("Pregunta frecuente eliminada correctamente.",
                                "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    pnlConsultaGeneral_preguntas.Visible = true;
                    pnlConsultaEspecifica_preguntas.Visible = false;

                    cargaPreguntas();
                }
            }
            catch (Exception)
            {
                MessageBox.Show("Ha ocurrido un error inesperado al introducir la pregunta frecuente. Por favor, contacte con FTP Computers.",
                    "GESTOR MONAL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (mySqlConection != null) { connection.desconectar_mysql(mySqlConection); mySqlConection = null; }
            }
        }
    }
}
