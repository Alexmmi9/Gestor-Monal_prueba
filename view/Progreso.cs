using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace Gestor_Monal.view
{
    public partial class Progreso : Form
    {
        public ProgressBar progressBarEstado;
        public Label lblProgreso;
        public Progreso(int filas, string texto)
        {
            InitializeComponent();

            this.Text = texto;
            pbEstadoMaestro.Maximum = filas;
            this.progressBarEstado = pbEstadoMaestro;
        }
    }
}
