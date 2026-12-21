using Gestor_Monal_prueba.view;
using System;
using System.Windows.Forms;

namespace Gestor_Monal_prueba
{
    static class Program
    {
        /// <summary>
        /// Punto de entrada principal para la aplicación.
        /// </summary>
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);    

            vntLogin vista_login = new vntLogin();
            vista_login.Show();
            Application.Run();           
        }
    }
}
