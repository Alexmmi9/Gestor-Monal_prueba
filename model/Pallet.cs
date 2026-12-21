using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Gestor_Monal.model
{
    class Pallet
    {

        private String nombrePallet;
        private Color colorPallet;


        public Pallet(String nombrePallet, Color colorPallet)
        {
            this.nombrePallet = nombrePallet;
            this.colorPallet = colorPallet;
        }

        public String NombrePallet { get => nombrePallet; set => nombrePallet = value; }

        public Color ColorPallet { get => colorPallet; set => colorPallet = value; }
    }
}
