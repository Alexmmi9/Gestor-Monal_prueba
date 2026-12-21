using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Gestor_Monal.model
{
    class Articulo
    {
        private String cmmf;
        private String referencia;
        private int pa;
        private int ppa;
        private int st;
        private int ch;
        private int total;

        public Articulo(String cmmf, String referencia, int pa, int ppa, int st, int ch, int total)
        {
            this.cmmf = cmmf;
            this.referencia = referencia;
            this.pa = pa;
            this.ppa = ppa;
            this.st = st;
            this.ch = ch;
            this.total = total;
        }

        public String Cmmf { get => cmmf; set => cmmf = value; }

        public String Referencia { get => referencia; set => referencia = value; }

        public int Pa { get => pa; set => pa = value; }

        public int Ppa { get => ppa; set => ppa = value; }

        public int St { get => st; set => st = value; }

        public int Ch { get => ch; set => ch = value; }

        public int Total { get => total; set => total = value; }
    }
}
