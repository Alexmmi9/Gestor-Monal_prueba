using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Gestor_Monal_prueba.model
{
    class User
    {
        private int idUser;
        private String username;
        private int privileges;

        public User(int idUser, int privileges)
        {
            this.idUser = idUser;
            this.privileges = privileges;
        }

        public User()
        {

        }

        public int IdUser  { get => idUser; set => idUser = value; }

        public int Privileges { get => privileges; set => privileges = value; }

        public string Username { get => username; set => username = value; }
    }
}
