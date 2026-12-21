using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace Gestor_Monal.controller
{
    class Security
    {
        public static String key = "BDMonal";
        public static String iv = "BDMonal";
        public static string encryptString(String plainMessage, String strKey, String strIv)
        {
            try
            {
                // Crear una instancia del algoritmo de Rijndael
                Rijndael RijndaelAlg = Rijndael.Create();

                //Especificamos los valores key y vector
                byte[] key = UTF8Encoding.UTF8.GetBytes(strKey);
                byte[] iv = UTF8Encoding.UTF8.GetBytes(strIv);

                //Aseguramos que las claves tienen el tamaño necesario
                int keySize = 32;
                int ivSize = 16;
                Array.Resize(ref key, keySize);
                Array.Resize(ref iv, ivSize);

                // Establecer un flujo en memoria para el cifrado
                MemoryStream memoryStream = new MemoryStream();

                // Crear un flujo de cifrado basado en el flujo de los datos
                CryptoStream cryptoStream = new CryptoStream(memoryStream, RijndaelAlg.CreateEncryptor(key, iv),
                CryptoStreamMode.Write);

                // Obtener la representación en bytes de la información a cifrar
                byte[] plainMessageBytes = UTF8Encoding.UTF8.GetBytes(plainMessage);

                // Cifrar los datos enviándolos al flujo de cifrado
                cryptoStream.Write(plainMessageBytes, 0, plainMessageBytes.Length);
                cryptoStream.FlushFinalBlock();

                // Obtener los datos datos cifrados como un arreglo de bytes
                byte[] cipherMessageBytes = memoryStream.ToArray();

                // Cerrar los flujos utilizados
                memoryStream.Close();
                cryptoStream.Close();

                // Retornar la representación de texto de los datos cifrados
                return Convert.ToBase64String(cipherMessageBytes);
            }
            catch
            {
                return "";
            }
        }

        /**
        * Descifra una cadena texto con el algoritmo de Rijndael
        *
        * @param encryptedMessage mensaje cifrado
        * @param Key clave del cifrado para Rijndael
        * @param IV vector de inicio para Rijndael
        * @return string texto descifrado (plano)
*/
        public static string decryptString(String encryptedMessage, String strKey, String strIv)
        {
            try
            {
                // Obtener la representación en bytes del texto cifrado
                byte[] cipherTextBytes = Convert.FromBase64String(encryptedMessage);

                // Crear un arreglo de bytes para almacenar los datos descifrados
                byte[] plainTextBytes = new byte[cipherTextBytes.Length];

                //Especificamos los valores key y vector
                byte[] key = UTF8Encoding.UTF8.GetBytes(strKey);
                byte[] iv = UTF8Encoding.UTF8.GetBytes(strIv);

                //Aseguramos que las claves tienen el tamaño necesario
                int keySize = 32;
                int ivSize = 16;
                Array.Resize(ref key, keySize);
                Array.Resize(ref iv, ivSize);

                // Crear una instancia del algoritmo de Rijndael
                Rijndael RijndaelAlg = Rijndael.Create();


                // Crear un flujo en memoria con la representación de bytes de la información cifrada
                MemoryStream memoryStream = new MemoryStream(cipherTextBytes);

                // Crear un flujo de descifrado basado en el flujo de los datos
                CryptoStream cryptoStream = new CryptoStream(memoryStream,
                RijndaelAlg.CreateDecryptor(key, iv),
                CryptoStreamMode.Read);

                // Obtener los datos descifrados obteniéndolos del flujo de descifrado
                int decryptedByteCount = cryptoStream.Read(plainTextBytes, 0, plainTextBytes.Length);

                // Cerrar los flujos utilizados
                memoryStream.Close();
                cryptoStream.Close();

                // Retornar la representación de texto de los datos descifrados
                return Encoding.UTF8.GetString(plainTextBytes, 0, decryptedByteCount);
            }
            catch
            {
                return "";
            }
        }
    }
}
