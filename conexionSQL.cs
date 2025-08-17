using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Configuration;
using Microsoft.Data.SqlClient;
using System.Data;

namespace enviarCorreo
{
    public class ConexionSQL
    {
        private string cadenaConexion;
        public ConexionSQL()
        {
            // Obtener la cadena de conexión desde el archivo de configuración
            cadenaConexion = ConfigurationManager.ConnectionStrings["csql"].ConnectionString;
        }

        public SqlConnection ObtenerConexion()
        {
            SqlConnection conexion = new SqlConnection(cadenaConexion);
            try
            {
                conexion.Open(); // Abrir la conexión
                return conexion;
            }
            catch (Exception ex)
            {
                // Manejar excepciones (log, mostrar mensaje, etc.)
                Console.WriteLine("Error al abrir la conexión: " + ex.Message);
                return null; // O lanzar la excepción, según tu preferencia
            }
        }

        public void CerrarConexion(SqlConnection conexion)
        {
            if (conexion != null && conexion.State == System.Data.ConnectionState.Open)
            {
                try
                {
                    conexion.Close(); // Cerrar la conexión
                }
                catch (Exception ex)
                {
                    // Manejar excepciones (log, mostrar mensaje, etc.)
                    Console.WriteLine("Error al cerrar la conexión: " + ex.Message);
                }
            }
        }

        public DataTable GetData(string query)
        {
            using (SqlConnection conn = ObtenerConexion())
            {
                DataTable dt = new DataTable();
                SqlCommand cmd = new SqlCommand(query, conn);
                SqlDataAdapter da = new SqlDataAdapter(cmd);
                da.Fill(dt);
                return dt;                
            }
        }

        public DataTable ExeStoreProc(string procedureName, SqlParameter[] parameters)
        {
            DataTable dataTable = new DataTable();
            using (SqlConnection conn = ObtenerConexion())
            {
                try
                {
                    SqlCommand cmd = new SqlCommand(procedureName, conn);
                    cmd.CommandType = CommandType.StoredProcedure;
                    if (parameters != null && parameters.Length > 0)
                    {
                        cmd.Parameters.AddRange(parameters);
                    }
                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    da.Fill(dataTable);
                }
                catch (Exception ex)
                {
                    // Manejar excepciones (puedes lanzarla o manejarla según tu necesidad)
                    throw new Exception("Error al ejecutar el procedimiento almacenado: " + ex.Message);
                }
            }
            return dataTable;
        }
        public DataTable ExeFunctionLine(string functionName, SqlParameter[] parameters)
        {
            DataTable dataTable = new DataTable();
            using (SqlConnection conn = ObtenerConexion())
            {
                try
                {
                    SqlCommand cmd = new SqlCommand(functionName, conn);
                    cmd.CommandType = CommandType.Text;

                   // Construir la consulta SQL para llamar a la función
                   string query = $"SELECT * FROM {functionName}(";
                    if (parameters != null && parameters.Length > 0)
                    {
                        for (int i = 0; i < parameters.Length; i++)
                        {
                            query += $"@{parameters[i].ParameterName}";
                            if (i < parameters.Length - 1)
                            {
                                query += ", ";
                            }
                        }
                    }
                    query += ")";
                    cmd.CommandText = query;

                    // Agregar los parámetros al comando
                    if (parameters != null && parameters.Length > 0)
                    {
                        cmd.Parameters.AddRange(parameters);
                    }

                    // Ejecutar la función y llenar el DataTable
                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    da.Fill(dataTable);
                }
                catch (Exception ex)
                {
                    // Manejar excepciones
                    throw new Exception("Error al ejecutar la función en línea: " + ex.Message);
                }
            }
            return dataTable;            
        }

        public void ExeNonQuery(string procedureName, SqlParameter[] parameters )
        {
            using (SqlConnection conn = ObtenerConexion())
            {
                try
                {
                    SqlCommand cmd = new SqlCommand(procedureName, conn);
                    cmd.CommandType = CommandType.Text;
                    if (parameters != null && parameters.Length > 0)
                    {
                        cmd.Parameters.AddRange(parameters);
                    }
                    cmd.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    // Manejar excepciones (puedes lanzarla o manejarla según tu necesidad)
                    throw new Exception("Error al ejecutar el procedimiento almacenado: " + ex.Message);
                }
            }
        }
    }
}
