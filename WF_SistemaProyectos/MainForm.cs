using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;
using System.Text.RegularExpressions;
using System.Globalization;

namespace WF_ProyectoInterfaces2EVA_JorgeHerraizSoler
{
    public partial class MainForm : Form
    {
        // Creo un string para guardar la información para 
        // establecer la conexión con la BBDD

        /** Cadena Conexion SQL Server */
        private readonly string cadenaDeConexión = "Data Source =DESKTOP-4U93B38\\SQLEXPRESS03;Initial Catalog=proyectos;Integrated Security = True";


        // Creo el objeto connection de la clase SqlConnection
        private readonly SqlConnection connection;
        private readonly Dictionary<string, (string pattern, string errorMessage)> validacionesCliente;
        private readonly Dictionary<string, (string pattern, string errorMessage)> validacionesTarea;
        private readonly Dictionary<string, (string pattern, string errorMessage)> validacionesProyecto;
        private readonly Dictionary<string, (string pattern, string errorMessage)> validacionesLineaTarea;
        public MainForm()
        {
            InitializeComponent();
            /**Instancio el objeto de la clase SqlConnection con el valor de la cadena de conexión*/
            connection = new SqlConnection(cadenaDeConexión);
            RefrescarTablaTareas(); RefrescarTablaClientes(); RefrescarTablaLineaTareas(); RefrescarTablaProyectos();

            this.Name = "ProyectosDOME @jherraizsoler";
            this.Text = "ProyectosDOME @jherraizsoler";
            this.WindowState = FormWindowState.Maximized;

            // Inicializar diccionario de validaciones
            validacionesCliente = new Dictionary<string, (string, string)>
            {
                { "NumCli", (@"^\d{1,10}$", "Error NumCli en Cliente: Has insertado caracteres no validos en el campo NumCli en Cliente -- Ejemplo correcto -- 1") },
                { "NombreCli", (@"^.{3,100}$", "Error Nombre Cliente: Has insertado caracteres no validos en el campo Nombre Cliente -- Ejemplo correcto -- Juan") },
                { "CodigoPostal", (@"^\d{5}$", "Error Codigo Postal Cliente: Has insertado caracteres no validos en el campo Codigo Postal en Cliente -- Ejemplo correcto -- 40489") },
                { "Pais", (@"^.{3,50}$", "Error Pais Cliente: Has insertado caracteres no validos en el campo Pais en Cliente -- Ejemplo correcto -- España") },
                { "Provincia", (@"^.{3,50}$", "Error Provincia Cliente: Has insertado caracteres no validos en el campo Provincia Postal en Cliente -- Ejemplo correcto -- Zaragoza") },
                { "Calle", (@"^.{3,100}$", "Error Calle Cliente: Has insertado caracteres no validos en el campo Calle en Cliente -- Ejemplo correcto -- Paseo Ruperta Soriano 4") },
                { "Telefono1", (@"^\d{9}$", "Error Telefono 1 Cliente: Has insertado caracteres no validos en el campo Telefono1 en Cliente -- Ejemplo correcto -- 123456789") },
                { "Telefono2", (@"^$|^\d{9}$", "Error Telefono 2 Cliente: El teléfono debe estar vacío o tener 9 dígitos") },
                { "Telefono3", (@"^$|^\d{9}$", "Error Telefono 3 Cliente: El teléfono debe estar vacío o tener 9 dígitos") }
            };
            validacionesTarea = new Dictionary<string, (string, string)>
            {
                { "IdTarea", (@"^\d+$", "Error ID Tarea: Debe ser un número entero válido.") },
                { "TituloTarea", (@"^.{3,100}$", "Error Titulo Tarea: Has insertado caracteres no validos en el campo Titulo Tarea -- Ejemplo correcto -- Revisión de proyecto") },
                { "DescripcionTarea", (@"^.{3,500}$", "Error Descripcion Tarea: Has insertado caracteres no validos en el campo Descripcion Tarea -- Ejemplo correcto -- Se revisarán todos los entregables del proyecto") },
                { "PrecioTarea", (@"^\d{1,10}([.,]\d{1,2})?$", "Error Precio Tarea: Has insertado un precio no válido en el campo Precio Tarea -- Ejemplo correcto -- 100.50") },
                { "IvaTarea", (@"^(21|10|5|4|0)$", "Error IVA Tarea: Has insertado un IVA no válido en el campo IVA -- Ejemplo correcto -- 21, 10, 5, 4, 0")
 }
            };
            validacionesProyecto = new Dictionary<string, (string, string)>
            {
                { "Id_proyecto", (@"^\d+$", "Error ID Proyecto: Debe ser un número entero válido.") },
                { "NumCli", (@"^\d+$", "Error NumCli: Debe ser un número entero válido.") },
                { "NombreProyecto", (@"^.{3,100}$", "Error Nombre Proyecto: Debe tener entre 3 y 100 caracteres.") },
                { "DescripcionCorta", (@"^.{3,150}$", "Error Descripción Corta: Debe tener entre 3 y 150 caracteres.") },
                { "PalabrasSEO", (@"^.{3,100}$", "Error Palabras SEO: Debe tener entre 3 y 100 caracteres.") },
                { "FechaEncargo", (@"^\d{4}-\d{2}-\d{2}$", "Error Fecha Encargo: Debe seguir el formato YYYY-MM-DD.") },
                { "FechaFinalizacion", (@"^\d{4}-\d{2}-\d{2}$", "Error Fecha Finalización: Debe seguir el formato YYYY-MM-DD.") },
                { "PrecioTotalConIVA", (@"^\d{1,10}([.,]\d{1,2})?$", "Error Precio Total con IVA: Formato incorrecto, ej: 1000.50") }
            };
            validacionesLineaTarea = new Dictionary<string, (string, string)>
            {
                { "NumLinea", (@"^\d+$", "Error NumLinea: Debe ser un número entero válido.") },
                { "Id_proyecto", (@"^\d+$", "Error ID Proyecto: Debe ser un número entero válido.") },
                { "IdTarea", (@"^\d+$", "Error ID Tarea: Debe ser un número entero válido.") },
                { "Duracion", (@"^\d+$", "Error Duración: Debe ser un número entero válido.") },
                { "Prioridad", (@"^\d+$", "Error Prioridad: Debe ser un número entero válido.") }
            };
        }


        /* Seccion Botones Tarea */
        private void Btn_InsertarTarea_Click(object sender, EventArgs e)
        {
            try
            {
                if (ValidarTodosCamposTarea(true))
                {
                    if (InsertarTareaEnBD())
                    {
                        this.DialogResult = DialogResult.OK;
                        Tb_ID_Tarea.BackColor = Color.White;
                        Lb_Aviso_Tareas.Visible = false;
                        RefrescarTablaTareas();
                        LimpiarCamposTarea();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                this.DialogResult = DialogResult.Cancel;
            }

        }
        private bool ValidarTodosCamposTarea(Boolean InsertarTarea)
        {
            string mensajeError;
            if (InsertarTarea == true)
            {
                Tb_ID_Tarea.BackColor = Color.LightGray;
                Tb_ID_Tarea.Clear();
                Lb_Aviso_Tareas.Visible = true;
                if (!ValidarCampoTarea("TituloTarea", Tb_TituloTarea.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error TituloTarea:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoTarea("DescripcionTarea", Tb_DescripcionTarea.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error DescripcionTarea:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoTarea("PrecioTarea", Tb_PrecioTarea.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error PrecioTarea:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoTarea("IvaTarea", Cb_IVA_Tarea.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error IvaTarea:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }
            else
            {
                if (!ValidarCampoTarea("IdTarea", Tb_ID_Tarea.Text, out mensajeError))
                {
                    Tb_ID_Tarea.BackColor = Color.White;
                    MessageBox.Show(mensajeError, "Error IdTarea:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoTarea("TituloTarea", Tb_TituloTarea.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error TituloTarea: ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoTarea("DescripcionTarea", Tb_DescripcionTarea.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error DescripcionTarea:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoTarea("PrecioTarea", Tb_PrecioTarea.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error PrecioTarea: ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoTarea("IvaTarea", Cb_IVA_Tarea.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error IvaTarea:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }
            return true;
        }

        private bool InsertarTareaEnBD()
        {
            try
            {
                connection.Open();

                string sql = @"INSERT INTO Tareas(TituloTarea, DescripcionTarea, PrecioTarea, IvaTarea) 
                  VALUES(@TituloTarea, @DescripcionTarea, @PrecioTarea, @IvaTarea)";

                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@TituloTarea", Tb_TituloTarea.Text);
                    command.Parameters.AddWithValue("@DescripcionTarea", Tb_DescripcionTarea.Text);

                    string precioTexto = Tb_PrecioTarea.Text.Replace(',', '.'); // Reemplaza comas por puntos
                    if (decimal.TryParse(precioTexto, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal precio))
                    {
                        command.Parameters.AddWithValue("@PrecioTarea", precio);
                    }
                    else
                    {
                        MessageBox.Show("Error: El formato del precio no es válido.");
                    }
                    command.Parameters.AddWithValue("@IvaTarea", int.Parse(Cb_IVA_Tarea.Text));

                    int numReg = command.ExecuteNonQuery();

                    if (numReg == 0)
                    {
                        MessageBox.Show("No se ha podido insertar el registro en la tabla Tareas");
                        return false;
                    }

                    MessageBox.Show("Se ha insertado el registro Tarea correctamente");
                    return true;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Error al insertar en la base de datos: {ex.Message}");
                return false;
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                    connection.Close();
            }
        }

        private bool ActualizarTareaEnBD()
        {
            try
            {
                connection.Open();

                string sql = "UPDATE Tareas SET TituloTarea = @TituloTarea, DescripcionTarea = @DescripcionTarea, PrecioTarea = @PrecioTarea, IvaTarea = @IvaTarea WHERE IdTarea = @id_Tarea;";

                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@id_Tarea", Tb_ID_Tarea.Text);
                    command.Parameters.AddWithValue("@TituloTarea", Tb_TituloTarea.Text);
                    command.Parameters.AddWithValue("@DescripcionTarea", Tb_DescripcionTarea.Text);
                    string precioTexto = Tb_PrecioTarea.Text.Replace(',', '.'); // Reemplaza comas por puntos
                    if (decimal.TryParse(precioTexto, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal precio))
                    {
                        command.Parameters.AddWithValue("@PrecioTarea", precio);
                    }
                    else
                    {
                        MessageBox.Show("Error: El formato del precio no es válido.");
                    }
                    command.Parameters.AddWithValue("@IvaTarea", int.Parse(Cb_IVA_Tarea.Text));

                    int numReg = command.ExecuteNonQuery();

                    if (numReg == 0)
                    {
                        MessageBox.Show("No se ha podido actualizar el registro en la tabla Tareas");
                        return false;
                    }
                    else if (numReg == 1)
                    {
                        RefrescarTablaTareas();
                        MessageBox.Show("Has confirmado la acción de actualizar la Tarea, se ha actualizado " + numReg + " registro / Tarea.");
                    }

                    MessageBox.Show("Se ha actualizado el registro de la Tarea correctamente");
                    return true;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Error al actualizar en la base de datos: {ex.Message}");
                return false;
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }

        private void Btn_CancelarTarea_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
        }

        private void Btn_EliminarTarea_Click(object sender, EventArgs e)
        {
            Btn_ConsultarDatosTarea_Click(sender, e);

            connection.Open();

            try
            {
                if (IsCodigoTareaRegistrada(Tb_ID_Tarea.Text))
                {
                    if (MessageBox.Show("¿Quieres confirmar la eliminación de la Tarea con el id_Tarea " + Tb_ID_Tarea.Text + " ?", "Confirmación", MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        try
                        {
                            string sql = "DELETE FROM Tareas WHERE IdTarea = @id_Tarea;";
                            SqlCommand command = new SqlCommand(sql, connection);
                            command.Parameters.AddWithValue("@id_Tarea", Tb_ID_Tarea.Text);
                            int numReg = command.ExecuteNonQuery();
                            if (numReg == 0)
                            {
                                MessageBox.Show("No se ha podido eliminar el registro tarea");
                            }
                            else if (numReg == 1)
                            {
                                RefrescarTablaTareas();

                                MessageBox.Show("Has confirmado la acción de eliminar, se ha eliminado " + numReg + " Tarea.");
                            }
                        }
                        catch (Exception)
                        {
                            MessageBox.Show("Error al eliminar los datos de la Tarea: Primero tienes que borrar las lineas de tareas de la tabla LineaTareas que dependen de la informacion de esta Tarea, una vez borradas las LineaTareas que tienen el IdTarea despues borra la Tarea");
                        }
                        finally
                        {
                            connection.Close();
                            LimpiarCamposTarea();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Has cancelado la acción.");
                    }
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Error al eliminar los datos de la Tarea: " + ex.Message);
            }
            finally
            {
                connection.Close();
            }
        }

        private void Btn_ConsultarDatosTarea_Click(object sender, EventArgs e)
        {
            SqlDataReader readerConsultarDatosTarea = null;
            try
            {
                connection.Open();

                string sql = "SELECT TituloTarea, DescripcionTarea, PrecioTarea, IvaTarea FROM Tareas WHERE IdTarea = @id_Tarea";
                SqlCommand command = new SqlCommand(sql, connection);
                command.Parameters.AddWithValue("@id_Tarea", Tb_ID_Tarea.Text);

                readerConsultarDatosTarea = command.ExecuteReader();

                if (readerConsultarDatosTarea.Read())
                {
                    Tb_TituloTarea.Text = readerConsultarDatosTarea.GetString(0);
                    Tb_DescripcionTarea.Text = readerConsultarDatosTarea.GetString(1);
                    Tb_PrecioTarea.Text = readerConsultarDatosTarea.GetDecimal(2).ToString();
                    Cb_IVA_Tarea.Text = readerConsultarDatosTarea.GetInt32(3).ToString();
                }
                else
                {
                    MessageBox.Show("No se han encontrado datos para la Tarea con id_Tarea " + Cb_IVA_Tarea.Text);
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Error al consultar los datos de la Tarea: " + ex.Message);
            }
            finally
            {
                if (readerConsultarDatosTarea != null)
                {
                    readerConsultarDatosTarea.Close();
                    connection.Close();
                }
                connection.Close();
            }
        }

        private void Btn_ActualizarTarea_Click(object sender, EventArgs e)
        {
            try
            {
                if (ValidarTodosCamposTarea(false))
                {
                    if (ActualizarTareaEnBD())
                    {
                        this.DialogResult = DialogResult.OK;
                        RefrescarTablaTareas();
                        LimpiarCamposTarea();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                this.DialogResult = DialogResult.Cancel;
            }
        }


        /* Seccion Botones Cliente */
        private void Btn_InsertarCliente_Click(object sender, EventArgs e)
        {
            try
            {
                if (ValidarTodosCamposCliente(true))
                {
                    if (InsertarClienteEnBD())
                    {
                        this.DialogResult = DialogResult.OK;
                        Tb_NumCli.BackColor = Color.White;
                        Lb_Aviso_Cliente.Visible = false;
                        RefrescarTablaClientes();
                        LimpiarCamposCliente();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                this.DialogResult = DialogResult.Cancel;
            }
        }

        private bool ValidarTodosCamposCliente(Boolean InsertarCliente)
        {
            string mensajeError;
            if (InsertarCliente == true)
            {
                Tb_NumCli.BackColor = Color.LightGray;
                Tb_NumCli.Clear();
                Lb_Aviso_Cliente.Visible = true;

                if (!ValidarCampoCliente("NombreCli", Tb_NombreCli.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error NombreCli:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("CodigoPostal", Tb_CodigoPostal.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error CodigoPostal:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Pais", Tb_Pais.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Pais:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Provincia", Tb_Provincia.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Provincia:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Calle", Tb_Calle.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Calle:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Telefono1", Tb_Telefono1.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Telefono 1:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Telefono2", Tb_Telefono2.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Telefono 2:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Telefono3", Tb_Telefono3.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Telefono 3:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }
            else
            {
                // Validar cada campo
                if (!ValidarCampoCliente("NumCli", Tb_NumCli.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error NumCli:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
                if (!ValidarCampoCliente("NombreCli", Tb_NombreCli.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error NombreCli:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("CodigoPostal", Tb_CodigoPostal.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error CodigoPostal:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Pais", Tb_Pais.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Pais:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Provincia", Tb_Provincia.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Provincia:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Calle", Tb_Calle.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Calle:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Telefono1", Tb_Telefono1.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Telefono 1:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Telefono2", Tb_Telefono2.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Telefono 2:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoCliente("Telefono3", Tb_Telefono3.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Telefono 3:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }
            return true;
        }

        private bool InsertarClienteEnBD()
        {
            try
            {
                connection.Open();

                string sql = @"INSERT INTO Clientes(NombreCli, codigoPostal, Pais, Provincia, Calle, tfno1, tfno2, tfno3) 
                          VALUES(@NombreCli, @CodigoPostal, @Pais, @Provincia, @Calle, @Telefono1, @Telefono2, @Telefono3)";

                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@NombreCli", Tb_NombreCli.Text);
                    command.Parameters.AddWithValue("@CodigoPostal", Tb_CodigoPostal.Text);
                    command.Parameters.AddWithValue("@Pais", Tb_Pais.Text);
                    command.Parameters.AddWithValue("@Provincia", Tb_Provincia.Text);
                    command.Parameters.AddWithValue("@Calle", Tb_Calle.Text);
                    command.Parameters.AddWithValue("@Telefono1", Tb_Telefono1.Text);
                    command.Parameters.AddWithValue("@Telefono2", string.IsNullOrEmpty(Tb_Telefono2.Text) ? (object)DBNull.Value : Tb_Telefono2.Text);
                    command.Parameters.AddWithValue("@Telefono3", string.IsNullOrEmpty(Tb_Telefono3.Text) ? (object)DBNull.Value : Tb_Telefono3.Text);

                    int numReg = command.ExecuteNonQuery();

                    if (numReg == 0)
                    {
                        MessageBox.Show("No se ha podido insertar el registro en la tabla Clientes");
                        return false;
                    }

                    MessageBox.Show("Se ha insertado el registro Cliente correctamente");
                    return true;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Error al insertar en la base de datos: {ex.Message}");
                return false;
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                    connection.Close();
            }
        }

        private bool ActualizarClienteEnBD()
        {
            try
            {
                connection.Open();

                // Creo la sql para guardar los datos introducidos en los TextBox
                // Utilizando parámetros para evitar inyecciones SQL
                string sql = "UPDATE Clientes SET NombreCli = @NombreCli , CodigoPostal = @CodigoPostal , Pais = @Pais , Provincia = @Provincia , " +
                    "Calle = @Calle , tfno1 = @tfno1 , tfno2 = @tfno2 , tfno3 = @tfno3 WHERE NumCli = @NumCli ;";

                /**Creo un objeto de la clase SqlCommand para poder realizar la sentencia Sql sobre la BBDD 
                 * con la que estoy trabajando */
                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@NumCli", Tb_NumCli.Text);
                    command.Parameters.AddWithValue("@NombreCli", Tb_NombreCli.Text);
                    command.Parameters.AddWithValue("@CodigoPostal", Tb_CodigoPostal.Text);
                    command.Parameters.AddWithValue("@Pais", Tb_Pais.Text);
                    command.Parameters.AddWithValue("@Provincia", Tb_Provincia.Text);
                    command.Parameters.AddWithValue("@Calle", Tb_Calle.Text);
                    command.Parameters.AddWithValue("@tfno1", Tb_Telefono1.Text);
                    command.Parameters.AddWithValue("@tfno2", string.IsNullOrEmpty(Tb_Telefono2.Text) ? (object)DBNull.Value : Tb_Telefono2.Text);
                    command.Parameters.AddWithValue("@tfno3", string.IsNullOrEmpty(Tb_Telefono3.Text) ? (object)DBNull.Value : Tb_Telefono3.Text);

                    int numReg = command.ExecuteNonQuery();

                    if (numReg == 0)
                    {
                        MessageBox.Show("No se ha podido actualizar el registro en la tabla Clientes");
                        return false;
                    }
                    else if (numReg == 1)
                    {
                        RefrescarTablaClientes();
                        MessageBox.Show("Has confirmado la acción de actualizar el Cliente, se ha actualizado " + numReg + " registro / Cliente.");
                    }

                    MessageBox.Show("Se ha actualizado el registro del Cliente correctamente");
                    return true;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Error al actualizar en la base de datos: {ex.Message}");
                return false;
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }
        private void Btn_Cancelar_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;

        }

        private void Btn_EliminarCliente_Click(object sender, EventArgs e)
        {
            Btn_ConsultarDatosCliente_Click(sender, e);

            /**Abro la conexión entre la aplicación y el servidor de la BBDD*/
            connection.Open();

            try
            {
                if (IsCodigoClienteRegistrado(Tb_NumCli.Text))
                {
                    if (MessageBox.Show("¿Quieres confirmar la eliminación del Cliente  con el NumCli" + Tb_NumCli.Text + " ?", "Confirmación", MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        // Si el usuario presiona "Sí", ejecuta esta acción
                        try
                        {
                            // Utilizando parámetros para evitar inyecciones SQL
                            string sql = "DELETE FROM Clientes WHERE NumCli = @NumCli;";
                            SqlCommand command = new SqlCommand(sql, connection);
                            command.Parameters.AddWithValue("@NumCli", Tb_NumCli.Text);
                            int numReg = command.ExecuteNonQuery();
                            if (numReg == 0)
                            {
                                MessageBox.Show("No se ha podido eliminar el registro cliente");
                            }
                            else if (numReg == 1)
                            {
                                RefrescarTablaClientes();
                                MessageBox.Show("Has confirmado la acción de eliminar, se ha eliminado " + numReg + " Cliente.");
                            }
                        }
                        catch (Exception)
                        {
                            // Manejar la excepción, por ejemplo, mostrar un mensaje de error al usuario
                            MessageBox.Show("Error al eliminar los datos Cliente: Primero tienes que borrar los proyectos de la tabla Proyectos que dependen del Cliente, una vez borrados los proyectos que tienen el Id_proyecto despues borra el Cliente");
                        }
                        finally
                        {
                            connection.Close();
                            //Borro el contenido de los cuadros de texto 
                            LimpiarCamposCliente();
                        }
                    }
                    else
                    {
                        // Si el usuario presiona "No", ejecuta esta acción
                        MessageBox.Show("Has cancelado la acción.");
                    }
                }
            }
            catch (SqlException ex)
            {
                // Manejar la excepción, por ejemplo, mostrar un mensaje de error al usuario
                MessageBox.Show("Error al eliminar los datos del Cliente: " + ex.Message);
            }
            finally
            {
                connection.Close();
            }
        }

        private void Btn_ConsultarDatosCliente_Click(object sender, EventArgs e)
        {
            SqlDataReader readerConsultarDatosCliente = null;
            try
            {
                connection.Open();

                // Utilizando parámetros para evitar inyecciones SQL
                string sql = "SELECT NombreCli, codigoPostal, Pais, Provincia, Calle, tfno1, tfno2, tfno3 FROM Clientes WHERE NumCli = @NumCli";
                SqlCommand command = new SqlCommand(sql, connection);
                command.Parameters.AddWithValue("@NumCli", Tb_NumCli.Text);

                readerConsultarDatosCliente = command.ExecuteReader();

                if (readerConsultarDatosCliente.Read())
                {
                    // Mostrar los resultados en un label o algún otro control
                    Tb_NombreCli.Text = readerConsultarDatosCliente.GetString(0); // Leo el nombre y asigno a TextBox Nombre
                    Tb_CodigoPostal.Text = readerConsultarDatosCliente.GetString(1); // Leo el Codigo Postal y asigno a TextBox Codigo Postal
                    Tb_Pais.Text = readerConsultarDatosCliente.GetString(2); // Leo el Pais y asigno a TextBox Pais
                    Tb_Provincia.Text = readerConsultarDatosCliente.GetString(3); // Leo la Provincia y asigno a TextBox Provincia  
                    Tb_Calle.Text = readerConsultarDatosCliente.GetString(4); // Leo la Calle y asigno a TextBox Calle
                    Tb_Telefono1.Text = readerConsultarDatosCliente.GetString(5); // Leo el telefono 1 y asigno a TextBox telefono 1

                    if (readerConsultarDatosCliente.IsDBNull(6))
                    {
                        Tb_Telefono2.Text = "";
                    }
                    else
                    {
                        Tb_Telefono2.Text = readerConsultarDatosCliente.GetString(6); // Leo el telefono 2 y asigno a TextBox telefono 2
                    }

                    if (readerConsultarDatosCliente.IsDBNull(7))
                    {
                        Tb_Telefono3.Text = "";
                    }
                    else
                    {
                        Tb_Telefono3.Text = readerConsultarDatosCliente.GetString(7); // Leo el telefono 3 y asigno a TextBox telefono 3
                    }

                }
                else
                {
                    MessageBox.Show("No se han encontrado datos para el Numero Cliente del Cliente introducido");
                }
            }
            catch (SqlException ex)
            {
                // Manejar la excepción, por ejemplo, mostrar un mensaje de error al usuario
                MessageBox.Show("Error al consultar los datos Cliente: " + ex.Message);
            }
            finally
            {
                if (readerConsultarDatosCliente != null)
                {
                    readerConsultarDatosCliente.Close();
                    connection.Close();
                }
                connection.Close();
            }
        }

        private void Btn_ActualizarCliente_Click(object sender, EventArgs e)
        {
            try
            {
                if (ValidarTodosCamposCliente(false))
                {
                    if (ActualizarClienteEnBD())
                    {
                        this.DialogResult = DialogResult.OK;
                        RefrescarTablaClientes();
                        LimpiarCamposCliente();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                this.DialogResult = DialogResult.Cancel;
            }
        }


        /* Seccion Botones Proyecto */
        private bool ValidarCamposProyecto(bool esInsercion)
        {
            string mensajeError;

            if (esInsercion == false)
            {
                Tb_ID_proyecto.BackColor = Color.LightGray;
                Tb_ID_proyecto.Clear();
                Lb_Aviso_Proyecto.Visible = true;


                if (!ValidarCampoProyecto("NumCli", Tb_NumCli_fk.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error NumCli:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoProyecto("NombreProyecto", Tb_NombreProyecto.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Nombre Proyecto:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoProyecto("DescripcionCorta", Tb_DescripcionCorta.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Decripcion Corta:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoProyecto("PalabrasSEO", Tb_PalabrasSEO.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error PalabrasSEO:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoProyecto("FechaEncargo", dtp_FechaEncargo.Value.ToString("yyyy-MM-dd"), out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Fecha Encargo:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoProyecto("FechaFinalizacion", dtp_FechaFinalizacion.Value.ToString("yyyy-MM-dd"), out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Fecha Finalización:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
                // Obtener las fechas desde los DateTimePicker
                DateTime fechaEncargo = dtp_FechaEncargo.Value;
                DateTime fechaFinalizacion = dtp_FechaFinalizacion.Value;

                // Validar que la fecha de finalización sea posterior a la fecha de encargo
                if (fechaFinalizacion <= fechaEncargo)
                {
                    MessageBox.Show("Error: La fecha de finalización debe ser posterior a la fecha de encargo.", "Fecha Inválida", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }
            else
            {
                if (!ValidarCampoProyecto("Id_proyecto", Tb_ID_proyecto.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Id_proyecto",  MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
                if (!ValidarCampoProyecto("NumCli", Tb_NumCli_fk.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error NumCli:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoProyecto("NombreProyecto", Tb_NombreProyecto.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Nombre Proyecto:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoProyecto("DescripcionCorta", Tb_DescripcionCorta.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Decripcion Corta:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoProyecto("PalabrasSEO", Tb_PalabrasSEO.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error PalabrasSEO:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoProyecto("FechaEncargo", dtp_FechaEncargo.Value.ToString("yyyy-MM-dd"), out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Fecha Encargo:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoProyecto("FechaFinalizacion", dtp_FechaFinalizacion.Value.ToString("yyyy-MM-dd"), out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Fecha Finalización:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
                // Obtener las fechas desde los DateTimePicker
                DateTime fechaEncargo = dtp_FechaEncargo.Value;
                DateTime fechaFinalizacion = dtp_FechaFinalizacion.Value;

                // Validar que la fecha de finalización sea posterior a la fecha de encargo
                if (fechaFinalizacion <= fechaEncargo)
                {
                    MessageBox.Show("Error: La fecha de finalización debe ser posterior a la fecha de encargo.", "Fecha Inválida", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

            }
            return true;
        }

        private void Btn_InsertarProyecto_Click(object sender, EventArgs e)
        {
            try
            {
                if (ValidarCamposProyecto(true))
                {
                    if (InsertarProyectoEnBD())
                    {
                        this.DialogResult = DialogResult.OK;
                        Tb_ID_proyecto.BackColor = Color.White;
                        Lb_Aviso_Proyecto.Visible = false;
                        RefrescarTablaProyectos();
                        LimpiarCamposProyecto();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                this.DialogResult = DialogResult.Cancel;
            }
        }

        private bool InsertarProyectoEnBD()
        {
            try
            {
                connection.Open();

                string sql = @"INSERT INTO Proyectos (NumCli, NombreProyecto, DescripcionCorta, PalabrasSEO, FechaEncargo, FechaFinalizacion, PrecioTotalConIVA) 
                       VALUES (@NumCli, @NombreProyecto, @DescripcionCorta, @PalabrasSEO, @FechaEncargo, @FechaFinalizacion, @PrecioTotalConIVA)";

                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@NumCli", int.Parse(Tb_NumCli_fk.Text));
                    command.Parameters.AddWithValue("@NombreProyecto", Tb_NombreProyecto.Text);
                    command.Parameters.AddWithValue("@DescripcionCorta", Tb_DescripcionCorta.Text);
                    command.Parameters.AddWithValue("@PalabrasSEO", Tb_PalabrasSEO.Text);
                    command.Parameters.AddWithValue("@FechaEncargo", dtp_FechaEncargo.Value);
                    command.Parameters.AddWithValue("@FechaFinalizacion", dtp_FechaFinalizacion.Value);
                    command.Parameters.AddWithValue("@PrecioTotalConIVA", 0);

                    int numReg = command.ExecuteNonQuery();

                    if (numReg == 0)
                    {
                        MessageBox.Show("No se ha podido insertar el registro en la tabla Proyectos");
                        return false;
                    }

                    MessageBox.Show("Se ha insertado el registro Proyecto correctamente");
                    return true;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Error al insertar en la base de datos: {ex.Message}");
                return false;
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                    connection.Close();
            }
        }

        private void Btn_EliminarProyecto_Click(object sender, EventArgs e)
        {
            try
            {
                if (MessageBox.Show($"¿Quieres confirmar la eliminación del Proyecto con ID {Tb_ID_proyecto.Text}?", "Confirmación", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    if (EliminarProyectoEnBD())
                    {
                        RefrescarTablaProyectos();
                        LimpiarCamposProyecto();
                        MessageBox.Show("Proyecto eliminado correctamente.");
                    }
                    else
                    {
                        MessageBox.Show("No se ha podido eliminar el registro Proyecto");
                    }
                }
                else
                {
                    MessageBox.Show("Acción cancelada.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private bool EliminarProyectoEnBD()
        {
            try
            {
                connection.Open();

                string sql = "DELETE FROM Proyectos WHERE Id_proyecto = @Id_proyecto";
                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@Id_proyecto", int.Parse(Tb_ID_proyecto.Text));
                    int numReg = command.ExecuteNonQuery();

                    return numReg > 0;
                }
            }
            catch (SqlException)
            {
                MessageBox.Show($"Error al eliminar en la base de datos: eliminar primero todas las lineas de tareas asignadas al proyecto, tabla Lineas Tareas Asignadas antes de eliminar el proyecto");
                return false;
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                    connection.Close();
            }
        }


        private bool ActualizarProyectoEnBD()
        {
            try
            {
                connection.Open();

                string sql = @"UPDATE Proyectos 
                       SET NumCli = @NumCli_fk, NombreProyecto = @NombreProyecto, DescripcionCorta = @DescripcionCorta, 
                           PalabrasSEO = @PalabrasSEO, FechaEncargo = @FechaEncargo, FechaFinalizacion = @FechaFinalizacion   
                       WHERE Id_proyecto = @Id_proyecto";

                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@Id_proyecto", int.Parse(Tb_ID_proyecto.Text));
                    command.Parameters.AddWithValue("@NumCli_fk", int.Parse(Tb_NumCli_fk.Text));
                    command.Parameters.AddWithValue("@NombreProyecto", Tb_NombreProyecto.Text);
                    command.Parameters.AddWithValue("@DescripcionCorta", Tb_DescripcionCorta.Text);
                    command.Parameters.AddWithValue("@PalabrasSEO", Tb_PalabrasSEO.Text);
                    command.Parameters.AddWithValue("@FechaEncargo", dtp_FechaEncargo.Value);
                    command.Parameters.AddWithValue("@FechaFinalizacion", dtp_FechaFinalizacion.Value);

                    int numReg = command.ExecuteNonQuery();

                    if (numReg == 0)
                    {
                        MessageBox.Show("No se ha podido actualizar el registro en la tabla Proyectos");
                        return false;
                    }
                    else if (numReg == 1)
                    {
                        RefrescarTablaProyectos();
                        MessageBox.Show("Proyecto actualizado correctamente.");
                    }

                    return true;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Error al actualizar en la base de datos: {ex.Message}");
                return false;
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }

        private bool ActualizarPrecioTotalProyectoEnBD(int Id_proyecto, Decimal precioTotal)
        {
            try
            {
                if (connection.State == System.Data.ConnectionState.Closed)
                {
                    connection.Open();
                }

                string sql = @"UPDATE Proyectos 
                              SET PrecioTotalConIVA = @PrecioTotalConIVA 
                              WHERE Id_proyecto = @Id_proyecto";

                using (SqlCommand commandBDActualizar = new SqlCommand(sql, connection))
                {
                    commandBDActualizar.Parameters.AddWithValue("@Id_proyecto", Id_proyecto);
                    commandBDActualizar.Parameters.AddWithValue("@PrecioTotalConIVA", precioTotal);

                    int numReg = commandBDActualizar.ExecuteNonQuery();
                    if (numReg == 0)
                    {
                        MessageBox.Show("No se ha podido actualizar el registro en la tabla Proyectos");
                        return false;
                    }

                    RefrescarTablaProyectos();
                    MessageBox.Show("Proyecto actualizado correctamente.");
                    return true;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Error al actualizar en la base de datos: {ex.Message}");
                return false;
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }

        private void Btn_ConsultarDatosProyecto_Click(object sender, EventArgs e)
        {
            SqlDataReader readerConsultarDatosProyecto = null;
            try
            {
                connection.Open();

                string sql = "SELECT NumCli, NombreProyecto, DescripcionCorta, PalabrasSEO, FechaEncargo, FechaFinalizacion FROM Proyectos WHERE Id_proyecto = @Id_proyecto";
                SqlCommand command = new SqlCommand(sql, connection);
                command.Parameters.AddWithValue("@Id_proyecto", int.Parse(Tb_ID_proyecto.Text));

                readerConsultarDatosProyecto = command.ExecuteReader();

                if (readerConsultarDatosProyecto.Read())
                {
                    Tb_NumCli_fk.Text = readerConsultarDatosProyecto.GetInt32(0).ToString();
                    Tb_NombreProyecto.Text = readerConsultarDatosProyecto.GetString(1);
                    Tb_DescripcionCorta.Text = readerConsultarDatosProyecto.GetString(2);
                    Tb_PalabrasSEO.Text = readerConsultarDatosProyecto.GetString(3);
                    dtp_FechaEncargo.Value = readerConsultarDatosProyecto.GetDateTime(4);
                    dtp_FechaFinalizacion.Value = readerConsultarDatosProyecto.GetDateTime(5);
                }
                else
                {
                    MessageBox.Show("No se han encontrado datos para el Proyecto con ID " + Tb_ID_proyecto.Text);
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Error al consultar los datos del Proyecto: " + ex.Message);
            }
            finally
            {
                if (readerConsultarDatosProyecto != null)
                {
                    readerConsultarDatosProyecto.Close();
                    connection.Close();
                }
            }
        }

        private void Btn_ActualizarProyecto_Click(object sender, EventArgs e)
        {
            try
            {
                if (ValidarCamposProyecto(true))
                { 
                    if (ActualizarProyectoEnBD())
                    {
                        this.DialogResult = DialogResult.OK;
                        RefrescarTablaProyectos();
                        LimpiarCamposProyecto();
                    }
                }    
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                this.DialogResult = DialogResult.Cancel;
            }
        }

        private void Btn_CancelarProyecto_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
        }



        /* Seccion Botones Linea Tarea Asignada a proyecto x */
        private void Btn_InsertarLineaTarea_Click(object sender, EventArgs e)
        {
            try
            {
                if (ValidarTodosCamposLineaTarea(true))
                {
                    if (InsertarLineaTareaEnBD())
                    {
                        this.DialogResult = DialogResult.OK;
                        Tb_NumLinea.BackColor = Color.White;
                        Lb_Aviso_LineaTarea.Visible = false;
                        RefrescarTablaLineaTareas();
                        LimpiarCamposLineaTarea();

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                this.DialogResult = DialogResult.Cancel;
            }
        }

        private bool ValidarTodosCamposLineaTarea(Boolean InsertarLineaTarea)
        {
            string mensajeError;
            if (InsertarLineaTarea == true)
            {
                Tb_NumLinea.BackColor = Color.LightGray;
                Tb_NumLinea.Clear();
                Lb_Aviso_LineaTarea.Visible = true;

                if (!ValidarCampoLineaTarea("Id_proyecto", Tb_IdProyecto_fk.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Id proyecto:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoLineaTarea("IdTarea", Tb_IdTarea_fk.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Id tarea:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoLineaTarea("Duracion", Tb_Duracion.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error duracion:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoLineaTarea("Prioridad", Nud_Prioridad.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error prioridad:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }
            else
            {
                if (!ValidarCampoLineaTarea("NumLinea", Tb_NumLinea.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError);
                    return false;
                }

                if (!ValidarCampoLineaTarea("Id_proyecto", Tb_IdProyecto_fk.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Id proyecto:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoLineaTarea("IdTarea", Tb_IdTarea_fk.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error Id tarea:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoLineaTarea("Duracion", Tb_Duracion.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error duracion:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                if (!ValidarCampoLineaTarea("Prioridad", Nud_Prioridad.Text, out mensajeError))
                {
                    MessageBox.Show(mensajeError, "Error prioridad:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }
            return true;
        }

        private bool InsertarLineaTareaEnBD()
        {
            try
            {

                connection.Open();
                string sql = @"INSERT INTO Linea_Tareas_Asignadas(Id_proyecto, IdTarea, Duracion, Prioridad) 
                           VALUES(@Id_proyecto, @IdTarea, @Duracion, @Prioridad)";

                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@Id_proyecto", Convert.ToInt32(Tb_IdProyecto_fk.Text));
                    command.Parameters.AddWithValue("@IdTarea", Convert.ToInt32(Tb_IdTarea_fk.Text));
                    command.Parameters.AddWithValue("@Duracion", Convert.ToInt32(Tb_Duracion.Text));
                    command.Parameters.AddWithValue("@Prioridad", Convert.ToInt32(Nud_Prioridad.Text));

                    int numReg = command.ExecuteNonQuery();

                    if (numReg == 0)
                    {
                        MessageBox.Show("No se ha podido insertar el registro en la tabla Linea_Tareas_Asignadas");
                        return false;
                    }

                    MessageBox.Show("Se ha insertado el registro de la línea de tarea correctamente");
                    Btn_ConsultarPrecioTareaLineaTareaProyectos_Click(null, null);
                   
                    return true;
                }

            }
            catch (SqlException ex)
            {
                if (ex.Message.Contains("proyecto"))
                {
                    MessageBox.Show($"Error al insertar en la base de datos: El error es del id proyecto no existe", "Error id proyecto:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
                else if(ex.Message.Contains("tarea"))
                {
                    MessageBox.Show($"Error al insertar en la base de datos:  El error es del id tarea no existe","Error id tarea:", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
                return false;
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                    connection.Close();
            }
        }

        private bool ActualizarLineaTareaEnBD()
        {
            try
            {
                connection.Open();

                string sql = @"UPDATE Linea_Tareas_Asignadas 
                      SET Id_proyecto = @Id_proyecto, 
                          IdTarea = @IdTarea,
                          Duracion = @Duracion,
                          Prioridad = @Prioridad 
                      WHERE NumLinea = @NumLinea";

                using (SqlCommand commandBD1 = new SqlCommand(sql, connection))
                {
                    commandBD1.Parameters.AddWithValue("@NumLinea", Convert.ToInt32(Tb_NumLinea.Text));
                    commandBD1.Parameters.AddWithValue("@Id_proyecto", Convert.ToInt32(Tb_IdProyecto_fk.Text));
                    commandBD1.Parameters.AddWithValue("@IdTarea", Convert.ToInt32(Tb_IdTarea_fk.Text));
                    commandBD1.Parameters.AddWithValue("@Duracion", Convert.ToInt32(Tb_Duracion.Text));
                    commandBD1.Parameters.AddWithValue("@Prioridad", Convert.ToInt32(Nud_Prioridad.Text));

                    int numReg = commandBD1.ExecuteNonQuery();

                    if (numReg == 0)
                    {
                        MessageBox.Show("No se ha podido actualizar el registro en la tabla Linea_Tareas_Asignadas");
                        return false;
                    }
                    else
                    {
                        RefrescarTablaLineaTareas();
                        Btn_ConsultarPrecioTareaLineaTareaProyectos_Click(null, null);
                        MessageBox.Show($"Se ha actualizado {numReg} registro de línea de tarea correctamente");
                        return true;
                    }

                    
                }
            }
            catch (SqlException)
            {
                MessageBox.Show($"Error al actualizar en la base de datos: el id de tarea no existe");
                return false;
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                    connection.Close();
            }
        }

        private void Btn_EliminarLineaTarea_Click(object sender, EventArgs e)
        {
            Btn_ConsultarDatosLineaTarea_Click(sender, e);
            connection.Open();

            try
            {
                if (IsCodigoLineaTareaRegistrada(Tb_NumLinea.Text))
                {
                    if (MessageBox.Show($"¿Quieres confirmar la eliminación de la línea de tarea con NumLinea {Tb_NumLinea.Text}?",
                                      "Confirmación", MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        string sql = "DELETE FROM Linea_Tareas_Asignadas WHERE NumLinea = @NumLinea";
                        using (SqlCommand commandEliminar = new SqlCommand(sql, connection))
                        {
                            commandEliminar.Parameters.AddWithValue("@NumLinea", Convert.ToInt32(Tb_NumLinea.Text));
                            int numReg = commandEliminar.ExecuteNonQuery();

                            if (numReg == 0)
                            {
                                MessageBox.Show("No se ha podido eliminar el registro de la línea de tarea");
                            }
                            else
                            {
                                RefrescarTablaLineaTareas();
                                MessageBox.Show($"Se ha eliminado {numReg} línea de tarea correctamente");
                                Btn_ConsultarPrecioTareaLineaTareaProyectos_Click(null, null);
                               
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Has cancelado la acción.");
                    }
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Error al eliminar los datos de la línea de tarea: {ex.Message}");
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
                LimpiarCamposLineaTarea();
            }
        }

        private void Btn_ConsultarDatosLineaTarea_Click(object sender, EventArgs e)
        {
            SqlDataReader readerConsultarDatosLineaTarea = null;
            try
            {
                connection.Open();

                string sql = @"SELECT Id_proyecto, IdTarea, Duracion, Prioridad 
                      FROM Linea_Tareas_Asignadas 
                      WHERE NumLinea = @NumLinea";

                using (SqlCommand commandConsultarDatosLineaTarea = new SqlCommand(sql, connection))
                {
                    commandConsultarDatosLineaTarea.Parameters.AddWithValue("@NumLinea", Convert.ToInt32(Tb_NumLinea.Text));
                    readerConsultarDatosLineaTarea = commandConsultarDatosLineaTarea.ExecuteReader();

                    if (readerConsultarDatosLineaTarea.Read())
                    {
                        Tb_IdProyecto_fk.Text = readerConsultarDatosLineaTarea.GetInt32(0).ToString();
                        Tb_IdTarea_fk.Text = readerConsultarDatosLineaTarea.GetInt32(1).ToString();
                        Tb_Duracion.Text = readerConsultarDatosLineaTarea.GetInt32(2).ToString();
                        Nud_Prioridad.Text = readerConsultarDatosLineaTarea.GetInt32(3).ToString();
                    }
                    else
                    {
                        MessageBox.Show("No se han encontrado datos para el número de línea introducido");
                    }
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Error al consultar los datos de la línea de tarea: {ex.Message}");
            }
            finally
            {
                if (readerConsultarDatosLineaTarea != null)
                {
                    readerConsultarDatosLineaTarea.Close();
                    if (connection.State == System.Data.ConnectionState.Open)
                    {
                        connection.Close();
                    }
                }
                if (connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }


        private void Btn_ConsultarPrecioTareaLineaTareaProyectos_Click(object sender, EventArgs e)
        {
      
            if (!IsCodigoProyectoRegistrado(Tb_IdProyecto_fk.Text))
            {
                MessageBox.Show("Por favor, ingrese un ID de proyecto válido.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                int idProyecto = Convert.ToInt32(Tb_IdProyecto_fk.Text);
                if (connection.State == System.Data.ConnectionState.Closed)
                {
                    connection.Open();
                }

                string sql = @"SELECT lta.Id_proyecto, 
                                       SUM((t.PrecioTarea * lta.Duracion) + (t.PrecioTarea * t.IvaTarea / 100)) AS PrecioTotalConIVA
                                FROM Linea_Tareas_Asignadas lta
                                INNER JOIN Tareas t ON lta.IdTarea = t.IdTarea
                                WHERE lta.Id_proyecto = @id_proyecto 
                                GROUP BY lta.Id_proyecto;";

                using (SqlCommand commandConsultarPrecioTareaLineaProyectos = new SqlCommand(sql, connection))
                {
                    
                    commandConsultarPrecioTareaLineaProyectos.Parameters.AddWithValue("@id_proyecto", idProyecto);

                    using (SqlDataReader readerConsultarPrecioTareaLienaProyectos = commandConsultarPrecioTareaLineaProyectos.ExecuteReader())
                    {
                        if (readerConsultarPrecioTareaLienaProyectos.Read())
                        {
                            int idProyectoLeido = readerConsultarPrecioTareaLienaProyectos.GetInt32(0);
                            Decimal precioTotal = readerConsultarPrecioTareaLienaProyectos.GetDecimal(1);

                            if (precioTotal > 0)
                            {
                                readerConsultarPrecioTareaLienaProyectos.Close();
                                ActualizarPrecioTotalProyectoEnBD(idProyectoLeido, precioTotal);
                                RefrescarTablaProyectos();
                            }
                            else
                            {
                                MessageBox.Show("El precio total calculado es 0 o nulo. No se actualizará en la base de datos.");
                            }

                        }
                        else
                        {
                            readerConsultarPrecioTareaLienaProyectos.Close();
                            ActualizarPrecioTotalProyectoEnBD(idProyecto, 0.00m);
                            RefrescarTablaProyectos();
                        }

                    }
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Error al consultar los datos del proyecto: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }


            }
        }

        private void Btn_ActualizarLineaTarea_Click(object sender, EventArgs e)
        {
            try
            {
                if (ValidarTodosCamposLineaTarea(false))
                {
                    if (ActualizarLineaTareaEnBD())
                    {
                        this.DialogResult = DialogResult.OK;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                this.DialogResult = DialogResult.Cancel;
            }
            finally
            {
                if (connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
                LimpiarCamposLineaTarea();
            }
        }

        private void Btn_CancelarLineaTarea_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
        }



        private void LimpiarCamposLineaTarea()
        {
            Tb_NumLinea.Clear();
            Tb_IdProyecto_fk.Clear();
            Tb_IdTarea_fk.Clear();
            Tb_Duracion.Clear();
            Nud_Prioridad.Value = 0;
        }

        private void LimpiarCamposTarea()
        {
            Tb_ID_Tarea.Clear();  Tb_TituloTarea.Clear();  Tb_DescripcionTarea.Clear();  Tb_PrecioTarea.Clear(); Cb_IVA_Tarea.SelectedIndex = -1;
        }


        private void LimpiarCamposCliente()
        {
            Tb_NumCli.Clear(); Tb_NombreCli.Clear(); Tb_CodigoPostal.Clear(); Tb_Pais.Clear(); Tb_Provincia.Clear(); Tb_Calle.Clear();
            Tb_Telefono1.Clear(); Tb_Telefono2.Clear(); Tb_Telefono3.Clear();
        }

        private void LimpiarCamposProyecto()
        {
            Tb_ID_proyecto.Clear(); Tb_NumCli_fk.Clear(); Tb_NombreProyecto.Clear(); Tb_DescripcionCorta.Clear(); Tb_PalabrasSEO.Clear();
            dtp_FechaEncargo.Value = DateTime.Now; dtp_FechaFinalizacion.Value = DateTime.Now;
        }



        private Boolean IsCodigoTareaRegistrada(String codigo)
        {
            SqlDataReader readerActualizarDatos = null;
            try
            {
                // Utilizando parámetros para evitar inyecciones SQL
                string sql = "SELECT IdTarea FROM Tareas WHERE IdTarea = @idTarea;";
                SqlCommand commando = new SqlCommand(sql, connection);
                commando.Parameters.AddWithValue("@idTarea", codigo);

                readerActualizarDatos = commando.ExecuteReader();

                if (readerActualizarDatos.Read())
                {
                    // Procesar los resultados, por ejemplo:
                    int IdTarea_aux = readerActualizarDatos.GetInt32(0);
                    return true;
                }
            }
            catch (SqlException ex)
            {
                // Manejar la excepción, por ejemplo, mostrar un mensaje de error al usuario
                MessageBox.Show("Error al consultar los datos iscodigoTareaRegistrada: " + ex.Message);
            }
            catch (InvalidOperationException)
            {
                return false;
            }
            finally
            {
                readerActualizarDatos?.Close();
            }
            return false;
        }

        private Boolean IsCodigoClienteRegistrado(String codigo)
        {
            SqlDataReader readerActualizarDatos = null;
            try
            {
                // Utilizando parámetros para evitar inyecciones SQL
                string sql = "SELECT * FROM Clientes WHERE NumCli = @NumCli;";
                SqlCommand commando = new SqlCommand(sql, connection);
                commando.Parameters.AddWithValue("@NumCli", codigo);

                readerActualizarDatos = commando.ExecuteReader();

                if (readerActualizarDatos.Read())
                {
                    // Procesar los resultados, por ejemplo:
                    int NumCli_aux = readerActualizarDatos.GetInt32(0);
                    return true;
                }
                return false;
            }
            catch (SqlException ex)
            {
                // Manejar la excepción, por ejemplo, mostrar un mensaje de error al usuario
                MessageBox.Show("Error al consultar los datos iscodigoClienteRegistrado: " + ex.Message);
            }
            catch (InvalidOperationException)
            {
                return false;
            }
            finally
            {

                    readerActualizarDatos?.Close();
                
            }
            return false;
        }


        private Boolean IsCodigoLineaTareaRegistrada(String codigo)
        {
            SqlDataReader readerActualizarDatos = null;
            try
            {
                // Utilizando parámetros para evitar inyecciones SQL
                string sql = "SELECT NumLinea FROM Linea_Tareas_Asignadas WHERE NumLinea = @NumLinea;";
                SqlCommand commando = new SqlCommand(sql, connection);
                commando.Parameters.AddWithValue("@NumLinea", codigo);

                readerActualizarDatos = commando.ExecuteReader();

                if (readerActualizarDatos.Read())
                {
                    // Procesar los resultados, por ejemplo:
                    int NumLineaTarea_aux = readerActualizarDatos.GetInt32(0);
                    return true;
                }
            }
            catch (SqlException ex)
            {
                // Manejar la excepción, por ejemplo, mostrar un mensaje de error al usuario
                MessageBox.Show("Error al consultar los datos isCodigoLineaTareaRegistrada: " + ex.Message);
            }
            catch (InvalidOperationException)
            {
                return false;
            }
            finally
            { 
               readerActualizarDatos?.Close();
            }
            return false;
        }

        private Boolean IsCodigoProyectoRegistrado(String codigo)
        {
            SqlDataReader readerActualizarDatos = null;
            try
            {
                // Utilizando parámetros para evitar inyecciones SQL
                string sql = "SELECT * FROM Proyectos WHERE Id_proyecto = @Id_proyecto;";
                SqlCommand commando = new SqlCommand(sql, connection);
                commando.Parameters.AddWithValue("@Id_proyecto", codigo);

                readerActualizarDatos = commando.ExecuteReader();

                if (readerActualizarDatos.Read())
                {
                    // Procesar los resultados, por ejemplo:
                    int Id_proyecto = readerActualizarDatos.GetInt32(0);
                    return true;
                }
            }
            catch (SqlException ex)
            {
                // Manejar la excepción, por ejemplo, mostrar un mensaje de error al usuario
                MessageBox.Show("Error al consultar los datos iscodigoProyectoRegistrado: " + ex.Message);
            }
            catch (InvalidOperationException)
            {
                return false;
            }
            finally
            {
                readerActualizarDatos?.Close();
                
            }
            return false;
        }


        private void BtnSalir_Click(object sender, EventArgs e)
        {
            this.Close();
        }


        private void Form1_Load(object sender, EventArgs e)
        {
            RefrescarTablaTareas(); RefrescarTablaClientes(); RefrescarTablaLineaTareas();   RefrescarTablaProyectos();
        }

        private void RefrescarTablaTareas()
        {
            string sql = "SELECT * FROM Tareas";
            SqlDataAdapter adapter = new SqlDataAdapter(sql, connection);
            DataTable table = new DataTable();
            adapter.Fill(table);
            if (table.Rows.Count > 0)
            {
                
                tablaTareas.DataSource = table;
            }
            else
            {
                tablaTareas.DataSource = table;
            }
        }

        private void RefrescarTablaClientes()
        {
            string sql = "SELECT * FROM Clientes";
            SqlDataAdapter adapter = new SqlDataAdapter(sql, connection);
            DataTable table = new DataTable();
            adapter.Fill(table);
            if (table.Rows.Count > 0)
            {
                tablaClientes.DataSource = table;
            }
            else
            {
                tablaClientes.DataSource = table;
            }
        }

        private void RefrescarTablaLineaTareas()
        {
            string sql = "SELECT * FROM Linea_Tareas_Asignadas";
            SqlDataAdapter adapter = new SqlDataAdapter(sql, connection);
            DataTable table = new DataTable();
            adapter.Fill(table);
            if (table.Rows.Count > 0)
            {
                tablaLineaTareas.DataSource = table;
            }
            else
            {
                tablaLineaTareas.DataSource = table;
            }
        }

        private void RefrescarTablaProyectos()
        {
            string sql = "SELECT * FROM Proyectos";
            SqlDataAdapter adapter = new SqlDataAdapter(sql, connection);
            DataTable table = new DataTable();
            adapter.Fill(table);
            if (table.Rows.Count > 0)
            {
                tablaProyectos.DataSource = table;
            }
            else
            {
                tablaProyectos.DataSource = table;
            }
        }

        private void Tb_tfno1_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Tb_tfno2_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Tb_tfno3_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Tb_NumCli_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Tb_CodigoPostal_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Tb_ID_proyecto_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Tb_NumCli_fk_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Tb_ID_Tarea_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Cb_IVA_Tarea_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Tb_NumLinea_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Tb_IdProyecto_fk_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Tb_IdTarea_fk_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Tb_Duracion_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void Nud_Prioridad_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private bool ValidarCampoCliente(string nombre, string valor, out string mensaje)
        {
            var (pattern, errorMessage) = validacionesCliente[nombre];
            if (!Regex.IsMatch(valor, pattern))
            {
                mensaje = errorMessage;
                return false;
            }
            mensaje = string.Empty;
            return true;
        }

        private bool ValidarCampoProyecto(string nombre, string valor, out string mensaje)
        {
            var (pattern, errorMessage) = validacionesProyecto[nombre];
            if (!Regex.IsMatch(valor, pattern))
            {
                mensaje = errorMessage;
                return false;
            }
            mensaje = string.Empty;
            return true;
        }

        private bool ValidarCampoTarea(string nombre, string valor, out string mensaje)
        {
            var (pattern, errorMessage) = validacionesTarea[nombre];
            if (!Regex.IsMatch(valor, pattern))
            {
                mensaje = errorMessage;
                return false;
            }
            mensaje = string.Empty;
            return true;
        }

        private bool ValidarCampoLineaTarea(string nombre, string valor, out string mensaje)
        {
            var (pattern, errorMessage) = validacionesLineaTarea[nombre];
            if (!Regex.IsMatch(valor, pattern))
            {
                mensaje = errorMessage;
                return false;
            }
            mensaje = string.Empty;
            return true;
        }

    }
}
