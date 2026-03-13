using System;
using System.Data;
using System.Data.OleDb;
using System.Windows.Forms;

namespace AlmacenesHarapiento
{
    public partial class Form1 : Form
    {
        OleDbConnection conBD = new OleDbConnection();
        string sAccion = "";

        public Form1()
        {
            InitializeComponent();
        }

        public void abrirConexion()
        {
            try
            {
                if (conBD.State != ConnectionState.Open)
                {
                    string rutaBD = @"C:\Users\MINEDUCYT\Desktop\Profe arcides\Practica 3\AlmacenesHarapiento\AlmacenesHarapiento\Trajes.accdb";

                    conBD.ConnectionString =
                    @"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + rutaBD + ";";


                    conBD.Open();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error de conexión: " + ex.Message);
            }
        }

        public void cerrarConexion()
        {
            if (conBD.State == ConnectionState.Open)
            {
                conBD.Close();
            }
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            abrirConexion();
            activarAcciones();
        }

        private void activarAcciones()
        {
            butConsulta.Enabled = true;
            butAlta.Enabled = true;
            butBaja.Enabled = true;
            butModificacion.Enabled = true;

            butAceptar.Enabled = false;
            butCancelar.Enabled = false;

            sAccion = "";
        }

        private void desactivarAcciones()
        {
            butConsulta.Enabled = false;
            butAlta.Enabled = false;
            butBaja.Enabled = false;
            butModificacion.Enabled = false;

            butAceptar.Enabled = true;
            butCancelar.Enabled = true;
        }

        private void butConsulta_Click(object sender, EventArgs e)
        {
            sAccion = "Consulta";
            desactivarAcciones();
        }

        private void butAlta_Click(object sender, EventArgs e)
        {
            sAccion = "Alta";
            desactivarAcciones();
        }

        private void butBaja_Click(object sender, EventArgs e)
        {
            sAccion = "Baja";
            desactivarAcciones();
        }

        private void butModificacion_Click(object sender, EventArgs e)
        {
            sAccion = "Modificacion";
            desactivarAcciones();
        }

        private void butCancelar_Click(object sender, EventArgs e)
        {
            activarAcciones();
        }

        private void butSalir_Click(object sender, EventArgs e)
        {
            cerrarConexion();
            this.Close();
        }

        private void butAceptar_Click(object sender, EventArgs e)
        {
            abrirConexion();

            try
            {
                if (sAccion == "Consulta")
                {
                    string sql = "SELECT * FROM Trajes WHERE Codigo=?";

                    OleDbCommand cmd = new OleDbCommand(sql, conBD);
                    cmd.Parameters.AddWithValue("@Codigo", txtCodigo.Text);

                    OleDbDataReader dr = cmd.ExecuteReader();

                    if (dr.Read())
                    {
                        txtPrecio.Text = dr["Precio"].ToString();
                        txtDescuento.Text = dr["Descuento"].ToString();
                        txtPrecioFinal.Text = dr["PrecioFinal"].ToString();
                    }
                    else
                    {
                        MessageBox.Show("Registro no encontrado");
                    }
                }

                if (sAccion == "Alta")
                {
                    double precio = Convert.ToDouble(txtPrecio.Text);
                    double descuento;
                    double precioFinal;

                    if (precio > 2500)
                        descuento = precio * 0.25;
                    else
                        descuento = precio * 0.08;

                    precioFinal = precio - descuento;

                    txtDescuento.Text = descuento.ToString();
                    txtPrecioFinal.Text = precioFinal.ToString();

                    string sql = "INSERT INTO Trajes (Precio, Descuento, PrecioFinal) VALUES (?,?,?)";

                    OleDbCommand cmd = new OleDbCommand(sql, conBD);

                    cmd.Parameters.AddWithValue("@Precio", precio);
                    cmd.Parameters.AddWithValue("@Descuento", descuento);
                    cmd.Parameters.AddWithValue("@PrecioFinal", precioFinal);

                    cmd.ExecuteNonQuery();

                    MessageBox.Show("Registro guardado");
                }

                if (sAccion == "Modificacion")
                {
                    string sql = "UPDATE Trajes SET Precio=?, Descuento=?, PrecioFinal=? WHERE Codigo=?";

                    OleDbCommand cmd = new OleDbCommand(sql, conBD);

                    cmd.Parameters.AddWithValue("@Precio", txtPrecio.Text);
                    cmd.Parameters.AddWithValue("@Descuento", txtDescuento.Text);
                    cmd.Parameters.AddWithValue("@PrecioFinal", txtPrecioFinal.Text);
                    cmd.Parameters.AddWithValue("@Codigo", txtCodigo.Text);

                    cmd.ExecuteNonQuery();

                    MessageBox.Show("Registro modificado");
                }

                if (sAccion == "Baja")
                {
                    string sql = "DELETE FROM Trajes WHERE Codigo=?";

                    OleDbCommand cmd = new OleDbCommand(sql, conBD);

                    cmd.Parameters.AddWithValue("@Codigo", txtCodigo.Text);

                    cmd.ExecuteNonQuery();

                    MessageBox.Show("Registro eliminado");
                }

                activarAcciones();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
        }
    }
}