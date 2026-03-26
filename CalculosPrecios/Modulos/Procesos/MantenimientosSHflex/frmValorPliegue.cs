using CalculosPrecios;
using CalculosPrecios.Conexión;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace CálculosPrecios.Modulos.Procesos.MantenimientosSHflex
{
    public partial class frmValorPliegue : Form
    {
        public frmValorPliegue()
        {
            InitializeComponent();
        }

        //Drag Form
        [DllImport("user32.DLL", EntryPoint = "ReleaseCapture")]
        private extern static void ReleaseCapture();

        [DllImport("user32.DLL", EntryPoint = "SendMessage")]
        private extern static void SendMessage(System.IntPtr hWnd, int wMsg, int wParam, int LParam);

        private void panel23_MouseDown(object sender, MouseEventArgs e)
        {
            ReleaseCapture();
            SendMessage(this.Handle, 0x112, 0xf012, 0);
        }

        private void frmValorPliegue_Load(object sender, EventArgs e)
        {
            CargarDatos();
        }

        public void CargarDatos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdPliegues AS CODIGO, SiDescripcion AS [VALOR SI], NoDescripcion AS [VALOR NO],FechaRegistro AS FECHA FROM MallasCostoSflex_Pliegues WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 64;
            datalistado.Columns[1].Width = 150;
            datalistado.Columns[2].Width = 150;
            datalistado.Columns[3].Width = 150;
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "AGREGAR")
            {
                txtDescripcionSi.ReadOnly = false;
                txtDescripcionSi.Enabled = true;
                txtDescripcionNo.ReadOnly = false;
                txtDescripcionNo.Enabled = true;
                btnRegresar.Text = "REGRESAR";
                btnGuardar.Visible = true;
            }
            else
            {
                txtDescripcionSi.ReadOnly = true;
                txtDescripcionSi.Enabled = false;
                txtDescripcionNo.ReadOnly = true;
                txtDescripcionNo.Enabled = false;
                btnRegresar.Text = "AGREGAR";
                btnGuardar.Visible = false;
                txtDescripcionNo.Text = "";
                txtDescripcionSi.Text = "";
                txtCodigo.Text = "";
            }
        }

        private void btnGuardar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea agregar este dato?", "Agregar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtDescripcionSi.Text != "" || txtDescripcionNo.Text!= "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("InsertarValoresPliegues_Sflex", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@dessi", txtDescripcionSi.Text);
                        cmd.Parameters.AddWithValue("@desno", txtDescripcionNo.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Dato", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresPliegue");
                        cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        
                        txtDescripcionSi.ReadOnly = true;
                        txtDescripcionSi.Enabled = false;
                        txtDescripcionNo.ReadOnly = true;
                        txtDescripcionNo.Enabled = false;
                        btnRegresar.Text = "AGREGAR";
                        btnGuardar.Visible = false;
                        txtDescripcionNo.Text = "";
                        txtDescripcionSi.Text = "";
                        txtCodigo.Text = "";
                    }
                    else
                    {
                        MessageBox.Show("Porfavor ingrese un dato valido para poder registrar", "Agregar Dato", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtDescripcionSi_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if ((e.KeyChar == '.') && ((sender as TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }
        }

        private void txtDescripcionNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if ((e.KeyChar == '.') && ((sender as TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }
        }
    }
}
