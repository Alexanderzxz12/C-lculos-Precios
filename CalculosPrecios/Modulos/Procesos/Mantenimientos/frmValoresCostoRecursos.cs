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

namespace CálculosPrecios.Modulos.Procesos.Mantenimientos
{
    public partial class frmValoresCostoRecursos : Form
    {
        bool DetalleRepetidocod = false;

        public frmValoresCostoRecursos()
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

        private void frmValoresCostoRecursos_Load(object sender, EventArgs e)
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
            da = new SqlDataAdapter("SELECT IdCostosRecursos AS CODIGO, Descripcion AS CONCEPTO, Costo1 AS [COSTO 1], Costo2 AS [COSTO 2],FechaRegistro AS FECHA FROM MallasAcero_CostosRecursos WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 60;
            datalistado.Columns[1].Width = 90;
            datalistado.Columns[2].Width = 90;
            datalistado.Columns[3].Width = 85;
            datalistado.Columns[4].Width = 85;
        }

        public void ColorCodigo()
        {
            foreach (DataGridViewRow datorecuperado in datalistado.Rows)
            {
                String codigoDatoRecuperado = datorecuperado.Index.ToString();
                string codigo = Convert.ToString(datorecuperado.Cells["CONCEPTO"].Value);
                if (codigo == txtConcepto.Text)
                {
                    txtConcepto.ForeColor = Color.Red;
                    DetalleRepetidocod = true;
                    return;
                }
                else
                {
                    txtConcepto.ForeColor = Color.Green;
                    DetalleRepetidocod = false;
                }
            }
            return;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtConcepto.Text = datalistado.SelectedCells[1].Value.ToString();
            txtCosto1.Text = datalistado.SelectedCells[2].Value.ToString();
            txtCosto2.Text = datalistado.SelectedCells[3].Value.ToString();
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtConcepto.ReadOnly = false;
                txtConcepto.Enabled = true;
                txtCosto1.ReadOnly = false;
                txtCosto1.Enabled = true;
                txtCosto2.ReadOnly = false;
                txtCosto2.Enabled = true;

                if (txtCodigo.Text == "")
                {

                }
                else
                {
                    btnModificar.Visible = true;
                }

                btnRegresar.Text = "DESHABILITAR";
            }
            else
            {
                txtConcepto.ReadOnly = true;
                txtConcepto.Enabled = false;
                txtCosto1.ReadOnly = true;
                txtCosto1.Enabled = false;
                txtCosto2.ReadOnly = true;
                txtCosto2.Enabled = false;
                btnRegresar.Text = "HABILITAR";
                txtConcepto.Text = "";
                txtCosto1.Text = "";
                txtCosto2.Text = "";
                txtCodigo.Text = "";
            }
        }

        private void btnModificar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente deseae Reemplazar este dato?", "Editar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtConcepto.Text != "" || txtCosto1.Text != "" || txtCosto2.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarValoresCostoRecursos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@id", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@concepto", txtConcepto.Text);
                        cmd.Parameters.AddWithValue("@costo1", txtCosto1.Text);
                        cmd.Parameters.AddWithValue("@costo2", txtCosto2.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresCostoRecursos");
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtConcepto.ReadOnly = true;
                        txtConcepto.Enabled = false;
                        txtCosto1.ReadOnly = true;
                        txtCosto1.Enabled = false;
                        txtCosto2.ReadOnly = true;
                        txtCosto2.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtConcepto.Text = "";
                        txtCosto1.Text = "";
                        txtCosto2.Text = "";
                        txtCodigo.Text = "";
                    }
                    else
                    {
                        MessageBox.Show("Porfavor seleccione un dato valido para poder editarlo", "Editar Dato", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void btnEliminar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea Eliminar este dato?", "Eliminar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtConcepto.Text != "" || txtCosto1.Text != "" || txtCosto2.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EliminarValoresCostoRecursos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@id", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Eliminar Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato Eliminado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresCostoRecursos");
                        cmd.Parameters.AddWithValue("@accion", "Eliminar Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtConcepto.ReadOnly = true;
                        txtConcepto.Enabled = false;
                        txtCosto1.ReadOnly = true;
                        txtCosto1.Enabled = false;
                        txtCosto2.ReadOnly = true;
                        txtCosto2.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtConcepto.Text = "";
                        txtCosto1.Text = "";
                        txtCosto2.Text = "";
                        txtCodigo.Text = "";
                    }
                    else
                    {
                        MessageBox.Show("Porfavor seleccione un dato valido para poder Eliminarlo", "Eliminar Dato", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtConcepto_TextChanged(object sender, EventArgs e)
        {
            ColorCodigo();
        }

        private void txtCosto1_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCosto2_KeyPress(object sender, KeyPressEventArgs e)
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
