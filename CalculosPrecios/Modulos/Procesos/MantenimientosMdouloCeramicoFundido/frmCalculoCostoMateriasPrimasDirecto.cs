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

namespace CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido
{
    public partial class frmCalculoCostoMateriasPrimasDirecto : Form
    {
        public frmCalculoCostoMateriasPrimasDirecto()
        {
            InitializeComponent();
        }

        //Drag Form
        [DllImport("user32.DLL", EntryPoint = "ReleaseCapture")]
        private extern static void ReleaseCapture();

        [DllImport("user32.DLL", EntryPoint = "SendMessage")]
        private extern static void SendMessage(System.IntPtr hWnd, int wMsg, int wParam, int LParam);

        private void btnCerrar_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void panel23_MouseDown(object sender, MouseEventArgs e)
        {
            ReleaseCapture();
            SendMessage(this.Handle, 0x112, 0xf012, 0);
        }

        private void frmCalculoCostoMateriasPrimasDirecto_Load(object sender, EventArgs e)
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
            da = new SqlDataAdapter("SELECT IdTablaCalculosCostoMateriaPrimaDirecta AS [CÓDIGO], Codigo AS [C. PRODUCTO], Descripcion AS [PRODUCTO], Magnitud AS [MAGNITUD], Precio AS [PRECIO]  FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoMateriaPrimaDirecto WHERE Estado = 1 AND Orden IN (2,3,4,5,10)", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 90;
            datalistado.Columns[1].Width = 110;
            datalistado.Columns[2].Width = 250;
            datalistado.Columns[3].Width = 110;
            datalistado.Columns[4].Width = 110;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtCodigoProducto.Text = datalistado.SelectedCells[1].Value.ToString();
            txtProducto.Text = datalistado.SelectedCells[2].Value.ToString();
            txtMagnitud.Text = datalistado.SelectedCells[3].Value.ToString();
            txtPrecio.Text = datalistado.SelectedCells[4].Value.ToString();

            txtCodigoProducto.ReadOnly = true;
            txtCodigoProducto.Enabled = false;
            txtProducto.ReadOnly = true;
            txtProducto.Enabled = false;
            txtMagnitud.ReadOnly = true;
            txtMagnitud.Enabled = false;
            txtPrecio.ReadOnly = true;
            txtPrecio.Enabled = false;
            btnRegresar.Text = "HABILITAR";

            btnModificar.Visible = false;
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtCodigoProducto.ReadOnly = false;
                txtCodigoProducto.Enabled = true;
                txtProducto.ReadOnly = false;
                txtProducto.Enabled = true;
                txtMagnitud.ReadOnly = false;
                txtMagnitud.Enabled = true;
                txtPrecio.ReadOnly = false;
                txtPrecio.Enabled = true;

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
                txtCodigoProducto.ReadOnly = true;
                txtCodigoProducto.Enabled = false;
                txtProducto.ReadOnly = true;
                txtProducto.Enabled = false;
                txtMagnitud.ReadOnly = true;
                txtMagnitud.Enabled = false;
                txtPrecio.ReadOnly = true;
                txtPrecio.Enabled = false;
                btnRegresar.Text = "HABILITAR";
                txtCodigoProducto.Text = "";
                txtProducto.Text = "";
                txtMagnitud.Text = "";
                txtPrecio.Text = "";
                txtCodigo.Text = "";

                btnModificar.Visible = false;
            }
        }

        private void btnModificar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea editar este dato?", "Editar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text != "" && txtCodigoProducto.Text != "" && txtProducto.Text != "" && txtMagnitud.Text != "" && txtPrecio.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarCalculoCostoMateriaPrimaDirecto_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idcostoMateriPrimaDirecta", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@codigoProducto", txtCodigoProducto.Text);
                        cmd.Parameters.AddWithValue("@producto", txtProducto.Text);
                        cmd.Parameters.AddWithValue("@magnitud", txtMagnitud.Text);
                        cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato editado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmCalculoCostoMateriaPrimaDirecto - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Edición de un registro número --> " + txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtCodigoProducto.ReadOnly = true;
                        txtCodigoProducto.Enabled = false;
                        txtProducto.ReadOnly = true;
                        txtProducto.Enabled = false;
                        txtMagnitud.ReadOnly = true;
                        txtMagnitud.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtCodigoProducto.Text = "";
                        txtProducto.Text = "";
                        txtMagnitud.Text = "";
                        txtPrecio.Text = "";
                        txtCodigo.Text = "";

                        btnModificar.Visible = false;
                    }
                    else
                    {
                        MessageBox.Show("Por favor, ingrese un dato válido para poder editar", "Editar Valor", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
    }
}
