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

namespace CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues
{
    public partial class frmValoresRecursosDiametro : Form
    {
        public frmValoresRecursosDiametro()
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

        private void frmValoresRecursosDiametro_Load(object sender, EventArgs e)
        {
            CargarDiametros();
            CargarDatos();
        }

        public void CargarDiametros()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroAlambre, Descripcion, DescripcionEs FROM MallasTermofundidasHflex_DiametroAlambre WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiametro.DisplayMember = "Descripcion";
            cboDiametro.ValueMember = "IdDiametroAlambre";
            DataRow row = dt.Rows[0];
            txtDescripcionAlambreSeleccionado.Text = System.Convert.ToString(row["DescripcionEs"]);
            cboDiametro.DataSource = dt;
        }

        private void cboDiametro_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroAlambre, Descripcion, DescripcionEs FROM MallasTermofundidasHflex_DiametroAlambre WHERE Estado = 1 AND IdDiametroAlambre = @id", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboDiametro.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                txtDescripcionAlambreSeleccionado.Text = System.Convert.ToString(row["DescripcionEs"]);
            }
        }

        public void CargarDatos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdRecursosDiametroAlambre AS [CÓDIGO], DIA.Descripcion [DIÁMETRO], DIA.DescripcionEs AS [DESCRIPCIÓN],MedidasVarillas AS [M. VARILLAS],MedidaPeso AS [M. PESO],Precio AS [PRECIO],RDIA.FechaRegistro [FECHA], DIA.IdDiametroAlambre  FROM[CalBD].[dbo].[MallasTermofundidasHflex_RecursosDiametroAlambre] RDIA INNER JOIN MallasTermofundidasHflex_DiametroAlambre DIA ON DIA.IdDiametroAlambre = RDIA.IdDiametro", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 76;
            datalistado.Columns[1].Width = 110;
            datalistado.Columns[2].Width = 400;
            datalistado.Columns[3].Width = 110;
            datalistado.Columns[4].Width = 110;
            datalistado.Columns[5].Width = 110;
            datalistado.Columns[6].Width = 110;
            datalistado.Columns[7].Visible = false;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            cboDiametro.SelectedValue = datalistado.SelectedCells[7].Value.ToString();
            txtMedidaVarilla.Text = datalistado.SelectedCells[3].Value.ToString();
            txtMedidaPeso.Text = datalistado.SelectedCells[4].Value.ToString();
            txtPrecio.Text = datalistado.SelectedCells[5].Value.ToString();
            txtDescripcionAlambreSeleccionado.Text = datalistado.SelectedCells[2].Value.ToString();
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtMedidaVarilla.ReadOnly = false;
                txtMedidaVarilla.Enabled = true;
                txtMedidaPeso.ReadOnly = false;
                txtMedidaPeso.Enabled = true;
                txtPrecio.ReadOnly = false;
                txtPrecio.Enabled = true;

                if (txtCodigo.Text == "")
                {
                    btnGuardar.Visible = true;
                }
                else
                {
                    btnModificar.Visible = true;
                }

                btnRegresar.Text = "DESHABILITAR";
            }
            else
            {
                txtMedidaVarilla.ReadOnly = true;
                txtMedidaVarilla.Enabled = false;
                txtMedidaPeso.ReadOnly = true;
                txtMedidaPeso.Enabled = false;
                txtPrecio.ReadOnly = true;
                txtPrecio.Enabled = false;
                btnRegresar.Text = "HABILITAR";
                txtMedidaVarilla.Text = "";
                txtMedidaPeso.Text = "";
                txtPrecio.Text = "";
                txtCodigo.Text = "";
            }
        }

        private void btnGuardar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente deseae Guardar este dato?", "Agregar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text == "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("InsertarValorRecursosDiametroAlambre_HflexPliegue", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@iddiemtro", cboDiametro.SelectedValue.ToString());
                        cmd.Parameters.AddWithValue("@medidasvarillas", txtMedidaVarilla.Text);
                        cmd.Parameters.AddWithValue("@medidapeso", txtMedidaPeso.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecharegistro", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "NUEVO REGISTRO");
                        cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);

                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresDiametroAlambres");
                        cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtMedidaVarilla.ReadOnly = true;
                        txtMedidaVarilla.Enabled = false;
                        txtMedidaPeso.ReadOnly = true;
                        txtMedidaPeso.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtMedidaVarilla.Text = "";
                        txtMedidaPeso.Text = "";
                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                        txtPrecio.Text = "";
                        txtCodigo.Text = "";
                    }
                    else
                    {
                        MessageBox.Show("Porfavor ingrese un dato valido para poder registrar", "Agregar Valor", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void btnModificar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente deseae Reemplazar este dato?", "Editar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtMedidaVarilla.Text != "" || txtMedidaPeso.Text != "" || txtPrecio.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarValoresRecursosDiametroAlambre_HflexPliegue", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@id", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@iddiametro", cboDiametro.SelectedValue.ToString());
                        cmd.Parameters.AddWithValue("@varila", txtMedidaVarilla.Text);
                        cmd.Parameters.AddWithValue("@peso", txtMedidaPeso.Text);
                        cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato Editado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresRecursosDiametro");
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtMedidaVarilla.ReadOnly = true;
                        txtMedidaVarilla.Enabled = false;
                        txtMedidaPeso.ReadOnly = true;
                        txtMedidaPeso.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtMedidaVarilla.Text = "";
                        txtMedidaPeso.Text = "";
                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                        txtPrecio.Text = "";
                        txtCodigo.Text = "";
                    }
                    else
                    {
                        MessageBox.Show("Porfavor seleccione un registro valido para poder Editarlo", "Editar Dato", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtMedidaVarilla_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtMedidaPeso_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtPrecio_KeyPress(object sender, KeyPressEventArgs e)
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
