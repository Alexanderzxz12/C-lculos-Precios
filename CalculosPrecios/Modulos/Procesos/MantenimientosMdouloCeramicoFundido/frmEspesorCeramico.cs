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
    public partial class frmEspesorCeramico : Form
    {
        public frmEspesorCeramico()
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

        private void frmEspesorCeramico_Load(object sender, EventArgs e)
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
            da = new SqlDataAdapter("SELECT IdMCFPEspesorCeramico AS [CÓDIGO], Descripcion AS [VALOR], LargoCeramico AS [LARGO DEL CERÁMICO], NumeroCeramicoDisco AS [NÚMMERO DE DISCOS], Area AS [ÁREA], Combinacion AS [COMBINACIÓN], Medidas AS [MEDIDAS], TiempoHr AS [TIEMPO Hr.], TiempoHrLimpieaza AS [TIEMPO DE LIMPIEZA], TiempoHrAcabado AS [TIEMPO DE ACABADO], TiempoHrAdhesivos AS [TIEMPO DE ADHESIVOS] FROM ModuloCeramicoFundidoPernos_EspesorCeramico WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 76;
            datalistado.Columns[1].Width = 90;
            datalistado.Columns[2].Width = 90;
            datalistado.Columns[3].Width = 90;
            datalistado.Columns[4].Width = 76;
            datalistado.Columns[5].Width = 90;
            datalistado.Columns[6].Width = 100;
            datalistado.Columns[7].Width = 90;
            datalistado.Columns[8].Width = 90;
            datalistado.Columns[9].Width = 90;
            datalistado.Columns[10].Width = 90;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtDescripcion.Text = datalistado.SelectedCells[1].Value.ToString();
            txtLargoCeramico.Text = datalistado.SelectedCells[2].Value.ToString();
            txtNumeroDiscos.Text = datalistado.SelectedCells[3].Value.ToString();
            txtArea.Text = datalistado.SelectedCells[4].Value.ToString();
            txtCombinacion.Text = datalistado.SelectedCells[5].Value.ToString();
            txtTiempohr.Text = datalistado.SelectedCells[6].Value.ToString();
            txtMedidas.Text = datalistado.SelectedCells[7].Value.ToString();
            txtTiempohrLimpieza.Text = datalistado.SelectedCells[8].Value.ToString();
            txtTiempohrAcabado.Text = datalistado.SelectedCells[9].Value.ToString();
            txtTiempohrAdhesivos.Text = datalistado.SelectedCells[10].Value.ToString();

            txtDescripcion.ReadOnly = true;
            txtDescripcion.Enabled = false;
            txtLargoCeramico.ReadOnly = true;
            txtLargoCeramico.Enabled = false;
            txtNumeroDiscos.ReadOnly = true;
            txtNumeroDiscos.Enabled = false;
            txtArea.ReadOnly = true;
            txtArea.Enabled = false;
            txtCombinacion.ReadOnly = true;
            txtCombinacion.Enabled = false;
            txtMedidas.ReadOnly = true;
            txtMedidas.Enabled = false;
            txtTiempohr.ReadOnly = true;
            txtTiempohr.Enabled = false;
            txtTiempohrLimpieza.ReadOnly = true;
            txtTiempohrLimpieza.Enabled = false;
            txtTiempohrAcabado.ReadOnly = true;
            txtTiempohrAcabado.Enabled = false;
            txtTiempohrAdhesivos.ReadOnly = true;
            txtTiempohrAdhesivos.Enabled = false;
            btnRegresar.Text = "HABILITAR";
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtDescripcion.ReadOnly = false;
                txtDescripcion.Enabled = true;
                txtLargoCeramico.ReadOnly = false;
                txtLargoCeramico.Enabled = true;
                txtNumeroDiscos.ReadOnly = false;
                txtNumeroDiscos.Enabled = true;
                txtArea.ReadOnly = false;
                txtArea.Enabled = true;
                txtCombinacion.ReadOnly = false;
                txtCombinacion.Enabled = true;
                txtTiempohr.ReadOnly = false;
                txtTiempohr.Enabled = true;
                txtMedidas.ReadOnly = false;
                txtMedidas.Enabled = true;
                txtTiempohrLimpieza.ReadOnly = false;
                txtTiempohrLimpieza.Enabled = true;
                txtTiempohrAcabado.ReadOnly = false;
                txtTiempohrAcabado.Enabled = true;
                txtTiempohrAdhesivos.ReadOnly = false;
                txtTiempohrAdhesivos.Enabled = true;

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
                txtDescripcion.ReadOnly = true;
                txtDescripcion.Enabled = false;
                txtLargoCeramico.ReadOnly = true;
                txtLargoCeramico.Enabled = false;
                txtNumeroDiscos.ReadOnly = true;
                txtNumeroDiscos.Enabled = false;
                txtArea.ReadOnly = true;
                txtArea.Enabled = false;
                txtCombinacion.ReadOnly = true;
                txtCombinacion.Enabled = false;
                txtTiempohr.ReadOnly = true;
                txtTiempohr.Enabled = false;
                txtMedidas.ReadOnly = true;
                txtMedidas.Enabled = false;
                txtTiempohrLimpieza.ReadOnly = true;
                txtTiempohrLimpieza.Enabled = false;
                txtTiempohrAcabado.ReadOnly = true;
                txtTiempohrAcabado.ReadOnly = true;
                txtTiempohrAdhesivos.Enabled = false;
                txtTiempohrAdhesivos.Enabled = false;
                btnRegresar.Text = "HABILITAR";
                txtDescripcion.Text = "";
                txtLargoCeramico.Text = "";
                txtNumeroDiscos.Text = "";
                txtArea.Text = "";
                txtCombinacion.Text = "";
                txtMedidas.Text = "";
                txtTiempohr.Text = "";
                txtTiempohrLimpieza.Text = "";
                txtTiempohrAcabado.Text = "";
                txtTiempohrAdhesivos.Text = "";
                txtCodigo.Text = "";

                btnGuardar.Visible = false;
                btnModificar.Visible = false;
            }
        }

        private void btnGuardar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea guardar este dato?", "Agregar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text == "" && txtDescripcion.Text != "" && txtLargoCeramico.Text != "" && txtNumeroDiscos.Text != "" && txtArea.Text != "" && txtCombinacion.Text != "" && txtMedidas.Text != "" && txtTiempohr.Text != "" && txtTiempohrLimpieza.Text != "" && txtTiempohrAcabado.Text != "" && txtTiempohrAdhesivos.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("InsertarValorEspesorCeramico_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@descripcion", txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@largoceramico", txtLargoCeramico.Text);
                        cmd.Parameters.AddWithValue("@numeroceramicodiscos", txtNumeroDiscos.Text);
                        cmd.Parameters.AddWithValue("@area", txtArea.Text);
                        cmd.Parameters.AddWithValue("@combinacion", txtCombinacion.Text);
                        cmd.Parameters.AddWithValue("@medidas", txtMedidas.Text);
                        cmd.Parameters.AddWithValue("@tiempohr", txtTiempohr.Text);
                        cmd.Parameters.AddWithValue("@tiempohrlimpieza", txtTiempohrLimpieza.Text);
                        cmd.Parameters.AddWithValue("@tiempohracabado", txtTiempohrAcabado.Text);
                        cmd.Parameters.AddWithValue("@tiempohradhesivos", txtTiempohrAdhesivos.Text);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmEspesorCeramico - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Nuevo registro íngresado con la descripción --> " + txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtDescripcion.ReadOnly = true;
                        txtDescripcion.Enabled = false;
                        txtLargoCeramico.ReadOnly = true;
                        txtLargoCeramico.Enabled = false;
                        txtNumeroDiscos.ReadOnly = true;
                        txtNumeroDiscos.Enabled = false;
                        txtArea.ReadOnly = true;
                        txtArea.Enabled = false;
                        txtCombinacion.ReadOnly = true;
                        txtCombinacion.Enabled = false;
                        txtMedidas.ReadOnly = true;
                        txtMedidas.Enabled = false;
                        txtTiempohr.ReadOnly = true;
                        txtTiempohr.Enabled = false;
                        txtTiempohrLimpieza.ReadOnly = true;
                        txtTiempohrLimpieza.Enabled = false;
                        txtTiempohrAcabado.ReadOnly = true;
                        txtTiempohrAcabado.Enabled = false;
                        txtTiempohrAdhesivos.ReadOnly = true;
                        txtTiempohrAdhesivos.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtDescripcion.Text = "";
                        txtLargoCeramico.Text = "";
                        txtNumeroDiscos.Text = "";
                        txtArea.Text = "";
                        txtCombinacion.Text = "";
                        txtMedidas.Text = "";
                        txtTiempohr.Text = "";
                        txtTiempohrLimpieza.Text = "";
                        txtTiempohrAcabado.Text = "";
                        txtTiempohrAdhesivos.Text = "";
                        txtCodigo.Text = "";

                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                    }
                    else
                    {
                        MessageBox.Show("Por favor, ingrese un dato válido para poder registrar", "Agregar Valor", MessageBoxButtons.OK);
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
                DialogResult boton = MessageBox.Show("¿Realmente desea editar este dato?", "Editar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text != "" || txtDescripcion.Text != "" || txtLargoCeramico.Text == "" || txtNumeroDiscos.Text != "" || txtArea.Text != "" || txtCombinacion.Text != "" || txtMedidas.Text != "" || txtTiempohr.Text != "" || txtTiempohrLimpieza.Text != "" || txtTiempohrAcabado.Text != "" || txtTiempohrAdhesivos.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarValorEspesorCeramico_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idespesorceramico", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@descripcion", txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@largoceramico", txtLargoCeramico.Text);
                        cmd.Parameters.AddWithValue("@numeroceramicodiscos", txtNumeroDiscos.Text);
                        cmd.Parameters.AddWithValue("@area", txtArea.Text);
                        cmd.Parameters.AddWithValue("@combinacion", txtCombinacion.Text);
                        cmd.Parameters.AddWithValue("@medidas", txtMedidas.Text);
                        cmd.Parameters.AddWithValue("@tiempohr", txtTiempohr.Text);
                        cmd.Parameters.AddWithValue("@tiempohrlimpieza", txtTiempohrLimpieza.Text);
                        cmd.Parameters.AddWithValue("@tiempohracabado", txtTiempohrAcabado.Text);
                        cmd.Parameters.AddWithValue("@tiempohradhesivos", txtTiempohrAdhesivos.Text);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato editado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmEspesorCeramico - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Edición de un registro número --> " + txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtDescripcion.ReadOnly = true;
                        txtDescripcion.Enabled = false;
                        txtLargoCeramico.ReadOnly = true;
                        txtLargoCeramico.Enabled = false;
                        txtNumeroDiscos.ReadOnly = true;
                        txtNumeroDiscos.Enabled = false;
                        txtArea.ReadOnly = true;
                        txtArea.Enabled = false;
                        txtCombinacion.ReadOnly = true;
                        txtCombinacion.Enabled = false;
                        txtMedidas.ReadOnly = true;
                        txtMedidas.Enabled = false;
                        txtTiempohr.ReadOnly = true;
                        txtTiempohr.Enabled = false;
                        txtTiempohrLimpieza.ReadOnly = true;
                        txtTiempohrLimpieza.Enabled = false;
                        txtTiempohrAcabado.ReadOnly = true;
                        txtTiempohrAcabado.Enabled = false;
                        txtTiempohrAdhesivos.ReadOnly = true;
                        txtTiempohrAdhesivos.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtDescripcion.Text = "";
                        txtLargoCeramico.Text = "";
                        txtNumeroDiscos.Text = "";
                        txtArea.Text = "";
                        txtCombinacion.Text = "";
                        txtMedidas.Text = "";
                        txtTiempohr.Text = "";
                        txtTiempohrLimpieza.Text = "";
                        txtTiempohrAcabado.Text = "";
                        txtTiempohrAdhesivos.Text = "";
                        txtCodigo.Text = "";

                        btnGuardar.Visible = false;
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

        private void btnEliminar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea eliminar este dato?", "Eliminar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EliminarValorEspesorCeramico_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idespesorceramico", txtCodigo.Text);

                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato eliminado con exito", "Eliminación Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmEspesorCeramico - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Eliminación de un registro número --> " + txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();
                    }
                    else
                    {
                        MessageBox.Show("Por favor, seleccione un registro para poder eliminarlo", "Eliminar Valor", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtDescripcion_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtLargoCeramico_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtNumeroDiscos_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtArea_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCombinacion_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtTiempohr_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtTiempohrLimpieza_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtTiempohrAcabado_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtTiempohrAdhesivos_KeyPress(object sender, KeyPressEventArgs e)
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
