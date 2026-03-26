using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace CalculosPrecios.Modulos
{
    public partial class LoginProcesos : Form
    {
        int contadorInicio;

        public LoginProcesos()
        {
            InitializeComponent();
        }

        private void LoginProcesos_Load(object sender, EventArgs e)
        {

        }

        private void btnIniciarSesion_Click(object sender, EventArgs e)
        {
            IniciarSesion();
        }

        private void txtContrasena_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                IniciarSesion();
            }
        }

        public void IniciarSesion()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdUsuario, Login, Password FROM Usuarios WHERE IdUsuario = (SELECT MAX(IdUsuario) FROM Usuarios WHERE Estado = 1)", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            int idusuario = Convert.ToInt32(datalistado.SelectedCells[0].Value.ToString());
            string contrasena = datalistado.SelectedCells[2].Value.ToString();
            if (contrasena == txtContrasena.Text)
            {
                panelBienvenida.Visible = true;
                Inicio();
                Program.IdUsuario = idusuario;
            }
            else
            {
                lblContrasenaIncorrecta.Visible = true;
            }
        }

        public void Inicio()
        {
            contadorInicio = 20;
            this.lblContadorInicio.Text = Convert.ToInt32(contadorInicio).ToString();
            this.timer.Enabled = true;
        }

        private void timer_Tick(object sender, EventArgs e)
        {
            contadorInicio = contadorInicio - 1;
            if (contadorInicio == 0)
            {
                this.timer.Enabled = false;
                Modulos.MenuProcesos menuproceso = new Modulos.MenuProcesos();

                this.Hide();
                menuproceso.ShowDialog();
            }
        }

        private void lblCambiarArea_Click(object sender, EventArgs e)
        {
            Menu menu = new Menu();

            this.Hide();
            menu.ShowDialog();
        }
    }
}
