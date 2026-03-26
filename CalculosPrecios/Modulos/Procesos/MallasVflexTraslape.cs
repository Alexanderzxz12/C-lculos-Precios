using CalculosPrecios.Conexión;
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

namespace CálculosPrecios.Modulos.Procesos
{
    public partial class MallasVflexTraslape : Form
    {
        //VARIABLES ALAMBRE
        double resultadoSpa_Alambre = 0;
        double resultadoNumeroVarillas_Alambre = 0;
        double resultadoNumeroVarillasexternas_Alambre = 0;
        double resultadoSpaAlambres_Alambre = 0;
        double resultadoNumeroAlambres_Alambre = 0;
        double resultadoPesoAlambres_Alambre = 0;
        double resultadoMetrosPoliuretano_Alambre = 0;
        double resultadoCostoVarillas_Alambre = 0;
        double resultadoCostoAlambre_Alambre = 0;
        double resultadoCostoDiscos_Alambre = 0;
        double resultadoCostoChapas_Alambre = 0;
        double resultadoCostoCuerdasPoliuretano_Alambre = 0;
        double resultadoCostoCIF_Alambre = 0;
        double resultadoCostoTotal_Alambre = 0;

        //VARIABLES POLIURETANO
        double resultadoSpa_Poliuretano = 0;
        double resultadoNumeroVarillas_Poliuretano = 0;
        double resultadoNumeroVarillasexternas_Poliuretano = 0;
        double resultadoSpaAlambres_Poliuretano = 0;
        double resultadoNumeroAlambres_Poliuretano = 0;
        double resultadoPesoAlambres_Poliuretano = 0;
        double resultadoMetrosPoliuretano_Poliuretano = 0;
        double resultadoPesoPoliuretanoTraslape_Poliuretano = 0;
        double resultadoCostoVarillas_Poliuretano = 0;
        double resultadoCostoAlambre_Poliuretano = 0;
        double resultadoCostoDiscos_Poliuretano = 0;
        double resultadoCostoChapas_Poliuretano = 0;
        double resultadoCostoCuerdasPoliuretano_Poliuretano = 0;
        double resultadoCostoPoliuretanoTraslape_Poliuretano = 0;
        double resultadoCostoCIF_Poliuretano = 0;
        double resultadoCostoTotal_Poliuretano = 0;

        public MallasVflexTraslape()
        {
            InitializeComponent();
        }

        private void MallasVflexTraslape_Load(object sender, EventArgs e)
        {
            CargarDiaAlambre();
            CargarTipoTraslape();
            CargarRangoPreciosFl();
            CargarCkPliegues();
            CargarValorSpaAlambre();
            CargarValorMetrosPoliuretano();
            CargarValorCharDiscos();
            CargarValorCostoDiscos();
            CargarValorCantidadChapas();
            CargarValorCostosIndirectos();
            cboAplicaPliegues.SelectedIndex = 0;
        }

        //CARGAR COMBOS - PRINCIPALES-----------------------------------------------------------------------------------
        public void CargarDiaAlambre()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroAlambre, Descripcion, Precio, DescripcionEs FROM MallasTermofundidosVflex_DiametroAlambre WHERE Estado = 1 ORDER BY Descripcion", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiaAlambre.DisplayMember = "Descripcion";
            cboDiaAlambre.ValueMember = "IdDiametroAlambre";
            DataRow row = dt.Rows[0];
            lblPrecioAlambre.Text = System.Convert.ToString(row["Precio"]);
            lblDescripcionEspecificaDiaAlambre.Text = System.Convert.ToString(row["DescripcionEs"]);
            cboDiaAlambre.DataSource = dt;
        }

        private void cboDiaAlambre_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroAlambre, Descripcion, Precio, DescripcionEs FROM MallasTermofundidosVflex_DiametroAlambre WHERE Estado = 1 AND IdDiametroAlambre = @id", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboDiaAlambre.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                lblPrecioAlambre.Text = System.Convert.ToString(row["Precio"]);
                lblDescripcionEspecificaDiaAlambre.Text = System.Convert.ToString(row["DescripcionEs"]);
            }
        }

        public void CargarTipoTraslape()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdTipoTraslape, Descripcion FROM MallasTermofundidosVflex_TipoTraslape WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboTipoTraslape.DisplayMember = "Descripcion";
            cboTipoTraslape.ValueMember = "IdTipoTraslape";
            cboTipoTraslape.DataSource = dt;
        }

        public void CargarDiametroVarila(int id)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroVarilla, DiametroVarilla, DiametroCueda, CostoCuerdas FROM MallasTermofundidosVflex_DiametroVarillas WHERE Estado = 1 AND IdDIametroAlambre = @id", con);
            comando.Parameters.AddWithValue("@id", id);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiametroVarilla.DisplayMember = "DiametroVarilla";
            cboDiametroVarilla.ValueMember = "IdDiametroVarilla";
            DataRow row = dt.Rows[0];
            lblValorDiaCuerda_Alambre.Text = System.Convert.ToString(row["DiametroCueda"]);
            lblCostoPoliuretano.Text = System.Convert.ToString(row["CostoCuerdas"]);
            cboDiametroVarilla.DataSource = dt;
        }

        public void CargarAberturas(int id)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroXAbertura, AB.Descripcion, PesoMetro FROM MallasTermofundidosVflex_DiametroXAbertura DIABE INNER JOIN MallasTermofundidosVflex_Aberturas AB ON AB.IdAberturas = DIABE.IdAbertura WHERE DIABE.Estado = 1 AND IdDiametro = @iddiametro", con);
            comando.Parameters.AddWithValue("@iddiametro", id);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboAbertura.DisplayMember = "Descripcion";
            cboAbertura.ValueMember = "IdDiametroXAbertura";
            DataRow row = dt.Rows[0];
            lblPesoMetro.Text = System.Convert.ToString(row["PesoMetro"]);
            cboAbertura.DataSource = dt;
        }

        public void CargarValoresRecursosDiametrosVarillas(int iddiametro)
        {
            datalistadoRecursoDiametroVarillaMedidaVrillaVisible.Rows.Clear();

            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarRecursosSegunDiametroVarilla", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@iddiametro", iddiametro);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoRecursoDiametroVarillaMedidaVrilla.DataSource = dt;
            con.Close();

            foreach (DataGridViewRow row in datalistadoRecursoDiametroVarillaMedidaVrilla.Rows)
            {
                string valor = row.Cells[0].Value.ToString();
                string precio = row.Cells[1].Value.ToString();
                string descripcion = row.Cells[2].Value.ToString();

                datalistadoRecursoDiametroVarillaMedidaVrillaVisible.Rows.Add(new[] { valor, precio, descripcion });
            }

            foreach (DataGridViewRow row in datalistadoRecursoDiametroVarillaMedidaVrillaVisible.Rows)
            {
                if (txtSpaVarilla_Alambre.Text == "" || txtSpaVarilla_Alambre.Text == null) { txtSpaVarilla_Alambre.Text = "0"; }
                if (txtSpaVarilla_Poliuretano.Text == "" || txtSpaVarilla_Poliuretano.Text == null) { txtSpaVarilla_Poliuretano.Text = "0"; }

                double spa = Convert.ToDouble(txtSpaVarilla_Alambre.Text);
                double spa_poli = Convert.ToDouble(txtSpaVarilla_Poliuretano.Text);

                double valor1 = Convert.ToDouble(row.Cells[0].Value.ToString());
                double precio = Convert.ToDouble(row.Cells[1].Value.ToString());
                string descripcion = row.Cells[2].Value.ToString();

                if (valor1 == 0 || spa == 0)
                {
                    row.Cells[3].Value = 0;
                }
                else
                {
                    double resultadoPartesVarillas;

                    if (cboTipoTraslape.Text == "ALAMBRE")
                    {
                        resultadoPartesVarillas = valor1 / spa;
                    }
                    else
                    {
                        resultadoPartesVarillas = valor1 / spa_poli;
                    }

                    resultadoPartesVarillas = Math.Floor(resultadoPartesVarillas);

                    row.Cells[3].Value = resultadoPartesVarillas;
                }
            }

            double? resultado_ = 0;
            double? valor_ = 0;

            foreach (DataGridViewRow row in datalistadoRecursoDiametroVarillaMedidaVrillaVisible.Rows)
            {
                double? resultado = Convert.ToDouble(row.Cells[3].Value?.ToString());
                double? valor = Convert.ToDouble(row.Cells[0].Value?.ToString());
                string descripcion = row.Cells[2].Value?.ToString();
                double? precio = Convert.ToDouble(row.Cells[1].Value?.ToString());

                if (resultado == resultado_)
                {
                    if (valor < valor_)
                    {
                        txtPartesVarilla_Alambre.Text = Convert.ToString(resultado);
                        txtPartesVarilla_Poliuretano.Text = Convert.ToString(resultado);

                        lblValorMedidaVarilla_Alambre.Text = Convert.ToString(valor);
                        lblCostoVarilla.Text = Convert.ToString(precio);
                        lblDiametroVarilla.Text = Convert.ToString(descripcion);

                        resultado_ = resultado;
                        valor_ = valor;
                    }
                }
                else
                {
                    if (resultado > resultado_)
                    {
                        txtPartesVarilla_Alambre.Text = Convert.ToString(resultado);
                        txtPartesVarilla_Poliuretano.Text = Convert.ToString(resultado);

                        lblValorMedidaVarilla_Alambre.Text = Convert.ToString(valor);
                        lblCostoVarilla.Text = Convert.ToString(precio);
                        lblDiametroVarilla.Text = Convert.ToString(descripcion);

                        resultado_ = resultado;
                        valor_ = valor;
                    }
                }
            }
        }

        //-------------------------------------------------------------------------------
        //CAGAR LISTADOS-------------------------------------------------------------------
        public void CargarCkPliegues()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdPliegues, DescripcionSi, DescripcionNo FROM MallasTermofundidosVflex_Pliegues WHERE Estado = 1 AND IdPliegues = (SELECT MAX(IdPliegues) FROM MallasTermofundidosVflex_Pliegues)", con);
            da.Fill(dt);
            datalistadoMallasTermofundidasVflexPliegues.DataSource = dt;
            con.Close();
        }

        public void CargarRangoPreciosFl()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdRangoFlPrecio, RangoInicial, RangoFinal, Precio FROM MallasAcero_RangoFlPrecio WHERE Estado = 1", con);
            da.Fill(dt);
            datalistadoRangoPrecio.DataSource = dt;
            con.Close();
        }

        public void CargarValorSpaAlambre()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdValorSpaAlambre, Descripcion FROM MallasTermofundidosVflex_ValorSpaAlambre WHERE Estado = 1 AND IdValorSpaAlambre = (SELECT MAX(IdValorSpaAlambre) FROM MallasTermofundidosVflex_ValorSpaAlambre)", con);
            da.Fill(dt);
            datalistadoValorSpaAlambre.DataSource = dt;
            con.Close();

            lblValorSpaAlambre_Alambre.Text = datalistadoValorSpaAlambre.SelectedCells[1].Value.ToString();
        }

        public void CargarValorMetrosPoliuretano()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdValorMetrosPoliuretano, Descripcion FROM MallasTermofundidosVflex_ValorMetrosPoliuretano WHERE Estado = 1 AND IdValorMetrosPoliuretano = (SELECT MAX(IdValorMetrosPoliuretano) FROM MallasTermofundidosVflex_ValorMetrosPoliuretano)", con);
            da.Fill(dt);
            datalistadoValorMetrosPoliuretano.DataSource = dt;
            con.Close();

            lvlValorMetrosPoliuretano.Text = datalistadoValorMetrosPoliuretano.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCharDiscos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCharDiscos, Descripcion FROM MallasTermofundidosVflex_CharDiscos WHERE Estado = 1 AND IdCharDiscos = (SELECT MAX(IdCharDiscos) FROM MallasTermofundidosVflex_CharDiscos)", con);
            da.Fill(dt);
            datalistadoValorCharDisocs.DataSource = dt;
            con.Close();

            txtCharDiscos_Alambre.Text = datalistadoValorCharDisocs.SelectedCells[1].Value.ToString();
            txtCharDiscos_Poliuretano.Text = datalistadoValorCharDisocs.SelectedCells[1].Value.ToString();
        } 

        public void CargarValorCostoDiscos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoDisco, Descripcion FROM MallasTermofundidosVflex_CostoDisco WHERE Estado = 1 AND IdCostoDisco = (SELECT MAX(IdCostoDisco) FROM MallasTermofundidosVflex_CostoDisco)", con);
            da.Fill(dt);
            datalistadoCostoDiscos.DataSource = dt;
            con.Close();

            lblCostoDiscos.Text = datalistadoCostoDiscos.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCantidadChapas()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCantidadChapas, Descripcion FROM MallasTermofundidosVflex_Chapas WHERE Estado = 1 AND IdCantidadChapas = (SELECT MAX(IdCantidadChapas) FROM MallasTermofundidosVflex_Chapas)", con);
            da.Fill(dt);
            datalistadoCantidadChapas.DataSource = dt;
            con.Close();

            lblCantidadChapas.Text = datalistadoCantidadChapas.SelectedCells[1].Value.ToString();
        }

        public void CargarTablaCalculosHorasHombre_Alambre(int iddiametro)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarTablaCalculosHorasHombre_Vflex", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@iddiametro", iddiametro);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadotablaCalculosorasHombre.DataSource = dt;
            con.Close();

            datalistadotablaCalculosorasHombreVisivle.Rows.Clear();

            foreach (DataGridViewRow row in datalistadotablaCalculosorasHombre.Rows)
            {
                string valor2 = row.Cells[2].Value.ToString();
                string valor3 = row.Cells[3].Value.ToString();
                string valor4 = row.Cells[4].Value.ToString();
                string valor5 = row.Cells[5].Value.ToString();
                string valor6 = row.Cells[6].Value.ToString();
                string valor7 = row.Cells[7].Value.ToString();
                string valor8 = row.Cells[8].Value.ToString();
                string valor9 = row.Cells[9].Value.ToString();
                string valor10 = row.Cells[10].Value.ToString();

                if (valor2 == "NO")
                {
                    if (txtSpaAlambres_Alambre.Text == "" || txtSpaAlambres_Alambre.Text == null) { txtSpaAlambres_Alambre.Text = "0"; }
                    if (txtNumeroAlambres_Alambre.Text == "" || txtNumeroAlambres_Alambre.Text == null) { txtNumeroAlambres_Alambre.Text = "0"; }

                    double spalambres = Convert.ToDouble(txtSpaAlambres_Alambre.Text);
                    double numerosalambres = Convert.ToDouble(txtNumeroAlambres_Alambre.Text);

                    double resultado = (spalambres / 1000) * numerosalambres;

                    valor2 = Convert.ToString(resultado);
                }

                if (valor4 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Set up deformadora");

                    if (txtCantidad.Text == "" || txtCantidad.Text == null) { txtCantidad.Text = "0"; }

                    double cantidad = Convert.ToDouble(txtCantidad.Text);
                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                    double resultado = (1.4 / cantidad) * valor;

                    valor4 = Convert.ToString(resultado);
                }

                if (valor5 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Deformar");

                    double oValor2 = Convert.ToDouble(valor2);
                    double oValor3 = Convert.ToDouble(valor3);
                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                    double resultado = (oValor2 * oValor3 * (valor));

                    valor5 = Convert.ToString(resultado);
                }

                if (valor6 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Corte de Varilla");

                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                    double resultado = 0.166 * valor;

                    valor6 = Convert.ToString(resultado);
                }

                if (valor7 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Fundición");

                    if (lblCuerdaTiempoHH.Text == "" || lblCuerdaTiempoHH.Text == null) { lblCuerdaTiempoHH.Text = "0"; }

                    double cuerdatiempohh = Convert.ToDouble(lblCuerdaTiempoHH.Text);
                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                    double resultado = cuerdatiempohh * valor;

                    valor7 = Convert.ToString(resultado);
                }

                if (valor8 == "NO")
                {
                    valor8 = "0";
                }

                if (valor9 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Corte de malla");

                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                    double resultado = 0.18 * valor;

                    valor9 = Convert.ToString(resultado);
                }

                if (valor10 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Plegado");

                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                    double valor1 = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                    double resultado = 0.25 * (valor + valor1);

                    valor10 = Convert.ToString(resultado);
                }

                datalistadotablaCalculosorasHombreVisivle.Rows.Add(new[] { "0", "0", valor4, valor5, valor6, valor7, valor8, valor9, valor10 });

                double valorTablaClaculos1 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[0].Value.ToString());
                double valorTablaClaculos2 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[1].Value.ToString());
                double valorTablaClaculos3 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[2].Value.ToString());
                double valorTablaClaculos4 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[3].Value.ToString());
                double valorTablaClaculos5 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[4].Value.ToString());
                double valorTablaClaculos6 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[5].Value.ToString());
                double valorTablaClaculos7 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[6].Value.ToString());
                double valorTablaClaculos8 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[7].Value.ToString());
                double valorTablaClaculos9 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[8].Value.ToString());

                double resultadofinal = valorTablaClaculos1 + valorTablaClaculos2 + valorTablaClaculos3 +  valorTablaClaculos4 +  valorTablaClaculos5 + valorTablaClaculos6 + valorTablaClaculos7 + valorTablaClaculos8 +  valorTablaClaculos9;
                string resultadofinalS = Convert.ToString(resultadofinal);

                datalistadotablaCalculosorasHombreVisivle.Rows.Clear();

                datalistadotablaCalculosorasHombreVisivle.Rows.Add(new[] { valor2, valor3, valor4, valor5, valor6, valor7, valor8, valor9, valor10, resultadofinalS });
            }
        }

        public void CargarTablaCalculosHorasHombre_Poliuretano(int iddiametro)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarTablaCalculosHorasHombre_Vflex", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@iddiametro", iddiametro);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadotablaCalculosorasHombre.DataSource = dt;
            con.Close();

            datalistadotablaCalculosorasHombreVisivle.Rows.Clear();

            foreach (DataGridViewRow row in datalistadotablaCalculosorasHombre.Rows)
            {
                string valor2 = row.Cells[2].Value.ToString();
                string valor3 = row.Cells[3].Value.ToString();
                string valor4 = row.Cells[4].Value.ToString();
                string valor5 = row.Cells[5].Value.ToString();
                string valor6 = row.Cells[6].Value.ToString();
                string valor7 = row.Cells[7].Value.ToString();
                string valor8 = row.Cells[8].Value.ToString();
                string valor9 = row.Cells[9].Value.ToString();
                string valor10 = row.Cells[10].Value.ToString();

                if (valor2 == "NO")
                {
                    if (txtSpaAlambres_Poliuretano.Text == "" || txtSpaAlambres_Poliuretano.Text == null) { txtSpaAlambres_Poliuretano.Text = "0"; }
                    if (txtNumeroAlambres_Poliuretano.Text == "" || txtNumeroAlambres_Poliuretano.Text == null) { txtNumeroAlambres_Poliuretano.Text = "0"; }

                    double spalambres = Convert.ToDouble(txtSpaAlambres_Poliuretano.Text);
                    double numerosalambres = Convert.ToDouble(txtNumeroAlambres_Poliuretano.Text);

                    double resultado = (spalambres / 1000) * numerosalambres;

                    valor2 = Convert.ToString(resultado);
                }

                if (valor4 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Set up deformadora");

                    if (txtCantidad.Text == "" || txtCantidad.Text == null) { txtCantidad.Text = "0"; }

                    double cantidad = Convert.ToDouble(txtCantidad.Text);
                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                    double resultado = (1.4 / cantidad) * valor;

                    valor4 = Convert.ToString(resultado);
                }

                if (valor5 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Deformar");

                    double oValor2 = Convert.ToDouble(valor2);
                    double oValor3 = Convert.ToDouble(valor3);
                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                    double resultado = (oValor2 * oValor3 * (valor));

                    valor5 = Convert.ToString(resultado);
                }

                if (valor6 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Corte de Varilla");

                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                    double resultado = 0.166 * valor;

                    valor6 = Convert.ToString(resultado);
                }

                if (valor7 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Fundición");

                    if (lblCuerdaTiempoHH.Text == "" || lblCuerdaTiempoHH.Text == null) { lblCuerdaTiempoHH.Text = "0"; }

                    double cuerdatiempohh = Convert.ToDouble(lblCuerdaTiempoHH.Text);
                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                    double resultado = cuerdatiempohh * valor;

                    valor7 = Convert.ToString(resultado);
                }

                if (valor8 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Fundición de traslape");

                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                    double resultado = 0.66 * valor;

                    valor8 = Convert.ToString(resultado);
                }

                if (valor9 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Corte de malla");

                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                    double resultado = 0.18 * valor;

                    valor9 = Convert.ToString(resultado);
                }

                if (valor10 == "NO")
                {
                    CargarDiversosCostosSegunConcepto("Plegado");

                    double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                    double valor1 = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                    double resultado = 0.3 * (valor + valor1);

                    valor10 = Convert.ToString(resultado);
                }

                datalistadotablaCalculosorasHombreVisivle.Rows.Add(new[] { "0", "0", valor4, valor5, valor6, valor7, valor8, valor9, valor10 });

                double valorTablaClaculos1 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[0].Value.ToString());
                double valorTablaClaculos2 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[1].Value.ToString());
                double valorTablaClaculos3 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[2].Value.ToString());
                double valorTablaClaculos4 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[3].Value.ToString());
                double valorTablaClaculos5 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[4].Value.ToString());
                double valorTablaClaculos6 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[5].Value.ToString());
                double valorTablaClaculos7 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[6].Value.ToString());
                double valorTablaClaculos8 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[7].Value.ToString());
                double valorTablaClaculos9 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[8].Value.ToString());

                double resultadofinal = valorTablaClaculos1 + valorTablaClaculos2 + valorTablaClaculos3 + valorTablaClaculos4 + valorTablaClaculos5 + valorTablaClaculos6 + valorTablaClaculos7 + valorTablaClaculos8 + valorTablaClaculos9;
                string resultadofinalS = Convert.ToString(resultadofinal);

                datalistadotablaCalculosorasHombreVisivle.Rows.Clear();

                datalistadotablaCalculosorasHombreVisivle.Rows.Add(new[] { valor2, valor3, valor4, valor5, valor6, valor7, valor8, valor9, valor10, resultadofinalS });
            }
        }

        public void RecursosNuemroCuerdas(int cantidad)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("MallasTermofundidasVflex_BuscarCuerdasXTiempoHH", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@cantidad", cantidad);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoNumeroCuerdasDatos.DataSource = dt;
            con.Close();
        }

        public void CargarDiversosCostosSegunConcepto(string concepto)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarValoresSegunConcepto_Vflex", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@concepto", concepto);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoCostosDiversos.DataSource = dt;
            con.Close();
        }

        public void CargarValorCostosIndirectos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostosIndirectos, Descripcion FROM MallasTermofundidosVflex_CostosIndirectos WHERE Estado = 1 AND IdCostosIndirectos = (SELECT MAX(IdCostosIndirectos) FROM MallasTermofundidosVflex_CostosIndirectos)", con);
            da.Fill(dt);
            datalistadoCostosIndirecto.DataSource = dt;
            con.Close();

            lblPorcentajeCIF_Alambre.Text = datalistadoCostosIndirecto.SelectedCells[1].Value.ToString();
            lblPorcentajeCIF_Poliuretano.Text = datalistadoCostosIndirecto.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCostoTraslape()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoTraslape, Descripcion FROM MallasTermofundidosVflex_CostoTraslape WHERE Estado = 1 AND IdCostoTraslape = (SELECT MAX(IdCostoTraslape) FROM MallasTermofundidosVflex_CostoTraslape)", con);
            da.Fill(dt);
            datalistadoCostoTraslape.DataSource = dt;
            con.Close();

            lblValorCostoTraslape_Poliuretano.Text = datalistadoCostoTraslape.SelectedCells[1].Value.ToString();
        }
        //------------------------------------------------------------------------------------

        //VALIDACIONES DE DIFERENTES CAMPOS ----------------------------------------------
        private void cboTipoTraslape_SelectedIndexChanged(object sender, EventArgs e)
        {
            if(cboTipoTraslape.Text == "ALAMBRE")
            {
                gruopBoxCalculosAlambre.Visible = true;
                gruopBoxCalculosCostosAlambre.Visible = true;

                gruopBoxCalculosPoliuretano.Visible = false;
                gruopBoxCalculosCostosPoliuretano.Visible = false;
            }
            else
            {
                CargarValorCostoTraslape();
                gruopBoxCalculosAlambre.Visible = false;
                gruopBoxCalculosCostosAlambre.Visible = false;

                gruopBoxCalculosPoliuretano.Visible = true;
                gruopBoxCalculosCostosPoliuretano.Visible = true;
            }
        }

        private void txtFl_TextChanged(object sender, EventArgs e)
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }

            if(cboTipoTraslape.Text == "ALAMBRE")
            {
                if(Convert.ToDouble(txtFl.Text) > 1830)
                {
                    MessageBox.Show("El FL para el tipo de traslape ALAMBRE no puede ser mayor a 1830","Validación del sistema");
                    txtFl.Text = "0";
                    return;
                }
            }

            if (cboTipoTraslape.Text == "POLIURETANO")
            {
                if (Convert.ToDouble(txtFl.Text) > 1830)
                {
                    MessageBox.Show("El FL para el tipo de traslape ALAMBRE no puede ser mayor a 1830", "Validación del sistema");
                    txtFl.Text = "0";
                    return;
                }
            }

            foreach (DataGridViewRow row in datalistadoRangoPrecio.Rows)
            {
                double fl = Convert.ToDouble(txtFl.Text);

                double flinicial = Convert.ToDouble(row.Cells[1].Value.ToString());
                double flfinal = Convert.ToDouble(row.Cells[2].Value.ToString());
                double precio = Convert.ToDouble(row.Cells[3].Value.ToString());

                if (fl >= flinicial && fl <= flfinal)
                {
                    lvlValorCostoPlatinasChapas.Text = Convert.ToString(precio);
                }
            }
        }

        private void txtL_TextChanged(object sender, EventArgs e)
        {
            if (cboTipoTraslape.Text == "ALAMBRE")
            {
                if (Convert.ToDouble(txtL.Text) > 1830)
                {
                    MessageBox.Show("El L para el tipo de traslape ALAMBRE no puede ser mayor a 1830", "Validación del sistema");
                    txtL.Text = "0";
                    return;
                }
            }
        }

        private void cboDiaAlambre_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboDiaAlambre.SelectedValue != null)
            {
                int iddiemtro = Convert.ToInt32(cboDiaAlambre.SelectedValue.ToString());
                CargarDiametroVarila(iddiemtro);
                CargarAberturas(iddiemtro);
            }
        }

        private void cboDiametroVarilla_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboDiametroVarilla.SelectedValue != null)
            {
                int iddiemtro = Convert.ToInt32(cboDiametroVarilla.SelectedValue.ToString());
                CargarValoresRecursosDiametrosVarillas(iddiemtro);
            }
        }

        private void cboAplicaPliegues_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboAplicaPliegues.Text == "SI")
            {
                lblValorPliegues.Text = datalistadoMallasTermofundidasVflexPliegues.SelectedCells[1].Value.ToString();
            }
            else
            {
                lblValorPliegues.Text = datalistadoMallasTermofundidasVflexPliegues.SelectedCells[2].Value.ToString();
            }

            Calcular1_Spa_Alambre();
        }

        private void txtNumeroCuerdas_TextChanged(object sender, EventArgs e)
        {
            int valorNumeroCuerdas = 0;

            if (txtNumeroCuerdas.Text == "")
            {
                valorNumeroCuerdas = 0;
            }
            else
            {
                valorNumeroCuerdas = Convert.ToInt32(txtNumeroCuerdas.Text);
            }

            RecursosNuemroCuerdas(Convert.ToInt32(valorNumeroCuerdas));

            if (datalistadoNumeroCuerdasDatos.Rows.Count == 0)
            {
                RecursosNuemroCuerdas(000);
            }

            lblCuerdaTiempoHH.Text = datalistadoNumeroCuerdasDatos.SelectedCells[2].Value.ToString();
        }

        private void btnCalcular_Click(object sender, EventArgs e)
        {
            if (txtCantidad.Text == "")
            {
                MessageBox.Show("Falto ingresar la cantidad", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtSpa.Text == "")
            {
                MessageBox.Show("Falto ingresar el campo SPA", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtFl.Text == "")
            {
                MessageBox.Show("Falto ingresar el FL", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtL.Text == "")
            {
                MessageBox.Show("Falto ingresar el L", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtNumeroCuerdas.Text == "")
            {
                MessageBox.Show("Falto ingresar el Número de Cuerdas", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (cboTipoTraslape.Text == "ALAMBRE")
            {
                //ALAMBRES-----------------------
                Calcular1_Spa_Alambre();
                Calcular2_NumeroVarillas_Alambre();

                if (cboDiametroVarilla.SelectedValue != null)
                {
                    int iddiemtro = Convert.ToInt32(cboDiametroVarilla.SelectedValue.ToString());
                    CargarValoresRecursosDiametrosVarillas(iddiemtro);
                }

                Calcular3_NumeroVarillasEnteras_Alambre();
                Calcular4_SpaAlambres_Alambre();
                Calcular5_NumeroAlambres_Alambre();
                Calcular6_PesoAlambres_Alambre();
                Calcular7_MetrosPoliuretano_Alambre();
                Calcular8_CostoVarillas_Alambre();
                Calcular9_CostoAlambres_Alambre();
                Calcular10_CostoDiscos_Alambre();
                Calcular11_CostoChapas_Alambre();
                Calcular12_CostoCuerdasPorliuretano_Alambre();

                if (cboDiametroVarilla.SelectedValue != null)
                {
                    int iddiemtro = Convert.ToInt32(cboDiametroVarilla.SelectedValue.ToString());
                    CargarTablaCalculosHorasHombre_Alambre(iddiemtro);
                }

                Calcular13_CostosHoraHombre_Alambre();
                Calcular14_CostoCIF_Alambre();
                Calcular14_CostoTotal_Alambre();
            }
            else
            {
                //POLIURETANO-----------------------
                Calcular1_Spa_Poliuretano();
                Calcular2_NumeroVarillas_Poliuretano();

                if (cboDiametroVarilla.SelectedValue != null)
                {
                    int iddiemtro = Convert.ToInt32(cboDiametroVarilla.SelectedValue.ToString());
                    CargarValoresRecursosDiametrosVarillas(iddiemtro);
                }

                Calcular3_NumeroVarillasEnteras_Poliuretano();
                Calcular4_SpaAlambres_Poliuretano();
                Calcular5_NumeroAlambres_Poliuretano();
                Calcular6_PesoAlambres_Poliuiretano();
                Calcular7_MetrosPoliuretano_Poliuretano();
                Calcular8_PesoPoliuretanoTraslape_Poliuretano();
                Calcular9_CostoVarillas_Poliuretano();
                Calcular10_CostoAlambres_Poliuretano();
                Calcular11_CostoDiscos_Poliuretano();
                Calcular12_CostoChapas_Poliuretano();
                Calcular13_CostoCuerdasPorliuretano_Poliuretano();
                Calcular14_CostoTraslape_Poliuretano();

                if (cboDiametroVarilla.SelectedValue != null)
                {
                    int iddiemtro = Convert.ToInt32(cboDiametroVarilla.SelectedValue.ToString());
                    CargarTablaCalculosHorasHombre_Poliuretano(iddiemtro);
                }

                Calcular15_CostosHoraHombre_Poliuretano();
                Calcular16_CostoCIF_Poliuretano();
                Calcular16_CostoTotal_Poliuretano();
            }
        }
        //--------------------------------------------------------------------------------

        //CALCULOS ALAMBRE--------------------------------------------------------------------
        public void Calcular1_Spa_Alambre()
        {
            if (txtSpa.Text == "" || txtSpa.Text == null) { txtSpa.Text = "0"; }
            if (lblValorPliegues.Text == "*" || lblValorPliegues.Text == null) { lblValorPliegues.Text = "0"; }

            double spa = Convert.ToDouble(txtSpa.Text);
            double valorpliegues = Convert.ToDouble(lblValorPliegues.Text);

            resultadoSpa_Alambre = spa + valorpliegues;
            resultadoSpa_Alambre = Math.Round(resultadoSpa_Alambre, 2);

            string resultadoSpa_AlambreS = Convert.ToString(resultadoSpa_Alambre);

            if (resultadoSpa_AlambreS.Length > 7)
            {
                txtSpaVarilla_Alambre.Text = string.Format("{0}", resultadoSpa_AlambreS.Substring(0, 7));
            }
            else
            {
                txtSpaVarilla_Alambre.Text = Convert.ToString(resultadoSpa_AlambreS);
            }
        }

        public void Calcular2_NumeroVarillas_Alambre()
        {
            if (txtL.Text == "" || txtL.Text == null) { txtL.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre.Text == null) { cboDiaAlambre.Text = "0"; }
            if (cboAbertura.Text == "" || cboAbertura.Text == null) { cboAbertura.Text = "0"; }
            if (cboDiametroVarilla.Text == "" || cboDiametroVarilla.Text == null) { cboDiametroVarilla.Text = "0"; }

            double L = Convert.ToDouble(txtL.Text);
            double diametroalambre = Convert.ToDouble(cboDiaAlambre.Text);
            double abertura = Convert.ToDouble(cboAbertura.Text);
            double diametrovarilla = Convert.ToDouble(cboDiametroVarilla.Text);

            resultadoNumeroVarillas_Alambre = (L / (diametroalambre + abertura + diametrovarilla) - 2);
            resultadoNumeroVarillas_Alambre = Math.Round(resultadoNumeroVarillas_Alambre, 2);

            string resultadoNumeroVarillas_AlambreS = Convert.ToString(resultadoNumeroVarillas_Alambre);

            if (resultadoNumeroVarillas_AlambreS.Length > 7)
            {
                txtNumeroVarillas_Alambre.Text = string.Format("{0}", resultadoNumeroVarillas_AlambreS.Substring(0, 7));
            }
            else
            {
                txtNumeroVarillas_Alambre.Text = Convert.ToString(resultadoNumeroVarillas_AlambreS);
            }
        }

        public void Calcular3_NumeroVarillasEnteras_Alambre()
        {
            if (txtNumeroVarillas_Alambre.Text == "" || txtNumeroVarillas_Alambre.Text == null) { txtNumeroVarillas_Alambre.Text = "0"; }
            if (txtPartesVarilla_Alambre.Text == "" || txtPartesVarilla_Alambre.Text == null) { txtPartesVarilla_Alambre.Text = "0"; }

            double numerovarillas = Convert.ToDouble(txtNumeroVarillas_Alambre.Text);
            double partevarillas = Convert.ToDouble(txtPartesVarilla_Alambre.Text);

            resultadoNumeroVarillasexternas_Alambre = numerovarillas / partevarillas;
            resultadoNumeroVarillasexternas_Alambre = Math.Ceiling(resultadoNumeroVarillasexternas_Alambre);

            string resultadoNumeroVarillasexternas_AlambreS = Convert.ToString(resultadoNumeroVarillasexternas_Alambre);

            if (resultadoNumeroVarillasexternas_AlambreS.Length > 7)
            {
                txtNumeroVarillasEnteras_Alambre.Text = string.Format("{0}", resultadoNumeroVarillasexternas_AlambreS.Substring(0, 7));
            }
            else
            {
                txtNumeroVarillasEnteras_Alambre.Text = Convert.ToString(resultadoNumeroVarillasexternas_AlambreS);
            }
        }

        public void Calcular4_SpaAlambres_Alambre()
        {
            if (txtSpa.Text == "" || txtSpa.Text == null) { txtSpa.Text = "0"; }
            if (lblValorSpaAlambre_Alambre.Text == "***" || lblValorSpaAlambre_Alambre.Text == null) { lblValorSpaAlambre_Alambre.Text = "0"; }

            double spa = Convert.ToDouble(txtSpa.Text);
            double valorspaalambre = Convert.ToDouble(lblValorSpaAlambre_Alambre.Text);

            resultadoSpaAlambres_Alambre = spa + valorspaalambre;
            resultadoSpaAlambres_Alambre = Math.Round(resultadoSpaAlambres_Alambre, 2);

            string resultadoSpaAlambres_AlambreS = Convert.ToString(resultadoSpaAlambres_Alambre);

            if (resultadoSpaAlambres_AlambreS.Length > 7)
            {
                txtSpaAlambres_Alambre.Text = string.Format("{0}", resultadoSpaAlambres_AlambreS.Substring(0, 7));
            }
            else
            {
                txtSpaAlambres_Alambre.Text = Convert.ToString(resultadoSpaAlambres_AlambreS);
            }
        }

        public void Calcular5_NumeroAlambres_Alambre()
        {
            if (txtL.Text == "" || txtL.Text == null) { txtL.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre.Text == null) { cboDiaAlambre.Text = "0"; }
            if (cboAbertura.Text == "" || cboAbertura.Text == null) { cboAbertura.Text = "0"; }
            if (cboDiametroVarilla.Text == "" || cboDiametroVarilla.Text == null) { cboDiametroVarilla.Text = "0"; }

            double L = Convert.ToDouble(txtL.Text);
            double diametroalambre = Convert.ToDouble(cboDiaAlambre.Text);
            double abertura = Convert.ToDouble(cboAbertura.Text);
            double diametrovarilla = Convert.ToDouble(cboDiametroVarilla.Text);

            resultadoNumeroAlambres_Alambre = (L / (diametroalambre + abertura + diametrovarilla) - 2);
            resultadoNumeroAlambres_Alambre = Math.Round(resultadoNumeroAlambres_Alambre, 2);

            string resultadoNumeroAlambres_AlambreS = Convert.ToString(resultadoNumeroAlambres_Alambre);

            if (resultadoNumeroAlambres_AlambreS.Length > 7)
            {
                txtNumeroAlambres_Alambre.Text = string.Format("{0}", resultadoNumeroAlambres_AlambreS.Substring(0, 7));
            }
            else
            {
                txtNumeroAlambres_Alambre.Text = Convert.ToString(resultadoNumeroAlambres_AlambreS);
            }
        }

        public void Calcular6_PesoAlambres_Alambre()
        {
            if (lblPesoMetro.Text == "***" || lblPesoMetro.Text == null) { lblPesoMetro.Text = "0"; }
            if (txtNumeroAlambres_Alambre.Text == "" || txtNumeroAlambres_Alambre.Text == null) { txtNumeroAlambres_Alambre.Text = "0"; }
            if (txtSpaAlambres_Alambre.Text == "" || txtSpaAlambres_Alambre.Text == null) { txtSpaAlambres_Alambre.Text = "0"; }

            double pesometros = Convert.ToDouble(lblPesoMetro.Text);
            double spalambres = Convert.ToDouble(txtSpaAlambres_Alambre.Text);
            double nuemroalambres = Convert.ToDouble(txtNumeroAlambres_Alambre.Text);

            resultadoPesoAlambres_Alambre = (pesometros * spalambres / 1000) * nuemroalambres;
            resultadoPesoAlambres_Alambre = Math.Ceiling(resultadoPesoAlambres_Alambre);

            string resultadoPesoAlambres_AlambreS = Convert.ToString(resultadoPesoAlambres_Alambre);

            if (resultadoPesoAlambres_AlambreS.Length > 7)
            {
                txtPesoAlambre_Alambre.Text = string.Format("{0}", resultadoPesoAlambres_AlambreS.Substring(0, 7));
            }
            else
            {
                txtPesoAlambre_Alambre.Text = Convert.ToString(resultadoPesoAlambres_AlambreS);
            }
        }

        public void Calcular7_MetrosPoliuretano_Alambre()
        {
            if (txtL.Text == "" || txtL.Text == null) { txtL.Text = "0"; }
            if (txtNumeroCuerdas.Text == "" || txtNumeroCuerdas.Text == null) { txtNumeroCuerdas.Text = "0"; }
            if (lvlValorMetrosPoliuretano.Text == "***" || lvlValorMetrosPoliuretano.Text == null) { lvlValorMetrosPoliuretano.Text = "0"; }

            double L = Convert.ToDouble(txtL.Text);
            double nuemrocuerdas = Convert.ToDouble(txtNumeroCuerdas.Text);
            double valormetrospoliuretano = Convert.ToDouble(lvlValorMetrosPoliuretano.Text);

            resultadoMetrosPoliuretano_Alambre = ((L + valormetrospoliuretano) / 1000) *nuemrocuerdas;
            resultadoMetrosPoliuretano_Alambre = Math.Ceiling(resultadoMetrosPoliuretano_Alambre);

            string resultadoMetrosPoliuretano_AlambreS = Convert.ToString(resultadoMetrosPoliuretano_Alambre);

            if (resultadoMetrosPoliuretano_AlambreS.Length > 7)
            {
                txtMetrosPoliuretano_Alambre.Text = string.Format("{0}", resultadoMetrosPoliuretano_AlambreS.Substring(0, 7));
            }
            else
            {
                txtMetrosPoliuretano_Alambre.Text = Convert.ToString(resultadoMetrosPoliuretano_AlambreS);
            }
        }

        public void Calcular8_CostoVarillas_Alambre()
        {
            if (txtNumeroVarillasEnteras_Alambre.Text == "" || txtNumeroVarillasEnteras_Alambre.Text == null) { txtNumeroVarillasEnteras_Alambre.Text = "0"; }
            if (lblCostoVarilla.Text == "***" || lblCostoVarilla.Text == null) { lblCostoVarilla.Text = "0"; }

            double numerovarillaenteras = Convert.ToDouble(txtNumeroVarillasEnteras_Alambre.Text);
            double costovarillas = Convert.ToDouble(lblCostoVarilla.Text);

            resultadoCostoVarillas_Alambre = numerovarillaenteras * costovarillas;
            resultadoCostoVarillas_Alambre = Math.Round(resultadoCostoVarillas_Alambre, 2);

            string resultadoCostoVarillas_AlambreS = Convert.ToString(resultadoCostoVarillas_Alambre);

            if (resultadoCostoVarillas_AlambreS.Length > 7)
            {
                txtCostoVarilla_Alambre.Text = string.Format("{0}", resultadoCostoVarillas_AlambreS.Substring(0, 7));
            }
            else
            {
                txtCostoVarilla_Alambre.Text = Convert.ToString(resultadoCostoVarillas_AlambreS);
            }
        }

        public void Calcular9_CostoAlambres_Alambre()
        {
            if (txtPesoAlambre_Alambre.Text == "" || txtPesoAlambre_Alambre.Text == null) { txtPesoAlambre_Alambre.Text = "0"; }
            if (lblPrecioAlambre.Text == "***" || lblPrecioAlambre.Text == null) { lblPrecioAlambre.Text = "0"; }

            double pesoalambre = Convert.ToDouble(txtPesoAlambre_Alambre.Text);
            double costoalambre = Convert.ToDouble(lblPrecioAlambre.Text);

            resultadoCostoAlambre_Alambre = pesoalambre * costoalambre;
            resultadoCostoAlambre_Alambre = Math.Round(resultadoCostoAlambre_Alambre, 2);

            string resultadoCostoAlambre_AlambreS = Convert.ToString(resultadoCostoAlambre_Alambre);

            if (resultadoCostoAlambre_AlambreS.Length > 7)
            {
                txtCostoAlambre_Alambre.Text = string.Format("{0}", resultadoCostoAlambre_AlambreS.Substring(0, 7));
            }
            else
            {
                txtCostoAlambre_Alambre.Text = Convert.ToString(resultadoCostoAlambre_AlambreS);
            }
        }

        public void Calcular10_CostoDiscos_Alambre()
        {
            if (txtCharDiscos_Alambre.Text == "" || txtCharDiscos_Alambre.Text == null) { txtCharDiscos_Alambre.Text = "0"; }
            if (lblCostoDiscos.Text == "***" || lblCostoDiscos.Text == null) { lblCostoDiscos.Text = "0"; }

            double cantidaddiscos = Convert.ToDouble(txtCharDiscos_Alambre.Text);
            double costodiscos = Convert.ToDouble(lblCostoDiscos.Text);

            resultadoCostoDiscos_Alambre = cantidaddiscos * costodiscos;
            resultadoCostoDiscos_Alambre = Math.Round(resultadoCostoDiscos_Alambre, 2);

            string resultadoCostoDiscos_AlambreS = Convert.ToString(resultadoCostoDiscos_Alambre);

            if (resultadoCostoDiscos_AlambreS.Length > 7)
            {
                txtCostoDiscos_Alambre.Text = string.Format("{0}", resultadoCostoDiscos_AlambreS.Substring(0, 7));
            }
            else
            {
                txtCostoDiscos_Alambre.Text = Convert.ToString(resultadoCostoDiscos_AlambreS);
            }
        }

        public void Calcular11_CostoChapas_Alambre()
        {
            if (lblCantidadChapas.Text == "***" || lblCantidadChapas.Text == null) { lblCantidadChapas.Text = "0"; }
            if (lvlValorCostoPlatinasChapas.Text == "***" || lvlValorCostoPlatinasChapas.Text == null) { lvlValorCostoPlatinasChapas.Text = "0"; }

            double cantidadchapas = Convert.ToDouble(lblCantidadChapas.Text);
            double costocapas = Convert.ToDouble(lvlValorCostoPlatinasChapas.Text);

            resultadoCostoChapas_Alambre = cantidadchapas * costocapas;
            resultadoCostoChapas_Alambre = Math.Round(resultadoCostoChapas_Alambre, 2);

            string resultadoCostoChapas_AlambreS = Convert.ToString(resultadoCostoChapas_Alambre);

            if (resultadoCostoChapas_AlambreS.Length > 7)
            {
                tctCostoChapas_Alambre.Text = string.Format("{0}", resultadoCostoChapas_AlambreS.Substring(0, 7));
            }
            else
            {
                tctCostoChapas_Alambre.Text = Convert.ToString(resultadoCostoChapas_AlambreS);
            }
        }

        public void Calcular12_CostoCuerdasPorliuretano_Alambre()
        {
            if (txtMetrosPoliuretano_Alambre.Text == "" || txtMetrosPoliuretano_Alambre.Text == null) { txtMetrosPoliuretano_Alambre.Text = "0"; }
            if (lblCostoPoliuretano.Text == "***" || lblCostoPoliuretano.Text == null) { lblCostoPoliuretano.Text = "0"; }

            double metrospoliuretano = Convert.ToDouble(txtMetrosPoliuretano_Alambre.Text);
            double costopoliuretano = Convert.ToDouble(lblCostoPoliuretano.Text);

            resultadoCostoCuerdasPoliuretano_Alambre = metrospoliuretano * costopoliuretano;
            resultadoCostoCuerdasPoliuretano_Alambre = Math.Round(resultadoCostoCuerdasPoliuretano_Alambre, 2);

            string resultadoCostoCuerdasPoliuretano_AlambreS = Convert.ToString(resultadoCostoCuerdasPoliuretano_Alambre);

            if (resultadoCostoCuerdasPoliuretano_AlambreS.Length > 7)
            {
                txtCostoCuerdasPoliuretano_Alambre.Text = string.Format("{0}", resultadoCostoCuerdasPoliuretano_AlambreS.Substring(0, 7));
            }
            else
            {
                txtCostoCuerdasPoliuretano_Alambre.Text = Convert.ToString(resultadoCostoCuerdasPoliuretano_AlambreS);
            }
        }

        public void Calcular13_CostosHoraHombre_Alambre()
        {
            double costohrahombre = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[9].Value.ToString());


            costohrahombre = Math.Round(costohrahombre, 2);
            string costohrahombreS = Convert.ToString(costohrahombre);

            txtCostoHoraHombre_Alambre.Text = costohrahombreS;
        }

        public void Calcular14_CostoCIF_Alambre()
        {
            if (txtCostoVarilla_Alambre.Text == "" || txtCostoVarilla_Alambre.Text == null) { txtCostoVarilla_Alambre.Text = "0"; }
            if (txtCostoAlambre_Alambre.Text == "" || txtCostoAlambre_Alambre.Text == null) { txtCostoAlambre_Alambre.Text = "0"; }
            if (txtCostoDiscos_Alambre.Text == "" || txtCostoDiscos_Alambre.Text == null) { txtCostoDiscos_Alambre.Text = "0"; }
            if (tctCostoChapas_Alambre.Text == "" || tctCostoChapas_Alambre.Text == null) { tctCostoChapas_Alambre.Text = "0"; }
            if (txtCostoCuerdasPoliuretano_Alambre.Text == "" || txtCostoCuerdasPoliuretano_Alambre.Text == null) { txtCostoCuerdasPoliuretano_Alambre.Text = "0"; }
            if (txtCostoHoraHombre_Alambre.Text == "" || txtCostoHoraHombre_Alambre.Text == null) { txtCostoHoraHombre_Alambre.Text = "0"; }

            double costovarillas = Convert.ToDouble(txtCostoVarilla_Alambre.Text);
            double costoalambre = Convert.ToDouble(txtCostoAlambre_Alambre.Text);
            double costodiscos = Convert.ToDouble(txtCostoDiscos_Alambre.Text);
            double costochapas = Convert.ToDouble(tctCostoChapas_Alambre.Text);
            double costocuerdaspoliuretano = Convert.ToDouble(txtCostoCuerdasPoliuretano_Alambre.Text);
            double costohorahomre = Convert.ToDouble(txtCostoHoraHombre_Alambre.Text);
            double porcentajeCIF = Convert.ToDouble(lblPorcentajeCIF_Alambre.Text);

            resultadoCostoCIF_Alambre = (costovarillas + costoalambre + costodiscos + costochapas + costocuerdaspoliuretano + costohorahomre) * porcentajeCIF;
            resultadoCostoCIF_Alambre = Math.Round(resultadoCostoCIF_Alambre, 2);

            string resultadoCostoCIF_AlambreS = Convert.ToString(resultadoCostoCIF_Alambre);

            if (resultadoCostoCIF_AlambreS.Length > 7)
            {
                txtCostoIndirectoFabricacion_Alabre.Text = string.Format("{0}", resultadoCostoCIF_AlambreS.Substring(0, 7));
            }
            else
            {
                txtCostoIndirectoFabricacion_Alabre.Text = Convert.ToString(resultadoCostoCIF_AlambreS);
            }
        }

        public void Calcular14_CostoTotal_Alambre()
        {
            if (txtCostoVarilla_Alambre.Text == "" || txtCostoVarilla_Alambre.Text == null) { txtCostoVarilla_Alambre.Text = "0"; }
            if (txtCostoAlambre_Alambre.Text == "" || txtCostoAlambre_Alambre.Text == null) { txtCostoAlambre_Alambre.Text = "0"; }
            if (txtCostoDiscos_Alambre.Text == "" || txtCostoDiscos_Alambre.Text == null) { txtCostoDiscos_Alambre.Text = "0"; }
            if (tctCostoChapas_Alambre.Text == "" || tctCostoChapas_Alambre.Text == null) { tctCostoChapas_Alambre.Text = "0"; }
            if (txtCostoCuerdasPoliuretano_Alambre.Text == "" || txtCostoCuerdasPoliuretano_Alambre.Text == null) { txtCostoCuerdasPoliuretano_Alambre.Text = "0"; }
            if (txtCostoHoraHombre_Alambre.Text == "" || txtCostoHoraHombre_Alambre.Text == null) { txtCostoHoraHombre_Alambre.Text = "0"; }
            if (txtCostoIndirectoFabricacion_Alabre.Text == "" || txtCostoIndirectoFabricacion_Alabre.Text == null) { txtCostoIndirectoFabricacion_Alabre.Text = "0"; }

            double costovarillas = Convert.ToDouble(txtCostoVarilla_Alambre.Text);
            double costoalambre = Convert.ToDouble(txtCostoAlambre_Alambre.Text);
            double costodiscos = Convert.ToDouble(txtCostoDiscos_Alambre.Text);
            double costochapas = Convert.ToDouble(tctCostoChapas_Alambre.Text);
            double costocuerdaspoliuretano = Convert.ToDouble(txtCostoCuerdasPoliuretano_Alambre.Text);
            double costohorahomre = Convert.ToDouble(txtCostoHoraHombre_Alambre.Text);
            double costoindirectos = Convert.ToDouble(txtCostoIndirectoFabricacion_Alabre.Text);

            resultadoCostoTotal_Alambre = costovarillas + costoalambre + costodiscos + costochapas + costocuerdaspoliuretano + costohorahomre + costoindirectos;
            resultadoCostoTotal_Alambre = Math.Round(resultadoCostoTotal_Alambre, 2);

            string resultadoCostoTotal_AlambreS = Convert.ToString(resultadoCostoTotal_Alambre);

            if (resultadoCostoTotal_AlambreS.Length > 7)
            {
                txtCostoProduccion_Alambre.Text = string.Format("{0}", resultadoCostoTotal_AlambreS.Substring(0, 7));
            }
            else
            {
                txtCostoProduccion_Alambre.Text = Convert.ToString(resultadoCostoTotal_AlambreS);
            }
        }
        //-------------------------------------------------------------------------------
        
        //CALCULOS POLIURETANO--------------------------------------------------------------------
        public void Calcular1_Spa_Poliuretano()
        {
            if (txtSpa.Text == "" || txtSpa.Text == null) { txtSpa.Text = "0"; }
            if (lblValorPliegues.Text == "*" || lblValorPliegues.Text == null) { lblValorPliegues.Text = "0"; }

            double spa = Convert.ToDouble(txtSpa.Text);
            double valorpliegues = Convert.ToDouble(lblValorPliegues.Text);

            resultadoSpa_Poliuretano = spa + valorpliegues;
            resultadoSpa_Poliuretano = Math.Round(resultadoSpa_Poliuretano, 2);

            string resultadoSpa_PoliuretanoS = Convert.ToString(resultadoSpa_Poliuretano);

            if (resultadoSpa_PoliuretanoS.Length > 7)
            {
                txtSpaVarilla_Poliuretano.Text = string.Format("{0}", resultadoSpa_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtSpaVarilla_Poliuretano.Text = Convert.ToString(resultadoSpa_PoliuretanoS);
            }
        }

        public void Calcular2_NumeroVarillas_Poliuretano()
        {
            if (txtFl.Text == "" || txtFl.Text == null) { txtFl.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre.Text == null) { cboDiaAlambre.Text = "0"; }
            if (cboAbertura.Text == "" || cboAbertura.Text == null) { cboAbertura.Text = "0"; }
            if (cboDiametroVarilla.Text == "" || cboDiametroVarilla.Text == null) { cboDiametroVarilla.Text = "0"; }

            double FL = Convert.ToDouble(txtFl.Text);
            double diametroalambre = Convert.ToDouble(cboDiaAlambre.Text);
            double abertura = Convert.ToDouble(cboAbertura.Text);
            double diametrovarilla = Convert.ToDouble(cboDiametroVarilla.Text);

            resultadoNumeroVarillas_Poliuretano = (FL / (diametroalambre + abertura + diametrovarilla) - 2);
            resultadoNumeroVarillas_Poliuretano = Math.Round(resultadoNumeroVarillas_Poliuretano, 2);

            string resultadoNumeroVarillas_PoliuretanoS = Convert.ToString(resultadoNumeroVarillas_Poliuretano);

            if (resultadoNumeroVarillas_PoliuretanoS.Length > 7)
            {
                txtNumeroVarillas_Poliuretano.Text = string.Format("{0}", resultadoNumeroVarillas_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtNumeroVarillas_Poliuretano.Text = Convert.ToString(resultadoNumeroVarillas_PoliuretanoS);
            }
        }

        public void Calcular3_NumeroVarillasEnteras_Poliuretano()
        {
            if (txtNumeroVarillas_Poliuretano.Text == "" || txtNumeroVarillas_Poliuretano.Text == null) { txtNumeroVarillas_Poliuretano.Text = "0"; }
            if (txtPartesVarilla_Poliuretano.Text == "" || txtPartesVarilla_Poliuretano.Text == null) { txtPartesVarilla_Poliuretano.Text = "0"; }

            double numerovarillas = Convert.ToDouble(txtNumeroVarillas_Poliuretano.Text);
            double partevarillas = Convert.ToDouble(txtPartesVarilla_Poliuretano.Text);

            resultadoNumeroVarillasexternas_Poliuretano = numerovarillas / partevarillas;
            resultadoNumeroVarillasexternas_Poliuretano = Math.Ceiling(resultadoNumeroVarillasexternas_Poliuretano);

            string resultadoNumeroVarillasexternas_PoliuretanoS = Convert.ToString(resultadoNumeroVarillasexternas_Poliuretano);

            if (resultadoNumeroVarillasexternas_PoliuretanoS.Length > 7)
            {
                txtNumeroVarillasEnteras_Poliuretano.Text = string.Format("{0}", resultadoNumeroVarillasexternas_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtNumeroVarillasEnteras_Poliuretano.Text = Convert.ToString(resultadoNumeroVarillasexternas_PoliuretanoS);
            }
        }

        public void Calcular4_SpaAlambres_Poliuretano()
        {
            if (txtSpa.Text == "" || txtSpa.Text == null) { txtSpa.Text = "0"; }
            if (lblValorSpaAlambre_Alambre.Text == "***" || lblValorSpaAlambre_Alambre.Text == null) { lblValorSpaAlambre_Alambre.Text = "0"; }

            double spa = Convert.ToDouble(txtSpa.Text);
            double valorspaalambre = Convert.ToDouble(lblValorSpaAlambre_Alambre.Text);

            resultadoSpaAlambres_Poliuretano = spa + valorspaalambre;
            resultadoSpaAlambres_Poliuretano = Math.Round(resultadoSpaAlambres_Poliuretano, 2);

            string resultadoSpaAlambres_PoliuretanoS = Convert.ToString(resultadoSpaAlambres_Poliuretano);

            if (resultadoSpaAlambres_PoliuretanoS.Length > 7)
            {
                txtSpaAlambres_Poliuretano.Text = string.Format("{0}", resultadoSpaAlambres_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtSpaAlambres_Poliuretano.Text = Convert.ToString(resultadoSpaAlambres_PoliuretanoS);
            }
        }

        public void Calcular5_NumeroAlambres_Poliuretano()
        {
            if (txtFl.Text == "" || txtFl.Text == null) { txtFl.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre.Text == null) { cboDiaAlambre.Text = "0"; }
            if (cboAbertura.Text == "" || cboAbertura.Text == null) { cboAbertura.Text = "0"; }
            if (cboDiametroVarilla.Text == "" || cboDiametroVarilla.Text == null) { cboDiametroVarilla.Text = "0"; }

            double FL = Convert.ToDouble(txtFl.Text);
            double diametroalambre = Convert.ToDouble(cboDiaAlambre.Text);
            double abertura = Convert.ToDouble(cboAbertura.Text);
            double diametrovarilla = Convert.ToDouble(cboDiametroVarilla.Text);

            resultadoNumeroAlambres_Poliuretano = (FL / (diametroalambre + abertura + diametrovarilla) - 2);
            resultadoNumeroAlambres_Poliuretano = Math.Round(resultadoNumeroAlambres_Poliuretano, 2);

            string resultadoNumeroAlambres_PoliuretanoS = Convert.ToString(resultadoNumeroAlambres_Poliuretano);

            if (resultadoNumeroAlambres_PoliuretanoS.Length > 7)
            {
                txtNumeroAlambres_Poliuretano.Text = string.Format("{0}", resultadoNumeroAlambres_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtNumeroAlambres_Poliuretano.Text = Convert.ToString(resultadoNumeroAlambres_PoliuretanoS);
            }
        }

        public void Calcular6_PesoAlambres_Poliuiretano()
        {
            if (lblPesoMetro.Text == "***" || lblPesoMetro.Text == null) { lblPesoMetro.Text = "0"; }
            if (txtNumeroAlambres_Poliuretano.Text == "" || txtNumeroAlambres_Poliuretano.Text == null) { txtNumeroAlambres_Poliuretano.Text = "0"; }
            if (txtSpaAlambres_Poliuretano.Text == "" || txtSpaAlambres_Poliuretano.Text == null) { txtSpaAlambres_Poliuretano.Text = "0"; }

            double pesometros = Convert.ToDouble(lblPesoMetro.Text);
            double spalambres = Convert.ToDouble(txtSpaAlambres_Poliuretano.Text);
            double nuemroalambres = Convert.ToDouble(txtNumeroAlambres_Poliuretano.Text);

            resultadoPesoAlambres_Poliuretano = (pesometros * spalambres / 1000) * nuemroalambres;
            resultadoPesoAlambres_Poliuretano = Math.Ceiling(resultadoPesoAlambres_Poliuretano);

            string resultadoPesoAlambres_PoliuretanoS = Convert.ToString(resultadoPesoAlambres_Poliuretano);

            if (resultadoPesoAlambres_PoliuretanoS.Length > 7)
            {
                txtPesoAlambre_Poliuretano.Text = string.Format("{0}", resultadoPesoAlambres_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtPesoAlambre_Poliuretano.Text = Convert.ToString(resultadoPesoAlambres_PoliuretanoS);
            }
        }

        public void Calcular7_MetrosPoliuretano_Poliuretano()
        {
            if (txtFl.Text == "" || txtFl.Text == null) { txtFl.Text = "0"; }
            if (txtNumeroCuerdas.Text == "" || txtNumeroCuerdas.Text == null) { txtNumeroCuerdas.Text = "0"; }
            if (lvlValorMetrosPoliuretano.Text == "***" || lvlValorMetrosPoliuretano.Text == null) { lvlValorMetrosPoliuretano.Text = "0"; }

            double FL = Convert.ToDouble(txtFl.Text);
            double nuemrocuerdas = Convert.ToDouble(txtNumeroCuerdas.Text);
            double valormetrospoliuretano = Convert.ToDouble(lvlValorMetrosPoliuretano.Text);

            resultadoMetrosPoliuretano_Poliuretano = ((FL + valormetrospoliuretano) / 1000) * nuemrocuerdas;
            resultadoMetrosPoliuretano_Poliuretano = Math.Ceiling(resultadoMetrosPoliuretano_Poliuretano);

            string resultadoMetrosPoliuretano_PoliuretanoS = Convert.ToString(resultadoMetrosPoliuretano_Poliuretano);

            if (resultadoMetrosPoliuretano_PoliuretanoS.Length > 7)
            {
                txtMetrosPoliuretano_Poliuretano.Text = string.Format("{0}", resultadoMetrosPoliuretano_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtMetrosPoliuretano_Poliuretano.Text = Convert.ToString(resultadoMetrosPoliuretano_PoliuretanoS);
            }
        }

        public void Calcular8_PesoPoliuretanoTraslape_Poliuretano()
        {
            if (txtSpa.Text == "" || txtSpa.Text == null) { txtSpa.Text = "0"; }
            if (txtL.Text == "" || txtL.Text == null) { txtL.Text = "0"; }
            if (txtFl.Text == "" || txtFl.Text == null) { txtFl.Text = "0"; }

            double spa = Convert.ToDouble(txtSpa.Text);
            double l = Convert.ToDouble(txtL.Text);
            double fl = Convert.ToDouble(txtFl.Text);

            resultadoPesoPoliuretanoTraslape_Poliuretano = (spa / 1000) * ((l - fl + 40) / 1000) * 0.008 * 1550 * 1.1;
            //resultadoPesoPoliuretanoTraslape_Poliuretano = Math.Round(resultadoPesoPoliuretanoTraslape_Poliuretano,2);

            string resultadoPesoPoliuretanoTraslape_PoliuretanoS = Convert.ToString(resultadoPesoPoliuretanoTraslape_Poliuretano);

            if (resultadoPesoPoliuretanoTraslape_PoliuretanoS.Length > 7)
            {
                txtPesoPoliuretanoTraslape_Poliuretano.Text = string.Format("{0}", resultadoPesoPoliuretanoTraslape_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtPesoPoliuretanoTraslape_Poliuretano.Text = Convert.ToString(resultadoPesoPoliuretanoTraslape_PoliuretanoS);
            }
        }

        public void Calcular9_CostoVarillas_Poliuretano()
        {
            if (txtNumeroVarillasEnteras_Poliuretano.Text == "" || txtNumeroVarillasEnteras_Poliuretano.Text == null) { txtNumeroVarillasEnteras_Poliuretano.Text = "0"; }
            if (lblCostoVarilla.Text == "***" || lblCostoVarilla.Text == null) { lblCostoVarilla.Text = "0"; }

            double numerovarillaenteras = Convert.ToDouble(txtNumeroVarillasEnteras_Poliuretano.Text);
            double costovarillas = Convert.ToDouble(lblCostoVarilla.Text);

            resultadoCostoVarillas_Poliuretano = numerovarillaenteras * costovarillas;
            resultadoCostoVarillas_Poliuretano = Math.Round(resultadoCostoVarillas_Poliuretano, 2);

            string resultadoCostoVarillas_PoliuretanoS = Convert.ToString(resultadoCostoVarillas_Poliuretano);

            if (resultadoCostoVarillas_PoliuretanoS.Length > 7)
            {
                txtCostoVarilla_Poliuretano.Text = string.Format("{0}", resultadoCostoVarillas_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtCostoVarilla_Poliuretano.Text = Convert.ToString(resultadoCostoVarillas_PoliuretanoS);
            }
        }

        public void Calcular10_CostoAlambres_Poliuretano()
        {
            if (txtPesoAlambre_Poliuretano.Text == "" || txtPesoAlambre_Poliuretano.Text == null) { txtPesoAlambre_Poliuretano.Text = "0"; }
            if (lblPrecioAlambre.Text == "***" || lblPrecioAlambre.Text == null) { lblPrecioAlambre.Text = "0"; }

            double pesoalambre = Convert.ToDouble(txtPesoAlambre_Poliuretano.Text);
            double costoalambre = Convert.ToDouble(lblPrecioAlambre.Text);

            resultadoCostoAlambre_Poliuretano = pesoalambre * costoalambre;
            resultadoCostoAlambre_Poliuretano = Math.Round(resultadoCostoAlambre_Poliuretano, 2);

            string resultadoCostoAlambre_PoliuretanoS = Convert.ToString(resultadoCostoAlambre_Poliuretano);

            if (resultadoCostoAlambre_PoliuretanoS.Length > 7)
            {
                txtCostoAlambre_Poliuretano.Text = string.Format("{0}", resultadoCostoAlambre_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtCostoAlambre_Poliuretano.Text = Convert.ToString(resultadoCostoAlambre_PoliuretanoS);
            }
        }

        public void Calcular11_CostoDiscos_Poliuretano()
        {
            if (txtCharDiscos_Poliuretano.Text == "" || txtCharDiscos_Poliuretano.Text == null) { txtCharDiscos_Poliuretano.Text = "0"; }
            if (lblCostoDiscos.Text == "***" || lblCostoDiscos.Text == null) { lblCostoDiscos.Text = "0"; }

            double cantidaddiscos = Convert.ToDouble(txtCharDiscos_Poliuretano.Text);
            double costodiscos = Convert.ToDouble(lblCostoDiscos.Text);

            resultadoCostoDiscos_Poliuretano = cantidaddiscos * costodiscos;
            resultadoCostoDiscos_Poliuretano = Math.Round(resultadoCostoDiscos_Poliuretano, 2);

            string resultadoCostoDiscos_PoliuretanoS = Convert.ToString(resultadoCostoDiscos_Poliuretano);

            if (resultadoCostoDiscos_PoliuretanoS.Length > 7)
            {
                txtCostoDiscos_Poliretano.Text = string.Format("{0}", resultadoCostoDiscos_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtCostoDiscos_Poliretano.Text = Convert.ToString(resultadoCostoDiscos_PoliuretanoS);
            }
        }

        public void Calcular12_CostoChapas_Poliuretano()
        {
            if (lblCantidadChapas.Text == "***" || lblCantidadChapas.Text == null) { lblCantidadChapas.Text = "0"; }
            if (lvlValorCostoPlatinasChapas.Text == "***" || lvlValorCostoPlatinasChapas.Text == null) { lvlValorCostoPlatinasChapas.Text = "0"; }

            double cantidadchapas = Convert.ToDouble(lblCantidadChapas.Text);
            double costocapas = Convert.ToDouble(lvlValorCostoPlatinasChapas.Text);

            resultadoCostoChapas_Poliuretano = cantidadchapas * costocapas;
            resultadoCostoChapas_Poliuretano = Math.Round(resultadoCostoChapas_Poliuretano, 2);

            string resultadoCostoChapas_PoliuretanoS = Convert.ToString(resultadoCostoChapas_Poliuretano);

            if (resultadoCostoChapas_PoliuretanoS.Length > 7)
            {
                tctCostoChapas_Poliuretano.Text = string.Format("{0}", resultadoCostoChapas_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                tctCostoChapas_Poliuretano.Text = Convert.ToString(resultadoCostoChapas_PoliuretanoS);
            }
        }

        public void Calcular13_CostoCuerdasPorliuretano_Poliuretano()
        {
            if (txtMetrosPoliuretano_Poliuretano.Text == "" || txtMetrosPoliuretano_Poliuretano.Text == null) { txtMetrosPoliuretano_Poliuretano.Text = "0"; }
            if (lblCostoPoliuretano.Text == "" || lblCostoPoliuretano.Text == null) { lblCostoPoliuretano.Text = "0"; }

            double metrospoliuretano = Convert.ToDouble(txtMetrosPoliuretano_Poliuretano.Text);
            double costopoliuretano = Convert.ToDouble(lblCostoPoliuretano.Text);

            resultadoCostoCuerdasPoliuretano_Poliuretano = metrospoliuretano * costopoliuretano;
            resultadoCostoCuerdasPoliuretano_Poliuretano = Math.Round(resultadoCostoCuerdasPoliuretano_Poliuretano, 2);

            string resultadoCostoCuerdasPoliuretano_PoliuretanoS = Convert.ToString(resultadoCostoCuerdasPoliuretano_Poliuretano);

            if (resultadoCostoCuerdasPoliuretano_PoliuretanoS.Length > 7)
            {
                txtCostoCuerdasPoliuretano_Poliuretano.Text = string.Format("{0}", resultadoCostoCuerdasPoliuretano_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtCostoCuerdasPoliuretano_Poliuretano.Text = Convert.ToString(resultadoCostoCuerdasPoliuretano_PoliuretanoS);
            }
        }

        public void Calcular14_CostoTraslape_Poliuretano()
        {
            if (txtPesoPoliuretanoTraslape_Poliuretano.Text == "" || txtPesoPoliuretanoTraslape_Poliuretano.Text == null) { txtPesoPoliuretanoTraslape_Poliuretano.Text = "0"; }
            if (lblValorCostoTraslape_Poliuretano.Text == "***" || lblValorCostoTraslape_Poliuretano.Text == null) { lblValorCostoTraslape_Poliuretano.Text = "0"; }

            double pesopoliuretanotraslape = Convert.ToDouble(txtPesoPoliuretanoTraslape_Poliuretano.Text);
            double costotraslape = Convert.ToDouble(lblValorCostoTraslape_Poliuretano.Text);

            resultadoCostoPoliuretanoTraslape_Poliuretano = pesopoliuretanotraslape * costotraslape;
            resultadoCostoPoliuretanoTraslape_Poliuretano = Math.Round(resultadoCostoPoliuretanoTraslape_Poliuretano, 2);

            string resultadoCostoPoliuretanoTraslape_PoliuretanoS = Convert.ToString(resultadoCostoPoliuretanoTraslape_Poliuretano);

            if (resultadoCostoPoliuretanoTraslape_PoliuretanoS.Length > 7)
            {
                txtCostoPoliuretanoTraslape_Poliuretano.Text = string.Format("{0}", resultadoCostoPoliuretanoTraslape_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtCostoPoliuretanoTraslape_Poliuretano.Text = Convert.ToString(resultadoCostoPoliuretanoTraslape_PoliuretanoS);
            }
        }

        public void Calcular15_CostosHoraHombre_Poliuretano()
        {
            double costohrahombre = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[9].Value.ToString());


            costohrahombre = Math.Round(costohrahombre, 2);
            string costohrahombreS = Convert.ToString(costohrahombre);

            txtCostoHoraHombre_Poliuretano.Text = costohrahombreS;
        }

        public void Calcular16_CostoCIF_Poliuretano()
        {
            if (txtCostoVarilla_Alambre.Text == "" || txtCostoVarilla_Alambre.Text == null) { txtCostoVarilla_Alambre.Text = "0"; }
            if (txtCostoAlambre_Alambre.Text == "" || txtCostoAlambre_Alambre.Text == null) { txtCostoAlambre_Alambre.Text = "0"; }
            if (txtCostoDiscos_Alambre.Text == "" || txtCostoDiscos_Alambre.Text == null) { txtCostoDiscos_Alambre.Text = "0"; }
            if (tctCostoChapas_Alambre.Text == "" || tctCostoChapas_Alambre.Text == null) { tctCostoChapas_Alambre.Text = "0"; }
            if (txtCostoCuerdasPoliuretano_Alambre.Text == "" || txtCostoCuerdasPoliuretano_Alambre.Text == null) { txtCostoCuerdasPoliuretano_Alambre.Text = "0"; }
            if (txtCostoHoraHombre_Alambre.Text == "" || txtCostoHoraHombre_Alambre.Text == null) { txtCostoHoraHombre_Alambre.Text = "0"; }
            if (txtCostoPoliuretanoTraslape_Poliuretano.Text == "" || txtCostoPoliuretanoTraslape_Poliuretano.Text == null) { txtCostoPoliuretanoTraslape_Poliuretano.Text = "0"; }

            double costovarillas = Convert.ToDouble(txtCostoVarilla_Poliuretano.Text);
            double costoalambre = Convert.ToDouble(txtCostoAlambre_Poliuretano.Text);
            double costodiscos = Convert.ToDouble(txtCostoDiscos_Poliretano.Text);
            double costochapas = Convert.ToDouble(tctCostoChapas_Poliuretano.Text);
            double costocuerdaspoliuretano = Convert.ToDouble(txtCostoCuerdasPoliuretano_Poliuretano.Text);
            double costotraslape = Convert.ToDouble(txtCostoPoliuretanoTraslape_Poliuretano.Text);
            double costohorahomre = Convert.ToDouble(txtCostoHoraHombre_Poliuretano.Text);
            double porcentanjeCIF = Convert.ToDouble(lblPorcentajeCIF_Poliuretano.Text);

            resultadoCostoCIF_Poliuretano = (costovarillas + costoalambre + costodiscos + costochapas + costocuerdaspoliuretano + costotraslape + costohorahomre) * porcentanjeCIF;
            resultadoCostoCIF_Poliuretano = Math.Round(resultadoCostoCIF_Poliuretano, 2);

            string resultadoCostoCIF_PoliuretanoS = Convert.ToString(resultadoCostoCIF_Poliuretano);

            if (resultadoCostoCIF_PoliuretanoS.Length > 7)
            {
                txtCostoIndirectoFabricacion_Poliuretano.Text = string.Format("{0}", resultadoCostoCIF_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtCostoIndirectoFabricacion_Poliuretano.Text = Convert.ToString(resultadoCostoCIF_PoliuretanoS);
            }
        }

        public void Calcular16_CostoTotal_Poliuretano()
        {
            if (txtCostoVarilla_Alambre.Text == "" || txtCostoVarilla_Alambre.Text == null) { txtCostoVarilla_Alambre.Text = "0"; }
            if (txtCostoAlambre_Alambre.Text == "" || txtCostoAlambre_Alambre.Text == null) { txtCostoAlambre_Alambre.Text = "0"; }
            if (txtCostoDiscos_Alambre.Text == "" || txtCostoDiscos_Alambre.Text == null) { txtCostoDiscos_Alambre.Text = "0"; }
            if (tctCostoChapas_Alambre.Text == "" || tctCostoChapas_Alambre.Text == null) { tctCostoChapas_Alambre.Text = "0"; }
            if (txtCostoCuerdasPoliuretano_Alambre.Text == "" || txtCostoCuerdasPoliuretano_Alambre.Text == null) { txtCostoCuerdasPoliuretano_Alambre.Text = "0"; }
            if (txtCostoHoraHombre_Alambre.Text == "" || txtCostoHoraHombre_Alambre.Text == null) { txtCostoHoraHombre_Alambre.Text = "0"; }
            if (txtCostoPoliuretanoTraslape_Poliuretano.Text == "" || txtCostoPoliuretanoTraslape_Poliuretano.Text == null) { txtCostoPoliuretanoTraslape_Poliuretano.Text = "0"; }
            if (txtCostoIndirectoFabricacion_Alabre.Text == "" || txtCostoIndirectoFabricacion_Alabre.Text == null) { txtCostoIndirectoFabricacion_Alabre.Text = "0"; }

            double costovarillas = Convert.ToDouble(txtCostoVarilla_Poliuretano.Text);
            double costoalambre = Convert.ToDouble(txtCostoAlambre_Poliuretano.Text);
            double costodiscos = Convert.ToDouble(txtCostoDiscos_Poliretano.Text);
            double costochapas = Convert.ToDouble(tctCostoChapas_Poliuretano.Text);
            double costocuerdaspoliuretano = Convert.ToDouble(txtCostoCuerdasPoliuretano_Poliuretano.Text);
            double costotraslape = Convert.ToDouble(txtCostoPoliuretanoTraslape_Poliuretano.Text);
            double costohorahomre = Convert.ToDouble(txtCostoHoraHombre_Poliuretano.Text);
            double costoindirectos = Convert.ToDouble(txtCostoIndirectoFabricacion_Poliuretano.Text);

            resultadoCostoTotal_Poliuretano = costovarillas + costoalambre + costodiscos + costochapas + costocuerdaspoliuretano + costotraslape  + costohorahomre + costoindirectos;
            resultadoCostoTotal_Poliuretano = Math.Round(resultadoCostoTotal_Poliuretano, 2);

            string resultadoCostoTotal_PoliuretanoS = Convert.ToString(resultadoCostoTotal_Poliuretano);

            if (resultadoCostoTotal_PoliuretanoS.Length > 7)
            {
                txtCostoProduccion_Poliuretano.Text = string.Format("{0}", resultadoCostoTotal_PoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtCostoProduccion_Poliuretano.Text = Convert.ToString(resultadoCostoTotal_PoliuretanoS);
            }
        }

        //VALIDACIONES---------------------------------------------------
        private void txtCantidad_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtSpa_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtFl_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtL_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtNumeroCuerdas_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void btnLimpiar_Click(object sender, EventArgs e)
        {
            txtCantidad.Text = "0";
            txtSpa.Text = "0";
            txtFl.Text = "0";
            txtL.Text = "0";
            txtNumeroCuerdas.Text = "0";
            txtCostoIndirectoFabricacion_Alabre.Text = datalistadoCostosIndirecto.SelectedCells[1].Value.ToString();
            txtCostoIndirectoFabricacion_Poliuretano.Text = datalistadoCostosIndirecto.SelectedCells[1].Value.ToString();
        }
    }
}
