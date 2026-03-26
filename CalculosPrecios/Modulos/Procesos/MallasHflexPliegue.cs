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
    public partial class dataListadoPliegues : Form
    {
        //VARIABLES
        double precioPlatinasChapas = 0;

        double resultadoSpa = 0;
        decimal resultadoNumeroPartesVarillas = 0;
        double resultadoCharVarillas26 = 0;
        double resultadoCharBocinas = 0;
        double resultadoCharCintillos = 0;
        double resultadoMetrosPoliuretano = 0;
        double resultadoPesoPoliuretano = 0;
        double resultadoPesoPoliuretanoMasTraslape = 0;
        double resultadoNumeroVarillas = 0;
        double resultadoPesoAlambre = 0;
        double resultadoCostoAcero = 0;
        double resultadoCostoVarilla26 = 0;
        double resultadoTubo38x7 = 0;
        double resultadoCintilloBlanco = 0;
        double resultadoCosteChapas = 0;
        double resultadoCostoDisco = 0;
        double resultadoCostoPoliuretano = 0;
        double resultadoCostoPoliuretanoTras = 0;
        double resultadoCostosIndirectosFabricacion = 0;
        double resultadoCostosFinales = 0;

        public dataListadoPliegues()
        {
            InitializeComponent();
        }

        private void MallasHflexPliegue_Load(object sender, EventArgs e)
        {
            CargarDiaAlambre();
            CargarCkPliegues();
            //CargarFlDatoQuiebre();
            CargarRangoBocinaCintillosFl();
            CargarRangoPreciosFl();
            CargarValorMetrosPoliuretano();
            CargarValorCharDiscos();
            CargarValorCharVarilla26();
            CargarValorPesoPoliuretanoMasTraslape();
            CargarValorPesoDiametro();
            CargarValorCostoVarilla26();
            CargarValorCostoTuboDiametro38x7();
            Calcular14_CostoBocinas();
            CargarValorCostoCintilloBlanco();
            CargarValorCantidadChapas();
            CargarValorCostoDiscos();
            CargarValorCostoPoliuretano();
            CargarValorCostoPoliuretanoTraslape();
            CargarValorCostoIndirectosFabricacion();

            cboAplicaPliegues.SelectedIndex = 0;
            cboTraslapePoliuretano.SelectedIndex = 0;
        }

        //CARGAR COMBOS - PRINCIPALES-----------------------------------------------------------------------------------
        public void CargarDiaAlambre()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroAlambre, Descripcion, Peso, SegundoXmetroEncabezado,DescripcionEs FROM MallasTermofundidasHflex_DiametroAlambre WHERE Estado = 1 ORDER BY (CASE WHEN ISNUMERIC(Descripcion) = 1 THEN CAST(Descripcion AS DECIMAL) END)", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiaAlambre.DisplayMember = "Descripcion";
            cboDiaAlambre.ValueMember = "IdDiametroAlambre";
            DataRow row = dt.Rows[0];
            lblValorPesoPoliuretano.Text = System.Convert.ToString(row["Peso"]);
            lblSegundoXMetro.Text = System.Convert.ToString(row["SegundoXmetroEncabezado"]);
            lblDescripcionEspecificaDiaAlambre.Text = System.Convert.ToString(row["DescripcionEs"]);
            cboDiaAlambre.DataSource = dt;
        }

        private void cboDiaAlambre_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroAlambre, Descripcion, Peso, SegundoXmetroEncabezado,DescripcionEs FROM MallasTermofundidasHflex_DiametroAlambre WHERE Estado = 1 AND IdDiametroAlambre = @id", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboDiaAlambre.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                lblValorPesoPoliuretano.Text = System.Convert.ToString(row["Peso"]);
                lblSegundoXMetro.Text = System.Convert.ToString(row["SegundoXmetroEncabezado"]);
                lblDescripcionEspecificaDiaAlambre.Text = System.Convert.ToString(row["DescripcionEs"]);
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
            da = new SqlDataAdapter("SELECT IdPliegues, SiDescripcion, NoDescripcion FROM MallasTermofundidasHflex_Pliegues WHERE Estado = 1 AND IdPliegues = (SELECT MAX(IdPliegues) FROM MallasTermofundidasHflex_Pliegues)", con);
            da.Fill(dt);
            datalistadoMallasTermofundidasHflexPliegues.DataSource = dt;
            con.Close();
        }

        //public void CargarFlDatoQuiebre()
        //{
        //    DataTable dt = new DataTable();
        //    SqlDataAdapter da;
        //    SqlConnection con = new SqlConnection();
        //    con.ConnectionString = Conexion.conexion;
        //    con.Open();
        //    da = new SqlDataAdapter("SELECT IdNumeroQuiebre, Descripcion FROM MallasTermofundidasHflex_FLDatoQuiebre WHERE Estado = 1 AND IdNumeroQuiebre = (SELECT MAX(IdNumeroQuiebre) FROM MallasTermofundidasHflex_FLDatoQuiebre)", con);
        //    da.Fill(dt);
        //    datalistadoFlDatoQuiebre.DataSource = dt;
        //    con.Close();
        //}

        //TRAER SEGUN EL VALOR INGRESADO LA BOCINA X CUERDAS
        //public void CargarValorBocinaXCuerdasMax()
        //{
        //    DataTable dt = new DataTable();
        //    SqlDataAdapter da;
        //    SqlConnection con = new SqlConnection();
        //    con.ConnectionString = Conexion.conexion;
        //    con.Open();
        //    da = new SqlDataAdapter("SELECT IdBocinaXCuerdas, Descripcion FROM MallasTermofundidosHflex_FlValorBocinaXCuerdas WHERE Estado = 1 AND IdBocinaXCuerdas = (SELECT MAX(IdBocinaXCuerdas) FROM MallasTermofundidosHflex_FlValorBocinaXCuerdas)", con);
        //    da.Fill(dt);
        //    datalistadoBocinaXCuerdas.DataSource = dt;
        //    con.Close();
        //}

        //public void CargarValorBocinaXCuerdasMin()
        //{
        //    DataTable dt = new DataTable();
        //    SqlDataAdapter da;
        //    SqlConnection con = new SqlConnection();
        //    con.ConnectionString = Conexion.conexion;
        //    con.Open();
        //    da = new SqlDataAdapter("SELECT IdBocinaXCuerdas, Descripcion FROM MallasTermofundidosHflex_FlValorBocinaXCuerdas WHERE Estado = 1 AND IdBocinaXCuerdas = (SELECT MIN(IdBocinaXCuerdas) FROM MallasTermofundidosHflex_FlValorBocinaXCuerdas)", con);
        //    da.Fill(dt);
        //    datalistadoBocinaXCuerdas.DataSource = dt;
        //    con.Close();
        //}

        //TRAER SEGUN EL VALOR INGRESADO EL NUMERO DE CINTILLOS
        //public void CargarValorNumeroCintillosMax()
        //{
        //    DataTable dt = new DataTable();
        //    SqlDataAdapter da;
        //    SqlConnection con = new SqlConnection();
        //    con.ConnectionString = Conexion.conexion;
        //    con.Open();
        //    da = new SqlDataAdapter("SELECT IdNumeroCintillos, Descripcion FROM MallasTermofundidosHflex_FlNumeroCintillos WHERE Estado = 1 AND IdNumeroCintillos = (SELECT MAX(IdNumeroCintillos) FROM MallasTermofundidosHflex_FlNumeroCintillos)", con);
        //    da.Fill(dt);
        //    datalistadoNumeroCintillos.DataSource = dt;
        //    con.Close();
        //}

        //public void CargarValorNumeroCintillosMin()
        //{
        //    DataTable dt = new DataTable();
        //    SqlDataAdapter da;
        //    SqlConnection con = new SqlConnection();
        //    con.ConnectionString = Conexion.conexion;
        //    con.Open();
        //    da = new SqlDataAdapter("SELECT IdNumeroCintillos, Descripcion FROM MallasTermofundidosHflex_FlNumeroCintillos WHERE Estado = 1 AND IdNumeroCintillos = (SELECT MIN(IdNumeroCintillos) FROM MallasTermofundidosHflex_FlNumeroCintillos)", con);
        //    da.Fill(dt);
        //    datalistadoNumeroCintillos.DataSource = dt;
        //    con.Close();
        //}
        //--
        public void CargarRangoBocinaCintillosFl()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdBocinasCintillos, RangoInicial, RangoFinal, Bocina, Cintillos FROM MallasTermofundidasHflex_RangoBocinasCintillosFl WHERE Estado = 1", con);
            da.Fill(dt);
            datalistadoRangoBocinasCintillos.DataSource = dt;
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

        public void CargarValorMetrosPoliuretano()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdValorMetrosPoliuretano, Descripcion FROM MallasTermofundidasHflex_ValorMetrosPoliuretano WHERE Estado = 1 AND IdValorMetrosPoliuretano = (SELECT MAX(IdValorMetrosPoliuretano) FROM MallasTermofundidasHflex_ValorMetrosPoliuretano)", con);
            da.Fill(dt);
            datalistadometrospoliuretano.DataSource = dt;
            con.Close();
        }

        public void CargarValorCharDiscos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdDiscos, Descripcion FROM MallasTermofundidasHflex_CharDiscos WHERE Estado = 1 AND IdDiscos = (SELECT MAX(IdDiscos) FROM MallasTermofundidasHflex_CharDiscos)", con);
            da.Fill(dt);
            datalistadoCharDiscos.DataSource = dt;
            con.Close();

            txtCharDiscos.Text = datalistadoCharDiscos.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCharVarilla26()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdVarilla26, Descripcion FROM MallasTermofundidasHflex_ValorVarilla26 WHERE Estado = 1 AND IdVarilla26 = (SELECT MAX(IdVarilla26) FROM MallasTermofundidasHflex_ValorVarilla26)", con);
            da.Fill(dt);
            datalistadoCharVarilla26.DataSource = dt;
            con.Close();
        }

        public void CargarValoresRecursosDiametrosAlambreMedidaVarillas(int iddiametro)
        {
            datalistadoRecursoDiametroAlambreMedidaVrillaVisible.Rows.Clear();

            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarRecursosSegunDiametroAlambre", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@iddiametro", iddiametro);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoRecursoDiametroAlambreMedidaVrilla.DataSource = dt;
            con.Close();

            foreach (DataGridViewRow row in datalistadoRecursoDiametroAlambreMedidaVrilla.Rows)
            {
                string valor = row.Cells[0].Value.ToString();
                string valor2 = row.Cells[2].Value.ToString();

                datalistadoRecursoDiametroAlambreMedidaVrillaVisible.Rows.Add(new[] { valor, valor2 });
            }

            foreach (DataGridViewRow row in datalistadoRecursoDiametroAlambreMedidaVrillaVisible.Rows)
            {
                if (txtResultadoSpa.Text == "" || txtResultadoSpa.Text == null) { txtResultadoSpa.Text = "0"; }
                double spa = Convert.ToDouble(txtResultadoSpa.Text);

                double valor1 = Convert.ToDouble(row.Cells[0].Value.ToString());

                if (valor1 == 0 || spa == 0)
                {
                    row.Cells[2].Value = 0;
                }
                else
                {
                    double resultadoPartesVarillas = valor1 / spa;
                    resultadoPartesVarillas = Math.Floor(resultadoPartesVarillas);

                    row.Cells[2].Value = resultadoPartesVarillas;
                }
            }

            double? resultado = 0;
            double? valor1_ = 0;
            double? valor2_ = 0;

            foreach (DataGridViewRow row in datalistadoRecursoDiametroAlambreMedidaVrillaVisible.Rows)
            {
                double? partescintillos = Convert.ToDouble(row.Cells[2].Value?.ToString());
                double? valor2 = Convert.ToDouble(row.Cells[1].Value?.ToString());
                double? valor = Convert.ToDouble(row.Cells[0].Value?.ToString());

                if (partescintillos == 0 || partescintillos == null)
                {
                    lblPartesVarillaDia.Text = "NO APLICA";
                    lblMedidaUtilizarVarilla.Text = "NO APLICA";
                    lblPesoDia.Text = datalistadoRecursoDiametroAlambreMedidaVrilla.SelectedCells[1].Value.ToString();
                    lblCostoVarilla.Text = Convert.ToString(valor2);
                }
                else
                {
                    if (resultado < partescintillos)
                    {
                        resultado = partescintillos;
                        valor1_ = valor;
                        valor2_ = valor2;
                    }

                    lblPesoDia.Text = "NO APLICA";
                    lblPartesVarillaDia.Text = Convert.ToString(resultado);
                    lblMedidaUtilizarVarilla.Text = Convert.ToString(valor1_);
                    lblCostoVarilla.Text = Convert.ToString(valor2_);
                }
            }
        }

        public void CargarValorPesoPoliuretanoMasTraslape()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdPesoPoliuretanoMasTraslape, Descripcion FROM MallasTermofundidasHflex_PesoPoliuretanoMasTraslape WHERE Estado = 1 AND IdPesoPoliuretanoMasTraslape = (SELECT MAX(IdPesoPoliuretanoMasTraslape) FROM MallasTermofundidasHflex_PesoPoliuretanoMasTraslape)", con);
            da.Fill(dt);
            datalistadoPesoPoliuretanoMasTraslape.DataSource = dt;
            con.Close();
        }

        public void CargarValorPesoDiametro()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdPesoAlambre, Descripcion FROM MallasTermofundidasHflex_PesoAlambre WHERE Estado = 1 AND IdPesoAlambre = (SELECT MAX(IdPesoAlambre) FROM MallasTermofundidasHflex_PesoAlambre)", con);
            da.Fill(dt);
            datalistadoPesoDiametro.DataSource = dt;
            con.Close();
        }

        public void CargarValorCostoVarilla26()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoVarilla26Etc, Descripcion FROM MallasTermofundidasHflex_CostoVarilla26 WHERE Estado = 1 AND IdCostoVarilla26Etc = (SELECT MAX(IdCostoVarilla26Etc) FROM MallasTermofundidasHflex_CostoVarilla26)", con);
            da.Fill(dt);
            datalistadoCostoVarilla26.DataSource = dt;
            con.Close();

            lblCostoVarilla26.Text = datalistadoCostoVarilla26.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCostoTuboDiametro38x7()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoTuboDiametro38x7, Descripcion FROM MallasTermofundidasHflex_CostoTuboDiametro38x7 WHERE Estado = 1 AND IdCostoTuboDiametro38x7 = (SELECT MAX(IdCostoTuboDiametro38x7) FROM MallasTermofundidasHflex_CostoTuboDiametro38x7)", con);
            da.Fill(dt);
            datalistadoCostoTuboDiametro38x7.DataSource = dt;
            con.Close();

            lblCostoTubo38x7.Text = datalistadoCostoTuboDiametro38x7.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCostoCintilloBlanco()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoCintilloBlanco, Descripcion FROM MallasTermofundidasHflex_CostoCintilloBlanco WHERE Estado = 1 AND IdCostoCintilloBlanco = (SELECT MAX(IdCostoCintilloBlanco) FROM MallasTermofundidasHflex_CostoCintilloBlanco)", con);
            da.Fill(dt);
            datalistadoCostoCintillosBlanco.DataSource = dt;
            con.Close();

            lblCostoCintilloBlanco.Text = datalistadoCostoCintillosBlanco.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCantidadChapas()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCantidadChapas, Descripcion FROM MallasTermofundidasHflex_CantidadChapas WHERE Estado = 1 AND IdCantidadChapas = (SELECT MAX(IdCantidadChapas) FROM MallasTermofundidasHflex_CantidadChapas)", con);
            da.Fill(dt);
            datalistadoCantidadChapas.DataSource = dt;
            con.Close();

            lblCantidadChapas.Text = datalistadoCantidadChapas.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCostoDiscos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoDiscos, Descripcion FROM MallasTermofundidasHflex_CostoDiscos WHERE Estado = 1 AND IdCostoDiscos = (SELECT MAX(IdCostoDiscos) FROM MallasTermofundidasHflex_CostoDiscos)", con);
            da.Fill(dt);
            datalistadoCostoDiscos.DataSource = dt;
            con.Close();

            lblCostoDiscos.Text = datalistadoCostoDiscos.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCostoPoliuretano()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoPoliuretano85, Descripcion FROM MallasTermofundidasHflex_CostoPoliuretano85 WHERE Estado = 1 AND IdCostoPoliuretano85 = (SELECT MAX(IdCostoPoliuretano85) FROM MallasTermofundidasHflex_CostoPoliuretano85)", con);
            da.Fill(dt);
            datalistadoCostoPoliuretano.DataSource = dt;
            con.Close();

            lblCostoPoliuretano.Text = datalistadoCostoPoliuretano.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCostoPoliuretanoTraslape()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoPoliuretanoTraslape, Descripcion FROM MallasTermofundidasHflex_CostoPoliuretanoTraslape WHERE Estado = 1 AND IdCostoPoliuretanoTraslape = (SELECT MAX(IdCostoPoliuretanoTraslape) FROM MallasTermofundidasHflex_CostoPoliuretanoTraslape)", con);
            da.Fill(dt);
            datalistadocostopoliuretanotraslape.DataSource = dt;
            con.Close();

            lblCostoPoliuretanoTraslape.Text = datalistadocostopoliuretanotraslape.SelectedCells[1].Value.ToString();
        }

        public void CargarListadoCuerdasFundicionLimpieza(int cantidad)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("MallasTermofundidasHflex_BuscarFundicionLimpieza", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@cantidad", cantidad);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoNumeroCuerdasDatos.DataSource = dt;
            con.Close();
        }

        public void CargarTablaCalculosHorasHombre(int iddiametro)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarTablaCalculosHorasHombre", con);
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
                string valor3 = "";
                string valor4 = row.Cells[4].Value.ToString();
                string valor5 = row.Cells[5].Value.ToString();
                string valor6 = "";
                string valor7 = row.Cells[7].Value.ToString();
                string valor8 = row.Cells[8].Value.ToString();
                string valor9 = row.Cells[9].Value.ToString();
                string valor10 = "";

                if (valor2 == "NO")
                {
                    valor2 = "0";
                }
                else
                {
                    if (txtCantidadCotizar.Text == "" || txtCantidadCotizar.Text == null) { txtCantidadCotizar.Text = "0"; }

                    double cantidad = Convert.ToDouble(txtCantidadCotizar.Text);

                    valor2 = Convert.ToString(Convert.ToDouble(valor2) / cantidad);
                }

                if (valor2 != "0")
                {
                    CargarDiversosCostosSegunConcepto("ENCABEZADO");

                    if (lblSegundoXMetro.Text == "" || lblSegundoXMetro.Text == null) { lblSegundoXMetro.Text = "0"; }
                    if (txtResultadoSpa.Text == "" || txtResultadoSpa.Text == null) { txtResultadoSpa.Text = "0"; }
                    if (txtNumeroVarillas.Text == "" || txtNumeroVarillas.Text == null) { txtNumeroVarillas.Text = "0"; }
                    if (txtNumeroVarillas2.Text == "" || txtNumeroVarillas2.Text == null) { txtNumeroVarillas2.Text = "0"; }
                    if (txtPesoAlambre.Text == "" || txtPesoAlambre.Text == null) { txtPesoAlambre.Text = "0"; }

                    double segundoxmetro = Convert.ToDouble(lblSegundoXMetro.Text);
                    double resultadospa = Convert.ToDouble(txtResultadoSpa.Text);
                    double numerovarillasOpesopoliuretano = 0;

                    if (lblPesoDia.Text == "NO APLICA")
                    {
                        numerovarillasOpesopoliuretano = Convert.ToDouble(txtNumeroVarillas.Text);
                    }
                    else
                    {
                        numerovarillasOpesopoliuretano = Convert.ToDouble(txtNumeroVarillas2.Text);
                    }

                    double resultado = segundoxmetro * (resultadospa / 1000) * numerovarillasOpesopoliuretano;

                    valor3 = Convert.ToString(resultado);
                }
                else
                {
                    valor3 = "0";
                }

                if (valor4 == "NO")
                {
                    valor4 = "0";
                }

                if (valor5 == "NO")
                {
                    valor5 = "0";
                }

                if (valor6 == "NO")
                {
                    valor6 = "0";
                }
                else
                {
                    valor6 = lblFundicionNumeroCuerdas.Text;
                }

                if (valor7 == "NO")
                {
                    valor7 = "0";
                }

                if (valor8 == "NO")
                {
                    valor8 = "0";
                }

                if (valor9 == "NO")
                {
                    valor9 = "0";
                }

                if (valor10 == "NO")
                {
                    valor10 = "0";
                }
                else
                {
                    valor10 = lblLimpiezaNumeroCuerdas.Text;
                }

                //CALCULO FINAL
                CargarDiversosCostosSegunConcepto("CALIBRAR ENCABEZADO");
                double costo1r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                double valor1r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                CargarDiversosCostosSegunConcepto("ENCABEZADO");
                double costo2r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                double valor2r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                CargarDiversosCostosSegunConcepto("CORTE DE VARILLA");
                double costo3r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                double valor3r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                CargarDiversosCostosSegunConcepto("PRENSADO DE BOCINA");
                double costo4r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                double valor4r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                CargarDiversosCostosSegunConcepto("FUNDICION");
                double costo5r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                double valor5r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                CargarDiversosCostosSegunConcepto("CORTE DE MALLA");
                double costo6r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                double valor6r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                CargarDiversosCostosSegunConcepto("FUNDICION DE TRASLAPE");
                double costo7r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                double valor7r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                CargarDiversosCostosSegunConcepto("PLEGADO");
                double costo8r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                double valor8r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                CargarDiversosCostosSegunConcepto("LIMPIEZA");
                double costo9r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                double valor9r = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                datalistadotablaCalculosorasHombreVisivle.Rows.Add(new[] { valor2, valor3, valor4, valor5, valor6, valor7, valor8, valor9, valor10 });

                double valorTablaClaculos1 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[0].Value.ToString());
                double valorTablaClaculos2 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[1].Value.ToString());
                double valorTablaClaculos3 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[2].Value.ToString());
                double valorTablaClaculos4 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[3].Value.ToString());
                double valorTablaClaculos5 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[4].Value.ToString());
                double valorTablaClaculos6 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[5].Value.ToString());
                double valorTablaClaculos7 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[6].Value.ToString());
                double valorTablaClaculos8 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[7].Value.ToString());
                double valorTablaClaculos9 = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[8].Value.ToString());

                double resultadofinal = 0;
                if (cboTraslapePoliuretano.Text == "SI")
                {
                    resultadofinal = costo1r * valor1r * valorTablaClaculos1 + costo2r * valor2r * valorTablaClaculos2 + costo3r * valor3r * valorTablaClaculos3 + costo4r * valor4r * valorTablaClaculos4 + costo5r * valor5r * valorTablaClaculos5 + costo6r * valor6r * valorTablaClaculos6 + costo7r * valor7r * valorTablaClaculos7 + costo8r * valor8r * valorTablaClaculos8 + costo9r * valor9r * valorTablaClaculos9;
                }
                else
                {
                    resultadofinal = costo1r * valor1r * valorTablaClaculos1 + costo2r * valor2r * valorTablaClaculos2 + costo3r * valor3r * valorTablaClaculos3 + costo4r * valor4r * valorTablaClaculos4 + costo5r * valor5r * valorTablaClaculos5 + costo6r * valor6r * valorTablaClaculos6 + costo8r * valor8r * valorTablaClaculos8;
                }

                string resultadofinalS = Convert.ToString(resultadofinal);

                datalistadotablaCalculosorasHombreVisivle.Rows.Clear();

                datalistadotablaCalculosorasHombreVisivle.Rows.Add(new[] { valor2, valor3, valor4, valor5, valor6, valor7, valor8, valor9, valor10, resultadofinalS });
            }
        }

        public void CargarDiversosCostosSegunConcepto(string concepto)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarValoresSegunConcepto", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@concepto", concepto);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoCostosDiversos.DataSource = dt;
            con.Close();
        }

        public void CargarValorCostoIndirectosFabricacion()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostosIndirectos, Descripcion FROM MallasTermofundidasHflex_CostosIndirectosFabricacion WHERE Estado = 1 AND IdCostosIndirectos = (SELECT MAX(IdCostosIndirectos) FROM MallasTermofundidasHflex_CostosIndirectosFabricacion)", con);
            da.Fill(dt);
            datalistadoCostoIndirectosFabricacion.DataSource = dt;
            con.Close();

            lblPorcentajeCostosIndirectos.Text = datalistadoCostoIndirectosFabricacion.SelectedCells[1].Value.ToString();
        }

        //------------------------------------------------------------------------------------

        //VALIDACIONES DE DIFERENTES CAMPOS ----------------------------------------------
        private void cboAplicaPliegues_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboAplicaPliegues.Text == "SI")
            {
                lblValorPliegues.Text = datalistadoMallasTermofundidasHflexPliegues.SelectedCells[1].Value.ToString();
            }
            else
            {
                lblValorPliegues.Text = datalistadoMallasTermofundidasHflexPliegues.SelectedCells[2].Value.ToString();
            }

            Calcular1_Spa();
        }

        private void txtFl_TextChanged(object sender, EventArgs e)
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }

            //double datofl = Convert.ToDouble(txtFl.Text);
            //double datoquiebre = Convert.ToDouble(datalistadoFlDatoQuiebre.SelectedCells[1].Value.ToString());

            //if (datofl > 1590)
            //{
            //    MessageBox.Show("El ancho maximo de la mesa es 1590mm", "Validación del sistema", MessageBoxButtons.OK);
            //    txtFl.Text = "0";
            //}
            //else
            //{
            //    if (datofl <= datoquiebre)
            //    {
            //        CargarValorBocinaXCuerdasMin();
            //        CargarValorNumeroCintillosMin();
            //        lblBocinaXCuerdas.Text = datalistadoBocinaXCuerdas.SelectedCells[1].Value.ToString();
            //        lblNuemroCintillos.Text = datalistadoNumeroCintillos.SelectedCells[1].Value.ToString();
            //    }
            //    else
            //    {
            //        CargarValorBocinaXCuerdasMax();
            //        CargarValorNumeroCintillosMax();
            //        lblBocinaXCuerdas.Text = datalistadoBocinaXCuerdas.SelectedCells[1].Value.ToString();
            //        lblNuemroCintillos.Text = datalistadoNumeroCintillos.SelectedCells[1].Value.ToString();
            //    }
            //}
            foreach (DataGridViewRow row in datalistadoRangoBocinasCintillos.Rows)
            {
                double fl = Convert.ToDouble(txtFl.Text);

                double flinicial = Convert.ToDouble(row.Cells[1].Value.ToString());
                double flfinal = Convert.ToDouble(row.Cells[2].Value.ToString());
                double bocina = Convert.ToDouble(row.Cells[3].Value.ToString());
                double cintillo = Convert.ToDouble(row.Cells[4].Value.ToString());

                if (fl >= flinicial && fl <= flfinal)
                {
                    lblBocinaXCuerdas.Text = Convert.ToString(bocina);
                    lblNuemroCintillos.Text = Convert.ToString(cintillo);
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
                    precioPlatinasChapas = precio;
                    lblCostePlatinasChapas.Text = Convert.ToString(precio);
                }
            }
        }

        private void cboTraslapePoliuretano_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboTraslapePoliuretano.Text == "SI")
            {
                lblL.Visible = true;
                txtL.Visible = true;
                lblAnotacionL.Visible = true;

                //--

                lblPesoPoliuretanoMasTraslape.Visible = true;
                lbAnunciolPesoPoliuretanoMasTraslape.Visible = false;
                txtPesoPoliuretanoMasTraslape.Visible = true;
                lblAnotacionPesoPoliuretanoMasTraslape.Visible = true;
            }
            else
            {
                lblL.Visible = false;
                txtL.Visible = false;
                lblAnotacionL.Visible = false;


                //--
                lblPesoPoliuretanoMasTraslape.Visible = false;
                lbAnunciolPesoPoliuretanoMasTraslape.Visible = true;
                txtPesoPoliuretanoMasTraslape.Visible = false;
                lblAnotacionPesoPoliuretanoMasTraslape.Visible = false;

                txtPoliuretanoTraslape.Text = "0";
            }
        }

        private void cboDiaAlambre_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboDiaAlambre.SelectedValue != null)
            {
                int iddiemtro = Convert.ToInt32(cboDiaAlambre.SelectedValue.ToString());
                //CargarValoresRecursosDiametrosAlambreMedidaVarillas(iddiemtro);
                //CargarTablaCalculosHorasHombre(Convert.ToInt32(cboDiaAlambre.SelectedValue.ToString()));
                //CargarValoresRecursosDiametrosAlambreMedidaVarillas(Convert.ToInt32(cboDiaAlambre.SelectedValue.ToString()));
            }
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

            CargarListadoCuerdasFundicionLimpieza(Convert.ToInt32(valorNumeroCuerdas));

            if (datalistadoNumeroCuerdasDatos.Rows.Count == 0)
            {
                CargarListadoCuerdasFundicionLimpieza(000);
            }

            lblFundicionNumeroCuerdas.Text = datalistadoNumeroCuerdasDatos.SelectedCells[1].Value.ToString();
            lblLimpiezaNumeroCuerdas.Text = datalistadoNumeroCuerdasDatos.SelectedCells[2].Value.ToString();
        }

        private void btnCalcular_Click(object sender, EventArgs e)
        {
            if (txtCantidadCotizar.Text == "")
            {
                MessageBox.Show("Falto ingresar el campo cantidad", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtSpa.Text == "")
            {
                MessageBox.Show("Falto ingresar el campo SPA", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtFl.Text == "")
            {
                MessageBox.Show("Falto ingresar el campo FL", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtAbertura.Text == "")
            {
                MessageBox.Show("Falto ingresar la abertura", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtNumeroCuerdas.Text == "")
            {
                MessageBox.Show("Falto ingresar el número de cuerdas", "Validación del sistema", MessageBoxButtons.OK);
            }

            //CALCULOS GENERALES
            Calcular1_Spa();
            CargarValoresRecursosDiametrosAlambreMedidaVarillas(Convert.ToInt32(cboDiaAlambre.SelectedValue.ToString()));
            Calcular2_NumeroVarillas();
            Calcular3_CharVarillaDe26();
            Calcular4_Bocina();
            Calcular5_Cintillos();
            //Calcular6_CharDiscos();
            Calcular7_MetrosPoliuretano();
            Calcular8_PesoPoliuretano();
            Calcular9_PesoPoliuretanoMasTraslape();
            Calcular10_NumeroVarillas2();
            Calcular11_PesoAlambre();

            //COSTOS CALCULOS
            Calcular12_CostoAcero();
            Calcular13_CostoVarilla26();
            Calcular14_CostoBocinas();
            Calcular15_CostoCintillos();
            Calcular16_CostoChapas();
            Calcular17_CostosDiscos();
            Calcular18_CostosPoliuretano();
            CargarTablaCalculosHorasHombre(Convert.ToInt32(cboDiaAlambre.SelectedValue.ToString()));
            Calcular19_CostosHoraHombre();
            Calcular20_CostosIndirectosFabricacion();
            Calcular20_CostosProduccion();
            Calcular20_CostosProduccion();
        }
        //--------------------------------------------------------------------------------

        //CALCULOS--------------------------------------------------------------------
        public void Calcular1_Spa()
        {
            if (txtSpa.Text == "" || txtSpa.Text == null) { txtSpa.Text = "0"; }
            if (lblValorPliegues.Text == "*" || lblValorPliegues.Text == null) { lblValorPliegues.Text = "0"; }

            double spa = Convert.ToDouble(txtSpa.Text);
            double valorpliegues = Convert.ToDouble(lblValorPliegues.Text);

            resultadoSpa = spa + valorpliegues;
            resultadoSpa = Math.Round(resultadoSpa, 2);

            string resultadoSpaS = Convert.ToString(resultadoSpa);

            if (resultadoSpaS.Length > 7)
            {
                txtResultadoSpa.Text = string.Format("{0}", resultadoSpaS.Substring(0, 7));
            }
            else
            {
                txtResultadoSpa.Text = Convert.ToString(resultadoSpaS);
            }
        }

        public void Calcular2_NumeroVarillas()
        {
            if (txtFl.Text == "" || txtFl.Text == null) { txtFl.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre.Text == null) { cboDiaAlambre.Text = "0"; }
            if (txtAbertura.Text == "" || txtAbertura.Text == null) { txtAbertura.Text = "0"; }
            if (lblPartesVarillaDia.Text == "*" || lblPartesVarillaDia.Text == null) { lblPartesVarillaDia.Text = "0"; }
            if (lblPesoDia.Text == "*" || lblPesoDia.Text == null) { lblPesoDia.Text = "0"; }

            decimal fl = Convert.ToDecimal(txtFl.Text);
            decimal diametroalambre = Convert.ToDecimal(cboDiaAlambre.Text);
            decimal abertura = Convert.ToDecimal(txtAbertura.Text);
            decimal valordivisor = 0;

            if (lblPartesVarillaDia.Text == "NO APLICA" || lblPartesVarillaDia.Text == "")
            {
                valordivisor = Convert.ToDecimal(lblPesoDia.Text);
            }
            else
            {
                valordivisor = Convert.ToDecimal(lblPartesVarillaDia.Text);
            }

            if (valordivisor == 0)
            {
                MessageBox.Show("El # partes de varillas retorno un 0", "Advertencia del sistema", MessageBoxButtons.OK);
            }
            else
            {
                decimal resultadoNumeroPartesVarillasPre = (fl / (diametroalambre + abertura));
                resultadoNumeroPartesVarillas = resultadoNumeroPartesVarillasPre / valordivisor;
                resultadoNumeroPartesVarillas = Math.Round(resultadoNumeroPartesVarillas);

                string resultadoNumeroPartesVarillasS = Convert.ToString(resultadoNumeroPartesVarillas);

                //if (resultadoNumeroPartesVarillasS.Length > 7)
                //{
                //    txtNumeroVarillas.Text = string.Format("{0}", resultadoNumeroPartesVarillasS.Substring(0, 7));
                //}
                //else
                //{
                txtNumeroVarillas.Text = Convert.ToString(resultadoNumeroPartesVarillasS);
                //}
            }
        }

        public void Calcular3_CharVarillaDe26()
        {
            if (txtFl.Text == "" || txtFl.Text == null) { txtFl.Text = "0"; }
            if (txtNumeroCuerdas.Text == "" || txtNumeroCuerdas.Text == null) { txtNumeroCuerdas.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double numerocuerdas = Convert.ToDouble(txtNumeroCuerdas.Text);
            double valor = Convert.ToDouble(datalistadoCharVarilla26.SelectedCells[1].Value.ToString());

            resultadoCharVarillas26 = (fl * numerocuerdas) / valor;
            resultadoCharVarillas26 = Math.Ceiling(resultadoCharVarillas26);

            string resultadoCharVarillas26S = Convert.ToString(resultadoCharVarillas26);

            if (resultadoCharVarillas26S.Length > 7)
            {
                txtVarillaDe26.Text = string.Format("{0}", resultadoCharVarillas26S.Substring(0, 7));
            }
            else
            {
                txtVarillaDe26.Text = Convert.ToString(resultadoCharVarillas26S);
            }
        }

        public void Calcular4_Bocina()
        {
            if (lblBocinaXCuerdas.Text == "*" || lblBocinaXCuerdas.Text == null) { lblBocinaXCuerdas.Text = "0"; }
            if (txtNumeroCuerdas.Text == "" || txtNumeroCuerdas.Text == null) { txtNumeroCuerdas.Text = "0"; }

            double numeroBocinacuerdas = Convert.ToDouble(lblBocinaXCuerdas.Text);
            double numerocuerdas = Convert.ToDouble(txtNumeroCuerdas.Text);

            resultadoCharBocinas = numeroBocinacuerdas * numerocuerdas;
            resultadoCharBocinas = Math.Round(resultadoCharBocinas, 0);

            string resultadoBocinasS = Convert.ToString(resultadoCharBocinas);

            if (resultadoBocinasS.Length > 7)
            {
                txtCharBocina.Text = string.Format("{0}", resultadoBocinasS.Substring(0, 7));
            }
            else
            {
                txtCharBocina.Text = Convert.ToString(resultadoBocinasS);
            }
        }

        public void Calcular5_Cintillos()
        {
            if (lblNuemroCintillos.Text == "*" || lblNuemroCintillos.Text == null) { lblNuemroCintillos.Text = "0"; }
            if (txtNumeroCuerdas.Text == "" || txtNumeroCuerdas.Text == null) { txtNumeroCuerdas.Text = "0"; }

            double nuemrocintillos = Convert.ToDouble(lblNuemroCintillos.Text);
            double nuemrocuerdas = Convert.ToDouble(txtNumeroCuerdas.Text);

            resultadoCharCintillos = nuemrocintillos * nuemrocuerdas;
            resultadoCharCintillos = Math.Round(resultadoCharCintillos, 0);

            string resultadoCharCintillosS = Convert.ToString(resultadoCharCintillos);

            if (resultadoCharCintillosS.Length > 7)
            {
                txtCharCintillos.Text = string.Format("{0}", resultadoCharCintillosS.Substring(0, 7));
            }
            else
            {
                txtCharCintillos.Text = Convert.ToString(resultadoCharCintillosS);
            }
        }

        //public void Calcular6_CharDiscos()
        //{

        //}

        public void Calcular7_MetrosPoliuretano()
        {
            if (txtFl.Text == "" || txtFl.Text == null) { txtFl.Text = "0"; }
            if (txtNumeroCuerdas.Text == "" || txtNumeroCuerdas.Text == null) { txtNumeroCuerdas.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double numerocuerdas = Convert.ToDouble(txtNumeroCuerdas.Text);
            double valormetrospoliuretano = Convert.ToDouble(datalistadometrospoliuretano.SelectedCells[1].Value.ToString());

            resultadoMetrosPoliuretano = (fl / valormetrospoliuretano) * numerocuerdas;
            resultadoMetrosPoliuretano = Math.Round(resultadoMetrosPoliuretano, 0);

            string resultadoMetrosPoliuretanoS = Convert.ToString(resultadoMetrosPoliuretano);

            if (resultadoMetrosPoliuretanoS.Length > 7)
            {
                txtMetrosPoliuretano.Text = string.Format("{0}", resultadoMetrosPoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtMetrosPoliuretano.Text = Convert.ToString(resultadoMetrosPoliuretanoS);
            }
        }

        public void Calcular8_PesoPoliuretano()
        {
            if (txtMetrosPoliuretano.Text == "" || txtMetrosPoliuretano.Text == null) { txtMetrosPoliuretano.Text = "0"; }
            if (lblValorPesoPoliuretano.Text == "*" || lblValorPesoPoliuretano.Text == null) { lblValorPesoPoliuretano.Text = "0"; }

            double metrospoliuretano = Convert.ToDouble(txtMetrosPoliuretano.Text);
            double pesodiametro = Convert.ToDouble(lblValorPesoPoliuretano.Text);

            resultadoPesoPoliuretano = metrospoliuretano * pesodiametro;
            //resultadoPesoPoliuretano = Math.Round(resultadoPesoPoliuretano, 0);

            string resultadoPesoPoliuretanoS = Convert.ToString(resultadoPesoPoliuretano);

            if (resultadoPesoPoliuretanoS.Length > 7)
            {
                txtPesoPoliuretano.Text = string.Format("{0}", resultadoPesoPoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtPesoPoliuretano.Text = Convert.ToString(resultadoPesoPoliuretanoS);
            }
        }

        public void Calcular9_PesoPoliuretanoMasTraslape()
        {
            if (txtSpa.Text == "" || txtSpa.Text == null) { txtSpa.Text = "0"; }
            if (txtL.Text == "" || txtL.Text == null) { txtL.Text = "0"; }
            if (txtFl.Text == "" || txtFl.Text == null) { txtFl.Text = "0"; }

            double spa = Convert.ToDouble(txtSpa.Text);
            double l = Convert.ToDouble(txtL.Text);
            double fl = Convert.ToDouble(txtFl.Text);
            double valorpeslotraslape = Convert.ToDouble(datalistadoPesoPoliuretanoMasTraslape.SelectedCells[1].Value.ToString());

            resultadoPesoPoliuretanoMasTraslape = spa / 1000 * ((l - fl + 30) / 1000) * 0.008 * 1550 * 1.1;
            resultadoPesoPoliuretanoMasTraslape = Math.Round(resultadoPesoPoliuretanoMasTraslape, 2);

            string resultadoPesoPoliuretanoMasTraslapeS = Convert.ToString(resultadoPesoPoliuretanoMasTraslape);

            if (resultadoPesoPoliuretanoMasTraslapeS.Length > 7)
            {
                txtPesoPoliuretanoMasTraslape.Text = string.Format("{0}", resultadoPesoPoliuretanoMasTraslapeS.Substring(0, 7));
            }
            else
            {
                txtPesoPoliuretanoMasTraslape.Text = Convert.ToString(resultadoPesoPoliuretanoMasTraslapeS);
            }
        }

        public void Calcular10_NumeroVarillas2()
        {
            if (txtFl.Text == "" || txtFl.Text == null) { txtFl.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre.Text == null) { cboDiaAlambre.Text = "0"; }
            if (txtAbertura.Text == "" || txtAbertura.Text == null) { txtAbertura.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double diametro = Convert.ToDouble(cboDiaAlambre.Text);
            double abertura = Convert.ToDouble(txtAbertura.Text);

            resultadoNumeroVarillas = fl / (diametro + abertura);
            resultadoNumeroVarillas = Math.Round(resultadoNumeroVarillas, 0);

            string resultadoNumeroVarillasS = Convert.ToString(resultadoNumeroVarillas);

            if (resultadoNumeroVarillasS.Length > 7)
            {
                txtNumeroVarillas2.Text = string.Format("{0}", resultadoNumeroVarillasS.Substring(0, 7));
            }
            else
            {
                txtNumeroVarillas2.Text = Convert.ToString(resultadoNumeroVarillasS);
            }
        }

        public void Calcular11_PesoAlambre()
        {
            if (lblPesoDia.Text == "NO APLICA" || lblPesoDia.Text == "")
            {
                lblAnuncioPesoAlambre.Visible = true;

                lblPesoAlambre.Visible = false;
                txtPesoAlambre.Visible = false;

                //--
                lblVarilla.Visible = true;
                txtNumeroVarillas.Visible = true;
                lblAnotacionVarilla.Visible = true;
                lblAnuncioVarillas.Visible = false;
            }
            else
            {
                lblAnuncioPesoAlambre.Visible = false;

                lblPesoAlambre.Visible = true;
                txtPesoAlambre.Visible = true;

                //--
                lblVarilla.Visible = false;
                txtNumeroVarillas.Visible = false;
                lblAnotacionVarilla.Visible = false;
                lblAnuncioVarillas.Visible = true;

                if (lblPesoDia.Text == "" || lblPesoDia.Text == null) { lblPesoDia.Text = "0"; }
                if (txtResultadoSpa.Text == "" || txtResultadoSpa.Text == null) { txtResultadoSpa.Text = "0"; }
                if (txtNumeroVarillas2.Text == "" || txtNumeroVarillas2.Text == null) { txtNumeroVarillas2.Text = "0"; }

                double valorPesoDiametro = Convert.ToDouble(lblPesoDia.Text);
                double resultadospa = Convert.ToDouble(txtResultadoSpa.Text);
                double numerovarillas = Convert.ToDouble(txtNumeroVarillas2.Text);
                double valor = Convert.ToDouble(datalistadoPesoDiametro.SelectedCells[1].Value.ToString());

                resultadoPesoAlambre = valorPesoDiametro * (resultadospa / valor) * numerovarillas;
                resultadoPesoAlambre = Math.Round(resultadoPesoAlambre, 0);

                string resultadoPesoAlambreS = Convert.ToString(resultadoPesoAlambre);

                if (resultadoPesoAlambreS.Length > 7)
                {
                    txtPesoAlambre.Text = string.Format("{0}", resultadoPesoAlambreS.Substring(0, 7));
                }
                else
                {
                    txtPesoAlambre.Text = Convert.ToString(resultadoPesoAlambreS);
                }
            }
        }

        public void Calcular12_CostoAcero()
        {
            if (txtNumeroVarillas.Text == "" || txtNumeroVarillas.Text == null) { txtNumeroVarillas.Text = "0"; }
            if (txtNumeroVarillas2.Text == "" || txtNumeroVarillas2.Text == null) { txtNumeroVarillas2.Text = "0"; }
            if (lblCostoVarilla.Text == "*" || lblCostoVarilla.Text == null) { lblCostoVarilla.Text = "0"; }

            double costovarillas = Convert.ToDouble(lblCostoVarilla.Text);
            double numerovarillasOnumerovarillas = 0;

            if (lblPesoDia.Text == "NO APLICA")
            {
                numerovarillasOnumerovarillas = Convert.ToDouble(txtNumeroVarillas.Text);
            }
            else
            {
                numerovarillasOnumerovarillas = Convert.ToDouble(txtPesoAlambre.Text);
            }

            resultadoCostoAcero = numerovarillasOnumerovarillas * costovarillas;
            resultadoCostoAcero = Math.Round(resultadoCostoAcero, 2);

            string resultadoCostoAceroS = Convert.ToString(resultadoCostoAcero);

            if (resultadoCostoAceroS.Length > 7)
            {
                txtCostoAcero.Text = string.Format("{0}", resultadoCostoAceroS.Substring(0, 7));
            }
            else
            {
                txtCostoAcero.Text = Convert.ToString(resultadoCostoAceroS);
            }
        }

        public void Calcular13_CostoVarilla26()
        {
            if (txtVarillaDe26.Text == "" || txtVarillaDe26.Text == null) { txtVarillaDe26.Text = "0"; }
            if (lblCostoVarilla26.Text == "*" || lblCostoVarilla26.Text == null) { lblCostoVarilla26.Text = "0"; }

            double numerovarillas26 = Convert.ToDouble(txtVarillaDe26.Text);
            double costovarillas26 = Convert.ToDouble(lblCostoVarilla26.Text);

            resultadoCostoVarilla26 = numerovarillas26 * costovarillas26;
            resultadoCostoVarilla26 = Math.Round(resultadoCostoVarilla26, 2);

            string resultadoCostoVarilla26S = Convert.ToString(resultadoCostoVarilla26);

            if (resultadoCostoVarilla26S.Length > 7)
            {
                txtCostoVarilla26.Text = string.Format("{0}", resultadoCostoVarilla26S.Substring(0, 7));
            }
            else
            {
                txtCostoVarilla26.Text = Convert.ToString(resultadoCostoVarilla26S);
            }
        }

        public void Calcular14_CostoBocinas()
        {
            if (txtCharBocina.Text == "" || txtCharBocina.Text == null) { txtCharBocina.Text = "0"; }
            if (lblCostoTubo38x7.Text == "*" || lblCostoTubo38x7.Text == null) { lblCostoTubo38x7.Text = "0"; }

            double nuemrobocina = Convert.ToDouble(txtCharBocina.Text);
            double costotubo = Convert.ToDouble(lblCostoTubo38x7.Text);

            resultadoTubo38x7 = nuemrobocina * costotubo;
            resultadoTubo38x7 = Math.Round(resultadoTubo38x7, 2);

            string resultadoTubo38x7S = Convert.ToString(resultadoTubo38x7);

            if (resultadoTubo38x7S.Length > 7)
            {
                txtCostoBocina.Text = string.Format("{0}", resultadoTubo38x7S.Substring(0, 7));
            }
            else
            {
                txtCostoBocina.Text = Convert.ToString(resultadoTubo38x7S);
            }
        }

        public void Calcular15_CostoCintillos()
        {
            if (txtCharCintillos.Text == "" || txtCharCintillos.Text == null) { txtCharCintillos.Text = "0"; }
            if (lblCostoCintilloBlanco.Text == "*" || lblCostoCintilloBlanco.Text == null) { lblCostoCintilloBlanco.Text = "0"; }

            double cintillos = Convert.ToDouble(txtCharCintillos.Text);
            double costocintillos = Convert.ToDouble(lblCostoCintilloBlanco.Text);

            resultadoCintilloBlanco = cintillos * costocintillos;
            resultadoCintilloBlanco = Math.Round(resultadoCintilloBlanco, 2);

            string resultadoCintilloBlancoS = Convert.ToString(resultadoCintilloBlanco);

            if (resultadoCintilloBlancoS.Length > 7)
            {
                txtCostoCintillos.Text = string.Format("{0}", resultadoCintilloBlancoS.Substring(0, 7));
            }
            else
            {
                txtCostoCintillos.Text = Convert.ToString(resultadoCintilloBlancoS);
            }
        }

        public void Calcular16_CostoChapas()
        {
            if (lblCantidadChapas.Text == "" || lblCantidadChapas.Text == null) { lblCantidadChapas.Text = "0"; }
            if (lblCostePlatinasChapas.Text == "*" || lblCostePlatinasChapas.Text == null) { lblCostePlatinasChapas.Text = "0"; }

            double cantidadchapas = Convert.ToDouble(lblCantidadChapas.Text);
            double costeplatinaschapas = Convert.ToDouble(lblCostePlatinasChapas.Text);

            resultadoCosteChapas = cantidadchapas * costeplatinaschapas;
            resultadoCosteChapas = Math.Round(resultadoCosteChapas, 2);

            string resultadoCosteChapasS = Convert.ToString(resultadoCosteChapas);

            if (resultadoCosteChapasS.Length > 7)
            {
                txtCostoChapas.Text = string.Format("{0}", resultadoCosteChapasS.Substring(0, 7));
            }
            else
            {
                txtCostoChapas.Text = Convert.ToString(resultadoCosteChapasS);
            }
        }

        public void Calcular17_CostosDiscos()
        {
            if (lblCostoDiscos.Text == "*" || lblCostoDiscos.Text == null) { lblCostoDiscos.Text = "0"; }
            if (txtCharDiscos.Text == "" || txtCharDiscos.Text == null) { txtCharDiscos.Text = "0"; }

            double costosdiscos = Convert.ToDouble(lblCostoDiscos.Text);
            double cantidaddiscos = Convert.ToDouble(txtCharDiscos.Text);

            resultadoCostoDisco = costosdiscos * cantidaddiscos;
            resultadoCostoDisco = Math.Round(resultadoCostoDisco, 2);

            string resultadoCostoDiscoS = Convert.ToString(resultadoCostoDisco);

            if (resultadoCostoDiscoS.Length > 7)
            {
                txtCostoDisco.Text = string.Format("{0}", resultadoCostoDiscoS.Substring(0, 7));
            }
            else
            {
                txtCostoDisco.Text = Convert.ToString(resultadoCostoDiscoS);
            }
        }

        public void Calcular18_CostosPoliuretano()
        {
            if (txtPesoPoliuretanoMasTraslape.Text == "" || txtPesoPoliuretanoMasTraslape.Text == null) { txtPesoPoliuretanoMasTraslape.Text = "0"; }
            if (txtPesoPoliuretano.Text == "" || txtPesoPoliuretano.Text == null) { txtPesoPoliuretano.Text = "0"; }
            if (lblCostoPoliuretano.Text == "*" || lblCostoPoliuretano.Text == null) { lblCostoPoliuretano.Text = "0"; }

            double costopoliuretano = Convert.ToDouble(lblCostoPoliuretano.Text);
            double costopoliuretanotras = Convert.ToDouble(lblCostoPoliuretanoTraslape.Text);
            double pesopoliuretano = Convert.ToDouble(txtPesoPoliuretano.Text);
            double pesopoliuretanotraslape = Convert.ToDouble(txtPesoPoliuretanoMasTraslape.Text);

            resultadoCostoPoliuretano = pesopoliuretano * costopoliuretano;
            resultadoCostoPoliuretano = Math.Round(resultadoCostoPoliuretano, 2);

            resultadoCostoPoliuretanoTras = costopoliuretanotras * pesopoliuretanotraslape;
            resultadoCostoPoliuretanoTras = Math.Round(resultadoCostoPoliuretanoTras, 2);

            string resultadoCostoPoliuretanoS = Convert.ToString(resultadoCostoPoliuretano);
            string resultadoCostoPoliuretanoTrasS = Convert.ToString(resultadoCostoPoliuretanoTras);

            if (resultadoCostoPoliuretanoS.Length > 7)
            {
                txtCostoPoliuretanoL.Text = string.Format("{0}", resultadoCostoPoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtCostoPoliuretanoL.Text = Convert.ToString(resultadoCostoPoliuretanoS);
            }

            if (cboTraslapePoliuretano.Text == "SI")
            {
                if (resultadoCostoPoliuretanoTrasS.Length > 7)
                {
                    txtPoliuretanoTraslape.Text = string.Format("{0}", resultadoCostoPoliuretanoTrasS.Substring(0, 7));
                }
                else
                {
                    txtPoliuretanoTraslape.Text = Convert.ToString(resultadoCostoPoliuretanoTrasS);
                }
            }
            else
            {
                txtPoliuretanoTraslape.Text = "0";
            }
        }

        public void Calcular19_CostosHoraHombre()
        {
            double costopoliuretano = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[9].Value.ToString());


            costopoliuretano = Math.Round(costopoliuretano, 2);
            string costopoliuretanoS = Convert.ToString(costopoliuretano);

            txtCostoHoraHombre.Text = costopoliuretanoS;
        }

        public void Calcular20_CostosIndirectosFabricacion()
        {
            if (txtCostoAcero.Text == "" || txtCostoAcero.Text == null) { txtCostoAcero.Text = "0"; }
            if (txtCostoVarilla26.Text == "" || txtCostoVarilla26.Text == null) { txtCostoVarilla26.Text = "0"; }
            if (txtCostoBocina.Text == "" || txtCostoBocina.Text == null) { txtCostoBocina.Text = "0"; }
            if (txtCostoCintillos.Text == "" || txtCostoCintillos.Text == null) { txtCostoCintillos.Text = "0"; }
            if (txtCostoChapas.Text == "" || txtCostoChapas.Text == null) { txtCostoChapas.Text = "0"; }
            if (txtCostoDisco.Text == "" || txtCostoDisco.Text == null) { txtCostoDisco.Text = "0"; }
            if (txtCostoPoliuretanoL.Text == "" || txtCostoPoliuretanoL.Text == null) { txtCostoPoliuretanoL.Text = "0"; }
            if (txtPoliuretanoTraslape.Text == "" || txtPoliuretanoTraslape.Text == null) { txtPoliuretanoTraslape.Text = "0"; }
            if (txtCostoHoraHombre.Text == "" || txtCostoHoraHombre.Text == null) { txtCostoHoraHombre.Text = "0"; }
            if (lblPorcentajeCostosIndirectos.Text == "" || lblPorcentajeCostosIndirectos.Text == null) { lblPorcentajeCostosIndirectos.Text = "0"; }

            double costoacero = Convert.ToDouble(txtCostoAcero.Text);
            double costovarillas26 = Convert.ToDouble(txtCostoVarilla26.Text);
            double costobocina = Convert.ToDouble(txtCostoBocina.Text);
            double costocintillos = Convert.ToDouble(txtCostoCintillos.Text);
            double costochapas = Convert.ToDouble(txtCostoChapas.Text);
            double costodiscos = Convert.ToDouble(txtCostoDisco.Text);
            double costospoliuretanol = Convert.ToDouble(txtCostoPoliuretanoL.Text);
            double costospoliuretanotras = Convert.ToDouble(txtPoliuretanoTraslape.Text);
            double costohorahombre = Convert.ToDouble(txtCostoHoraHombre.Text);
            double porcentajeCIF = Convert.ToDouble(lblPorcentajeCostosIndirectos.Text);

            resultadoCostosIndirectosFabricacion = (costoacero + costovarillas26 + costobocina + costocintillos + costochapas + costodiscos + costospoliuretanol + costospoliuretanotras + costohorahombre) * porcentajeCIF;
            resultadoCostosIndirectosFabricacion = Math.Round(resultadoCostosIndirectosFabricacion, 2);
            
            string resultadoCostosIndirectosFabricacionS = Convert.ToString(resultadoCostosIndirectosFabricacion);

            if (resultadoCostosIndirectosFabricacionS.Length > 7)
            {
                txtCostoIndirectoFabricacion.Text = string.Format("{0}", resultadoCostosIndirectosFabricacionS.Substring(0, 7));
            }
            else
            {
                txtCostoIndirectoFabricacion.Text = Convert.ToString(resultadoCostosIndirectosFabricacionS);
            }
        }

        public void Calcular20_CostosProduccion()
        {
            if (txtCostoAcero.Text == "" || txtCostoAcero.Text == null) { txtCostoAcero.Text = "0"; }
            if (txtCostoVarilla26.Text == "" || txtCostoVarilla26.Text == null) { txtCostoVarilla26.Text = "0"; }
            if (txtCostoBocina.Text == "" || txtCostoBocina.Text == null) { txtCostoBocina.Text = "0"; }
            if (txtCostoCintillos.Text == "" || txtCostoCintillos.Text == null) { txtCostoCintillos.Text = "0"; }
            if (txtCostoChapas.Text == "" || txtCostoChapas.Text == null) { txtCostoChapas.Text = "0"; }
            if (txtCostoDisco.Text == "" || txtCostoDisco.Text == null) { txtCostoDisco.Text = "0"; }
            if (txtCostoPoliuretanoL.Text == "" || txtCostoPoliuretanoL.Text == null) { txtCostoPoliuretanoL.Text = "0"; }
            if (txtPoliuretanoTraslape.Text == "" || txtPoliuretanoTraslape.Text == null) { txtPoliuretanoTraslape.Text = "0"; }
            if (txtCostoHoraHombre.Text == "" || txtCostoHoraHombre.Text == null) { txtCostoHoraHombre.Text = "0"; }
            if (txtCostoIndirectoFabricacion.Text == "" || txtCostoIndirectoFabricacion.Text == null) { txtCostoIndirectoFabricacion.Text = "0"; }

            double costoacero = Convert.ToDouble(txtCostoAcero.Text);
            double costovarillas26 = Convert.ToDouble(txtCostoVarilla26.Text);
            double costobocina = Convert.ToDouble(txtCostoBocina.Text);
            double costocintillos = Convert.ToDouble(txtCostoCintillos.Text);
            double costochapas = Convert.ToDouble(txtCostoChapas.Text);
            double costodiscos = Convert.ToDouble(txtCostoDisco.Text);
            double costospoliuretanol = Convert.ToDouble(txtCostoPoliuretanoL.Text);
            double costospoliuretanotras = Convert.ToDouble(txtPoliuretanoTraslape.Text);
            double costohorahombre = Convert.ToDouble(txtCostoHoraHombre.Text);
            double costoindirectos = Convert.ToDouble(txtCostoIndirectoFabricacion.Text);

            resultadoCostosFinales = costoacero + costovarillas26 + costobocina + costocintillos + costochapas + costodiscos + costospoliuretanol + costospoliuretanotras + costohorahombre + costoindirectos;
            resultadoCostosFinales = Math.Round(resultadoCostosFinales, 2);

            string resultadoCostosFinalesS = Convert.ToString(resultadoCostosFinales);

            if (resultadoCostosFinalesS.Length > 7)
            {
                txtCostoProduccion.Text = string.Format("{0}", resultadoCostosFinalesS.Substring(0, 7));
            }
            else
            {
                txtCostoProduccion.Text = Convert.ToString(resultadoCostosFinalesS);
            }
        }
        //----------------------------------------------------------------------------------------------

        //VALIDACIÓN PARA SOLO NÚMEROS-----------------------------------------------------------------------------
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

        private void txtAbertura_KeyPress(object sender, KeyPressEventArgs e)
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
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) /*&& (e.KeyChar != '.')*/)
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

        private void txtCostoIndirectoFabricacion_KeyPress(object sender, KeyPressEventArgs e)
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

        private void btnLimpiar_Click(object sender, EventArgs e)
        {
            //DATOS DE ENTRADA
            txtSpa.Text = "0";
            txtFl.Text = "0";
            txtL.Text = "0";
            txtAbertura.Text = "0";
            txtNumeroCuerdas.Text = "0";

            //DATOS CALCULADOS
            txtResultadoSpa.Text = "";
            txtNumeroVarillas.Text = "";
            txtCharBocina.Text = "";
            txtCharCintillos.Text = "";
            txtMetrosPoliuretano.Text = "";
            txtPesoPoliuretano.Text = "";
            txtPesoPoliuretanoMasTraslape.Text = "";
            txtNumeroVarillas2.Text = "";
            txtPesoAlambre.Text = "";

            //COSTOS
            txtCostoAcero.Text = "";
            txtCostoVarilla26.Text = "";
            txtCostoBocina.Text = "";
            txtCostoCintillos.Text = "";
            txtCostoChapas.Text = "";
            txtCostoDisco.Text = "";
            txtCostoPoliuretanoL.Text = "";
            txtCostoHoraHombre.Text = "";
            txtCostoIndirectoFabricacion.Text = datalistadoCostoIndirectosFabricacion.SelectedCells[1].Value.ToString();
            txtCostoProduccion.Text = "";
        }
    }
}