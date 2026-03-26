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
    public partial class MallasSflexPliegue_Costos : Form
    {
        //VARIABLES
        double cantidadPlatinasChapas = 0;
        double costoPoliuretanoTraslape = 0;
        double precioPlatinasChapas = 0;

        double resultadoSpa = 0;
        double resultadoNumeroAlambre = 0;
        double resultadoPesoAlambre = 0;
        double resultadoCharVarillas26 = 0;
        double resultadoCahrVarilla = 0;
        double resultadoMetrosPoliuretano = 0;
        double resultadoPesoPoliuretano = 0;
        double resultadoPesoPoliuretanoTraslape = 0;
        double resultadoCostoAcero = 0;
        double resultadoCostoVarillas26 = 0;
        double resultadoCostoCintillos = 0;
        double resultadoCostoChapas = 0;
        double resultadoCostoDisco = 0;
        double resultadoCostoPoliuretano = 0;
        double resultadoCostoPoliuretanoTraslape = 0;
        double resultadoCostoCIF = 0;
        double resultadoCostoTotal = 0;

        public MallasSflexPliegue_Costos()
        {
            InitializeComponent();
        }

        private void MallasSflexPliegue_Costos_Load(object sender, EventArgs e)
        {
            CargarValorCostoVarillas26();
            CargarDiametroAlambre();
            CargarCkPliegues();
            CargarFlDatoQuiebre();
            CargarRangoPreciosFl();
            CargarValorCharDiscos();
            CargarValorCostoCintillos();
            CargarValorCantidadPlatinasChapas();
            CargarValorCostoDisco();
            CargarValorCostoPoliuretano();
            CargarValorCostoIndirectos();
            CargarValorCostoPoliuretanoTraslape();

            cboTraslapePoliuretano.SelectedIndex = 0;
            cboAplicaPliegues.SelectedIndex = 0;
        }

        //CARGAR COMBOS - PRINCIPALES-----------------------------------------------------------------------------------
        public void CargarDiametroAlambre()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroAlambre, Descripcion,Peso,Costo,DescripcionEs FROM MallasCostoSflex_DiametroAlambre WHERE Estado = 1 AND PliegueSI = 1 ORDER BY (CASE WHEN ISNUMERIC(Descripcion) = 1 THEN CAST(Descripcion AS DECIMAL) END)", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiaAlambre.DisplayMember = "Descripcion";
            cboDiaAlambre.ValueMember = "IdDiametroAlambre";
            DataRow row = dt.Rows[0];
            lblValorPesoAlambre.Text = System.Convert.ToString(row["Peso"]);
            lblValorCostoAlambre.Text = System.Convert.ToString(row["Costo"]);
            lblDescripcionEspecificaDiaAlambre.Text = System.Convert.ToString(row["DescripcionEs"]);
            cboDiaAlambre.DataSource = dt;
        }

        private void cboDiaAlambre_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroAlambre, Descripcion,Peso,Costo,DescripcionEs FROM MallasCostoSflex_DiametroAlambre WHERE Estado = 1 AND IdDiametroAlambre = @id AND PliegueSI = 1", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboDiaAlambre.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                lblValorPesoAlambre.Text = System.Convert.ToString(row["Peso"]);
                lblValorCostoAlambre.Text = System.Convert.ToString(row["Costo"]);
                lblDescripcionEspecificaDiaAlambre.Text = System.Convert.ToString(row["DescripcionEs"]);
            }
        }

        public void CargarBusquedasAberturas(string iddiametro)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroXAbertura,IdAbertura, MCA.Descripcion, MADA.Peso FROM MallasCostoSflex_DiametroXAbertura MADA INNER JOIN MallasCostoSflex_Aberturas MCA ON MADA.IdAbertura = MCA.IdAberturas WHERE MADA.Estado = 1 AND IdDIametro = @iddiametro ORDER BY (CASE WHEN ISNUMERIC(MCA.Descripcion) = 1 THEN CAST(MCA.Descripcion AS DECIMAL) END)", con);
            comando.Parameters.AddWithValue("@iddiametro", iddiametro);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboAberturas.DisplayMember = "Descripcion";
            cboAberturas.ValueMember = "IdDiametroXAbertura";
            if (dt.Rows.Count == 0)
            {
                cboAberturas.DataSource = dt;
            }
            else
            {
                DataRow row = dt.Rows[0];
                lblValorPeso.Text = System.Convert.ToString(row["Peso"]);
                cboAberturas.DataSource = dt;
            }
        }

        private void cboAberturas_SelectedIndexChanged(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroXAbertura,IdAbertura, MCA.Descripcion, MADA.Peso FROM MallasCostoSflex_DiametroXAbertura MADA INNER JOIN MallasCostoSflex_Aberturas MCA ON MADA.IdAbertura = MCA.IdAberturas WHERE MADA.Estado = 1 AND IdDiametroXAbertura = @id", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboAberturas.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                lblValorPeso.Text = System.Convert.ToString(row["Peso"]);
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
            da = new SqlDataAdapter("SELECT IdPliegues, SiDescripcion, NoDescripcion FROM MallasCostoSflex_Pliegues WHERE Estado = 1 AND IdPliegues = (SELECT MAX(IdPliegues) FROM MallasCostoSflex_Pliegues)", con);
            da.Fill(dt);
            datalistadoMallasTermofundidasHflexPliegues.DataSource = dt;
            con.Close();
        }

        public void CargarFlDatoQuiebre()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdNumeroQuiebre, Descripcion FROM MallasTermofundidasHflex_FLDatoQuiebre WHERE Estado = 1 AND IdNumeroQuiebre = (SELECT MAX(IdNumeroQuiebre) FROM MallasTermofundidasHflex_FLDatoQuiebre)", con);
            da.Fill(dt);
            datalistadoFlDatoQuiebre.DataSource = dt;
            con.Close();
        }

        //TRAER SEGUN EL VALOR INGRESADO LA BOCINA X CUERDAS
        public void CargarValorBocinaXCuerdasMax()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdBocinaXCuerdas, Descripcion FROM MallasTermofundidosHflex_FlValorBocinaXCuerdas WHERE Estado = 1 AND IdBocinaXCuerdas = (SELECT MAX(IdBocinaXCuerdas) FROM MallasTermofundidosHflex_FlValorBocinaXCuerdas)", con);
            da.Fill(dt);
            datalistadoBocinaXCuerdas.DataSource = dt;
            con.Close();
        }

        public void CargarValorBocinaXCuerdasMin()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdBocinaXCuerdas, Descripcion FROM MallasTermofundidosHflex_FlValorBocinaXCuerdas WHERE Estado = 1 AND IdBocinaXCuerdas = (SELECT MIN(IdBocinaXCuerdas) FROM MallasTermofundidosHflex_FlValorBocinaXCuerdas)", con);
            da.Fill(dt);
            datalistadoBocinaXCuerdas.DataSource = dt;
            con.Close();
        }

        //TRAER SEGUN EL VALOR INGRESADO EL NUMERO DE CINTILLOS
        public void CargarValorNumeroCintillosMax()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdNumeroCintillos, Descripcion FROM MallasTermofundidosHflex_FlNumeroCintillos WHERE Estado = 1 AND IdNumeroCintillos = (SELECT MAX(IdNumeroCintillos) FROM MallasTermofundidosHflex_FlNumeroCintillos)", con);
            da.Fill(dt);
            datalistadoNumeroCintillos.DataSource = dt;
            con.Close();
        }

        public void CargarValorNumeroCintillosMin()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdNumeroCintillos, Descripcion FROM MallasTermofundidosHflex_FlNumeroCintillos WHERE Estado = 1 AND IdNumeroCintillos = (SELECT MIN(IdNumeroCintillos) FROM MallasTermofundidosHflex_FlNumeroCintillos)", con);
            da.Fill(dt);
            datalistadoNumeroCintillos.DataSource = dt;
            con.Close();
        }
        //--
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

        public void CargarValorCharDiscos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdDiscos, Descripcion FROM MallasCostoSflex_CharDiscos WHERE Estado = 1 AND IdDiscos = (SELECT MAX(IdDiscos) FROM MallasCostoSflex_CharDiscos)", con);
            da.Fill(dt);
            datalistadoCharDiscos.DataSource = dt;
            con.Close();

            txtCharDiscos.Text = datalistadoCharDiscos.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCostoVarillas26()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdVarilla26Default, Descripcion FROM MallasCostoSflex_Varilla26Default WHERE Estado = 1 AND IdVarilla26Default = (SELECT MAX(IdVarilla26Default) FROM MallasCostoSflex_Varilla26Default)", con);
            da.Fill(dt);
            datalistadoCostoVarilla26.DataSource = dt;
            con.Close();

            lblValorCostoVarilla26.Text = datalistadoCostoVarilla26.SelectedCells[1].Value.ToString();
        }

        //public void CargarValoresRecursosDiametrosAlambreMedidaVarillas(string iddiametro)
        //{
        //    double? resultado = 0;
        //    double? resultadoPrecio = 0;

        //    DataTable dt = new DataTable();
        //    SqlConnection con = new SqlConnection();
        //    con.ConnectionString = Conexion.conexion;
        //    con.Open();
        //    SqlCommand cmd = new SqlCommand();
        //    cmd = new SqlCommand("BuscarRecursosSegunDiametroAlambre_Sflex", con);
        //    cmd.CommandType = CommandType.StoredProcedure;
        //    cmd.Parameters.AddWithValue("@iddiametro", iddiametro);
        //    SqlDataAdapter da = new SqlDataAdapter(cmd);
        //    da.Fill(dt);
        //    datalistadoRecursoDiametroAlambreMedidaVrilla.DataSource = dt;
        //    con.Close();

        //    foreach (DataGridViewRow row in datalistadoRecursoDiametroAlambreMedidaVrilla.Rows)
        //    {
        //        double? medidavarilla = Convert.ToDouble(row.Cells[0].Value?.ToString());
        //        double? precio = Convert.ToDouble(row.Cells[1].Value?.ToString());

        //        if (medidavarilla > resultado)
        //        {
        //            resultado = medidavarilla;
        //            resultadoPrecio = precio;
        //        }
        //    }

        //    lblValorCostoVarilla26.Text = Convert.ToString(resultadoPrecio);

        //    if(lblValorCostoVarilla26.Text == "0")
        //    {

        //    }
        //}

        public void CargarValorCostoCintillos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoCintillos, Descripcion FROM MallasCostoSflex_CostoCintillos WHERE Estado = 1 AND IdCostoCintillos = (SELECT MAX(IdCostoCintillos) FROM MallasCostoSflex_CostoCintillos)", con);
            da.Fill(dt);
            datalistadoCostoCintillos.DataSource = dt;
            con.Close();

            lblValorCostoCintillos.Text = datalistadoCostoCintillos.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCantidadPlatinasChapas()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdChapas, Descripcion FROM MallasCostosSflex_Chapas WHERE Estado = 1 AND IdChapas = (SELECT MAX(IdChapas) FROM MallasCostosSflex_Chapas)", con);
            da.Fill(dt);
            datalistadoCantidadChapas.DataSource = dt;
            con.Close();

            cantidadPlatinasChapas = Convert.ToDouble(datalistadoCantidadChapas.SelectedCells[1].Value.ToString());
        }

        public void CargarValorCostoDisco()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoDisco, Descripcion FROM MallasCostoSflex_CostoDisco WHERE Estado = 1 AND IdCostoDisco = (SELECT MAX(IdCostoDisco) FROM MallasCostoSflex_CostoDisco)", con);
            da.Fill(dt);
            datalistadoCostoDisco.DataSource = dt;
            con.Close();

            lblValorCostoDisco.Text = datalistadoCostoDisco.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCostoPoliuretano()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoPoliuretano, Descripcion FROM MallasCostoSflex_CostoPoliuretano WHERE Estado = 1 AND IdCostoPoliuretano = (SELECT MAX(IdCostoPoliuretano) FROM MallasCostoSflex_CostoPoliuretano)", con);
            da.Fill(dt);
            datalistadoCostoPoliuretano.DataSource = dt;
            con.Close();

            lblCostoPoliuretano.Text = datalistadoCostoPoliuretano.SelectedCells[1].Value.ToString();
        }

        public void CargarValorCostoIndirectos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoIndirectos, Descripcion FROM MallasCostoSflex_CostoIndirectos WHERE Estado = 1 AND IdCostoIndirectos = (SELECT MAX(IdCostoIndirectos) FROM MallasCostoSflex_CostoIndirectos)", con);
            da.Fill(dt);
            datalistadoCostosIndirectos.DataSource = dt;
            con.Close();

            lblPorcentajeCIF.Text = datalistadoCostosIndirectos.SelectedCells[1].Value.ToString();
        }

        public void CargarDiversosCostosSegunConcepto(string concepto)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarValoresSegunConcepto_Sflex", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@concepto", concepto);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoCostosDiversos.DataSource = dt;
            con.Close();
        }

        public void CargarValorCostoPoliuretanoTraslape()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoPoliuretanoTraslape, Descripcion FROM MallasCostoSflex_CostoPoliuretanoTraslape WHERE Estado = 1 AND IdCostoPoliuretanoTraslape = (SELECT MAX(IdCostoPoliuretanoTraslape) FROM MallasCostoSflex_CostoPoliuretanoTraslape)", con);
            da.Fill(dt);
            datalistadoCostoPoliuretanoTraslape.DataSource = dt;
            con.Close();

            costoPoliuretanoTraslape = Convert.ToDouble(datalistadoCostoPoliuretanoTraslape.SelectedCells[1].Value.ToString());
            lblCostoPoliuretanoTraslape.Text = datalistadoCostoPoliuretanoTraslape.SelectedCells[1].Value.ToString();
        }

        public void CargarTablaCalculosHorasHombre(int iddiametro)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarTablaCalculosHorasHombre_Sflex", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@iddiametro", iddiametro);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadotablaCalculosorasHombre.DataSource = dt;
            con.Close();

            datalistadotablaCalculosorasHombreVisivle.Rows.Clear();

            if (datalistadotablaCalculosorasHombre.Rows.Count == 0)
            {
                MessageBox.Show("Este diametro no tiene los recursos para operar", "Validación del sistema", MessageBoxButtons.OK);
            }
            else
            {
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
                    string valor11 = row.Cells[11].Value.ToString();

                    if (valor2 == "NO")
                    {
                        if (txtResultadoSpa.Text == "" || txtResultadoSpa.Text == null) { txtResultadoSpa.Text = "0"; }
                        if (txtNumeroAlambres.Text == "" || txtNumeroAlambres.Text == null) { txtNumeroAlambres.Text = "0"; }

                        double spa = Convert.ToDouble(txtResultadoSpa.Text);
                        double numeroalambres = Convert.ToDouble(txtNumeroAlambres.Text);

                        double resultado = (spa / 1000 * numeroalambres);
                        valor2 = Convert.ToString(resultado);
                    }

                    if (valor3 == "NO")
                    {
                        valor3 = "0";
                    }

                    if (valor4 == "NO")
                    {
                        if (txtCantidadCotizar.Text == "" || txtCantidadCotizar.Text == null) { txtCantidadCotizar.Text = "0"; }

                        CargarDiversosCostosSegunConcepto("SetUp Deformadora");
                        double valor = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                        double cantidad = Convert.ToDouble(txtCantidadCotizar.Text);

                        double resultado = (1.4 / cantidad) * valor;
                        valor4 = Convert.ToString(resultado);
                    }

                    if (valor5 == "NO")
                    {
                        if (valor2 == "" || valor2 == null) { valor4 = "0"; }
                        if (valor3 == "" || valor3 == null) { valor4 = "0"; }

                        CargarDiversosCostosSegunConcepto("Deformadora");
                        double precio1 = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                        double precio2 = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                        double resultado = Convert.ToDouble(valor2) * Convert.ToDouble(valor3) * (precio1 + precio2);
                        valor5 = Convert.ToString(resultado);
                    }

                    if (valor6 == "NO")
                    {
                        CargarDiversosCostosSegunConcepto("CorteVarilla");
                        double precio1 = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                        Double resultado = 0.16667 * precio1;
                        valor6 = Convert.ToString(resultado);
                    }

                    if (valor7 == "NO")
                    {
                        if (lblFundicionNumeroCuerdas.Text == "" || lblFundicionNumeroCuerdas.Text == null) { lblFundicionNumeroCuerdas.Text = "0"; }

                        CargarDiversosCostosSegunConcepto("Fundicion");
                        double precio1 = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                        double fundicion = Convert.ToDouble(lblFundicionNumeroCuerdas.Text);

                        double resultado = fundicion * precio1;
                        valor7 = Convert.ToString(resultado);
                    }

                    if (valor8 == "NO")
                    {
                        CargarDiversosCostosSegunConcepto("Corte de Malla");
                        double precio1 = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                        double resultado = 12 / 60 * precio1;
                        valor8 = Convert.ToString(resultado);
                    }

                    if (valor9 == "NO")
                    {
                        if (cboTraslapePoliuretano.Text == "SI")
                        {
                            CargarDiversosCostosSegunConcepto("Fundicion Traslape");
                            double precio1 = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());

                            double resultado = 0.6667 * precio1;
                            valor9 = Convert.ToString(resultado);
                        }
                        else
                        {
                            valor9 = "0";
                        }

                    }

                    if (valor10 == "NO")
                    {
                        CargarDiversosCostosSegunConcepto("Plegado");
                        double precio1 = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                        double precio2 = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[3].Value.ToString());

                        double resultado = 0.3 * (precio1 + precio2);
                        valor10 = Convert.ToString(resultado);
                    }

                    if (valor11 == "NO")
                    {
                        if (lblLimpiezaNumeroCuerdas.Text == "" || lblLimpiezaNumeroCuerdas.Text == null) { lblLimpiezaNumeroCuerdas.Text = "0"; }

                        CargarDiversosCostosSegunConcepto("Limpieza");
                        double precio1 = Convert.ToDouble(datalistadoCostosDiversos.SelectedCells[2].Value.ToString());
                        double limpieza = Convert.ToDouble(lblLimpiezaNumeroCuerdas.Text);

                        double resultado = limpieza * precio1;
                        valor11 = Convert.ToString(resultado);
                    }

                    double resultadofinal = Convert.ToDouble(valor4) + Convert.ToDouble(valor5) + Convert.ToDouble(valor6) + Convert.ToDouble(valor7) + Convert.ToDouble(valor8) + Convert.ToDouble(valor9) + Convert.ToDouble(valor10) + Convert.ToDouble(valor11);
                    string resultadofinalS = Convert.ToString(resultadofinal);
                    datalistadotablaCalculosorasHombreVisivle.Rows.Add(new[] { valor2, valor3, valor4, valor5, valor6, valor7, valor8, valor9, valor10, valor11, resultadofinalS });
                }
            }
        }
        //----------------------VALIDAICONES------------------------------------------------------------
        private void cboDiaAlambre_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboDiaAlambre.SelectedValue != null)
            {
                string iddiametro = cboDiaAlambre.SelectedValue.ToString();
                CargarBusquedasAberturas(iddiametro);
                //CargarValoresRecursosDiametrosAlambreMedidaVarillas(iddiametro);
            }
        }

        private void cboTraslapePoliuretano_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboTraslapePoliuretano.Text == "SI")
            {
                lblAnuncioAplicaTraslape.Visible = false;

                lblL.Visible = true;
                txtL.Visible = true;
                lblAnotacionL.Visible = true;

                ////--
                lbAnunciolPesoPoliuretanoMasTraslape.Visible = false;
                lblPesoPoliuretanoTraslape.Visible = true;
                txtPesoPoliuretanoTraslape.Visible = true;
                lblLeyendaMagnitud.Visible = true;

                lblAnuncioCostoPoliuretanoTraslape.Visible = false;
                lblteco.Visible = true;
                txtCostoPoliuretanoTraslape.Visible = true;

            }
            else
            {
                lblAnuncioAplicaTraslape.Visible = true;

                lblL.Visible = false;
                txtL.Visible = false;
                lblAnotacionL.Visible = false;

                ////--
                lbAnunciolPesoPoliuretanoMasTraslape.Visible = true;
                lblPesoPoliuretanoTraslape.Visible = false;
                txtPesoPoliuretanoTraslape.Visible = false;
                lblLeyendaMagnitud.Visible = false;

                lblAnuncioCostoPoliuretanoTraslape.Visible = true;
                lblteco.Visible = false;
                txtCostoPoliuretanoTraslape.Visible = false;

                txtL.Text = "0";
            }
        }

        private void txtFlL_TextChanged(object sender, EventArgs e)
        {
            if (txtFlL.Text == "" || txtFlL == null) { txtFlL.Text = "0"; }

            double datofl = Convert.ToDouble(txtFlL.Text);
            double datoquiebre = Convert.ToDouble(datalistadoFlDatoQuiebre.SelectedCells[1].Value.ToString());

            if (datofl > 1590)
            {
                MessageBox.Show("El ancho maximo de la mesa es 1590mm", "Validación del sistema", MessageBoxButtons.OK);
                txtFlL.Text = "0";
            }
            else
            {
                if (datofl <= datoquiebre)
                {
                    CargarValorBocinaXCuerdasMin();
                    CargarValorNumeroCintillosMin();
                    lblBocinaXCuerdas.Text = datalistadoBocinaXCuerdas.SelectedCells[1].Value.ToString();
                    lblNuemroCintillos.Text = datalistadoNumeroCintillos.SelectedCells[1].Value.ToString();
                }
                else
                {
                    CargarValorBocinaXCuerdasMax();
                    CargarValorNumeroCintillosMax();
                    lblBocinaXCuerdas.Text = datalistadoBocinaXCuerdas.SelectedCells[1].Value.ToString();
                    lblNuemroCintillos.Text = datalistadoNumeroCintillos.SelectedCells[1].Value.ToString();
                }
            }

            foreach (DataGridViewRow row in datalistadoRangoPrecio.Rows)
            {
                double fl = Convert.ToDouble(txtFlL.Text);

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

        private void btnCalcular_Click(object sender, EventArgs e)
        {
            if (txtCantidadCotizar.Text == "")
            {
                MessageBox.Show("Falto ingresar la cantidad", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtSpa.Text == "")
            {
                MessageBox.Show("Falto ingresar el campo SPA", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtFlL.Text == "")
            {
                MessageBox.Show("Falto ingresar el campo FL", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtNumeroCuerdas.Text == "")
            {
                MessageBox.Show("Falto ingresar el número de cuerdas", "Validación del sistema", MessageBoxButtons.OK);
            }

            //CargarValoresRecursosDiametrosAlambreMedidaVarillas(cboDiaAlambre.SelectedValue.ToString());
            Calcular1_Spa();
            Calcular2_NuemroAlambre();
            Calcular3_PesoAlambre();
            Calcular4_CharVarillas26();
            Calcular5_CharCintillos();
            Calcular6_MetrosPoliuretano();
            Calcular7_PesoPoliuretano();

            if(cboTraslapePoliuretano.Text == "SI")
            {
                Calcular8_PesoPoliuretanoTraslape();
            }
            else
            {
                txtPesoPoliuretanoTraslape.Text = "0";
            }

            Calcular9_CostoAcero();
            Calcular10_CostoVarilla26();
            Calcular11_Cintillos();
            Calcular12_CostoChapas();
            Calcular13_CostoDiscos();
            Calcular14_CostoPoliuretano();
            Calcular15_CostoPoliuretanoTraslape();
            CargarTablaCalculosHorasHombre(Convert.ToInt32(cboDiaAlambre.SelectedValue.ToString()));
            Calcular_CostoHoraHombre();
            Calcular15_CostoCIF();
            Calcular15_CostoTotal();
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

        public void Calcular2_NuemroAlambre()
        {
            if (txtFlL.Text == "" || txtFlL.Text == null) { txtFlL.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre.Text == null) { cboDiaAlambre.Text = "0"; }

            double fl = Convert.ToDouble(txtFlL.Text);
            double diametro = Convert.ToDouble(cboDiaAlambre.Text);
            double abertura = 0;

            if (cboAberturas.Text == "" || cboAberturas.Text == null)
            {
                abertura = 0;
            }
            else
            {
                abertura = Convert.ToDouble(cboAberturas.Text);
            }

            resultadoNumeroAlambre = (2 * (fl / (abertura + 2 * diametro)) - 2);
            resultadoNumeroAlambre = Math.Round(resultadoNumeroAlambre);

            string resultadoNumeroAlambreS = Convert.ToString(resultadoNumeroAlambre);

            if (resultadoNumeroAlambreS.Length > 7)
            {
                txtNumeroAlambres.Text = string.Format("{0}", resultadoNumeroAlambreS.Substring(0, 7));
            }
            else
            {
                txtNumeroAlambres.Text = Convert.ToString(resultadoNumeroAlambreS);
            }
        }

        public void Calcular3_PesoAlambre()
        {
            if (lblValorPeso.Text == "*" || lblValorPeso.Text == null) { lblValorPeso.Text = "0"; }
            if (txtResultadoSpa.Text == "" || txtResultadoSpa.Text == null) { txtResultadoSpa.Text = "0"; }
            if (txtNumeroAlambres.Text == "" || txtNumeroAlambres.Text == null) { txtNumeroAlambres.Text = "0"; }

            double valorpeso = Convert.ToDouble(lblValorPeso.Text);
            double resultadospa = Convert.ToDouble(txtResultadoSpa.Text);
            double numeroalambres = Convert.ToDouble(txtNumeroAlambres.Text);

            resultadoPesoAlambre = (valorpeso * resultadospa / 1000) * numeroalambres;
            resultadoPesoAlambre = Math.Round(resultadoPesoAlambre);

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

        public void Calcular4_CharVarillas26()
        {
            if (txtFlL.Text == "" || txtFlL.Text == null) { txtFlL.Text = "0"; }
            if (txtNumeroCuerdas.Text == "" || txtNumeroCuerdas.Text == null) { txtNumeroCuerdas.Text = "0"; }

            double fl = Convert.ToDouble(txtFlL.Text);
            double numerocuerdas = Convert.ToDouble(txtNumeroCuerdas.Text);

            resultadoCharVarillas26 = (fl * numerocuerdas) / 5600;
            resultadoCharVarillas26 = Math.Ceiling(resultadoCharVarillas26);

            string resultadoCharVarillas26S = Convert.ToString(resultadoCharVarillas26);

            if (resultadoCharVarillas26S.Length > 7)
            {
                txtCharVarilla26.Text = string.Format("{0}", resultadoCharVarillas26S.Substring(0, 7));
            }
            else
            {
                txtCharVarilla26.Text = Convert.ToString(resultadoCharVarillas26S);
            }
        }

        public void Calcular5_CharCintillos()
        {
            if (txtNumeroCuerdas.Text == "" || txtNumeroCuerdas.Text == null) { txtNumeroCuerdas.Text = "0"; }
            if (lblNuemroCintillos.Text == "*" || lblNuemroCintillos.Text == null) { lblNuemroCintillos.Text = "0"; }

            double numerocuerdas = Convert.ToDouble(txtNumeroCuerdas.Text);
            double numerocintillos = Convert.ToDouble(lblNuemroCintillos.Text);

            resultadoCahrVarilla = numerocintillos * numerocuerdas;
            resultadoCahrVarilla = Math.Round(resultadoCahrVarilla);

            string resultadoCahrVarillaS = Convert.ToString(resultadoCahrVarilla);

            if (resultadoCahrVarillaS.Length > 7)
            {
                txtCharCintillos.Text = string.Format("{0}", resultadoCahrVarillaS.Substring(0, 7));
            }
            else
            {
                txtCharCintillos.Text = Convert.ToString(resultadoCahrVarillaS);
            }
        }

        public void Calcular6_MetrosPoliuretano()
        {
            if (txtFlL.Text == "" || txtFlL.Text == null) { txtFlL.Text = "0"; }
            if (txtNumeroCuerdas.Text == "" || txtNumeroCuerdas.Text == null) { txtNumeroCuerdas.Text = "0"; }

            double fl = Convert.ToDouble(txtFlL.Text);
            double numerocuerdas = Convert.ToDouble(txtNumeroCuerdas.Text);

            resultadoMetrosPoliuretano = (fl / 1000) * numerocuerdas;
            resultadoMetrosPoliuretano = Math.Round(resultadoMetrosPoliuretano, 1);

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

        public void Calcular7_PesoPoliuretano()
        {
            if (lblValorPesoAlambre.Text == "*" || lblValorPesoAlambre.Text == null) { lblValorPesoAlambre.Text = "0"; }
            if (txtMetrosPoliuretano.Text == "" || txtMetrosPoliuretano.Text == null) { txtMetrosPoliuretano.Text = "0"; }

            double valorpesoalambre = Convert.ToDouble(lblValorPesoAlambre.Text);
            double metrospoliuretano = Convert.ToDouble(txtMetrosPoliuretano.Text);

            resultadoPesoPoliuretano = valorpesoalambre * metrospoliuretano;
            resultadoPesoPoliuretano = Math.Round(resultadoPesoPoliuretano);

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

        public void Calcular8_PesoPoliuretanoTraslape()
        {
            if (txtSpa.Text == "" || txtSpa.Text == null) { txtSpa.Text = "0"; }
            if (txtL.Text == "" || txtL.Text == null) { txtL.Text = "0"; }
            if (txtFlL.Text == "" || txtFlL.Text == null) { txtFlL.Text = "0"; }

            double spa = Convert.ToDouble(txtSpa.Text);
            double l = Convert.ToDouble(txtL.Text);
            double fl = Convert.ToDouble(txtFlL.Text);
            
            resultadoPesoPoliuretanoTraslape = spa / 1000 * ((l - fl + 40) / 1000) * 0.008 * 1550 * 1.1;
            resultadoPesoPoliuretanoTraslape = Math.Round(resultadoPesoPoliuretanoTraslape, 2);

            string resultadoPesoPoliuretanoTraslapeS = Convert.ToString(resultadoPesoPoliuretanoTraslape);

            if (resultadoPesoPoliuretanoTraslapeS.Length > 7)
            {
                txtPesoPoliuretanoTraslape.Text = string.Format("{0}", resultadoPesoPoliuretanoTraslapeS.Substring(0, 7));
            }
            else
            {
                txtPesoPoliuretanoTraslape.Text = Convert.ToString(resultadoPesoPoliuretanoTraslapeS);
            }
        }

        public void Calcular9_CostoAcero()
        {
            if (txtPesoAlambre.Text == "" || txtPesoAlambre.Text == null) { txtPesoAlambre.Text = "0"; }
            if (lblValorCostoAlambre.Text == "" || lblValorCostoAlambre.Text == null) { lblValorCostoAlambre.Text = "0"; }

            double pesoalambre = Convert.ToDouble(txtPesoAlambre.Text);
            double valorcostoalambre = Convert.ToDouble(lblValorCostoAlambre.Text);

            resultadoCostoAcero = pesoalambre * valorcostoalambre;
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

        public void Calcular10_CostoVarilla26()
        {
            if (txtCharVarilla26.Text == "" || txtCharVarilla26.Text == null) { txtCharVarilla26.Text = "0"; }
            if (lblValorCostoVarilla26.Text == "***" || lblValorCostoVarilla26.Text == "") { lblValorCostoVarilla26.Text = "0"; }

            double charvarillas = Convert.ToDouble(txtCharVarilla26.Text);
            double cotovarillas = Convert.ToDouble(lblValorCostoVarilla26.Text);

            resultadoCostoVarillas26 = charvarillas * cotovarillas;
            resultadoCostoVarillas26 = Math.Round(resultadoCostoVarillas26, 2);

            string resultadoCostoVarillas26S = Convert.ToString(resultadoCostoVarillas26);

            if (resultadoCostoVarillas26S.Length > 7)
            {
                txtCostoVarilla26.Text = string.Format("{0}", resultadoCostoVarillas26S.Substring(0, 7));
            }
            else
            {
                txtCostoVarilla26.Text = Convert.ToString(resultadoCostoVarillas26S);
            }
        }

        public void Calcular11_Cintillos()
        {
            if (txtCharCintillos.Text == "" || txtCharCintillos.Text == null) { txtCharCintillos.Text = "0"; }
            if (lblValorCostoCintillos.Text == "***" || lblValorCostoCintillos.Text == null) { lblValorCostoCintillos.Text = "0"; }

            double charcintillos = Convert.ToDouble(txtCharCintillos.Text);
            double costocintillos = Convert.ToDouble(lblValorCostoCintillos.Text);

            resultadoCostoCintillos = charcintillos * costocintillos;
            resultadoCostoCintillos = Math.Round(resultadoCostoCintillos, 2);

            string resultadoCostoCintillosS = Convert.ToString(resultadoCostoCintillos);

            if (resultadoCostoCintillosS.Length > 7)
            {
                txtCostoCintillos.Text = string.Format("{0}", resultadoCostoCintillosS.Substring(0, 7));
            }
            else
            {
                txtCostoCintillos.Text = Convert.ToString(resultadoCostoCintillosS);
            }
        }

        public void Calcular12_CostoChapas()
        {
            if (lblCostePlatinasChapas.Text == "***" || lblCostePlatinasChapas.Text == null) { lblCostePlatinasChapas.Text = "0"; }

            double costoplatinaschapas = Convert.ToDouble(lblCostePlatinasChapas.Text);

            resultadoCostoChapas = costoplatinaschapas * cantidadPlatinasChapas;
            resultadoCostoChapas = Math.Round(resultadoCostoChapas, 2);

            string resultadoCostoChapasS = Convert.ToString(resultadoCostoChapas);

            if (resultadoCostoChapasS.Length > 7)
            {
                txtCostoChapas.Text = string.Format("{0}", resultadoCostoChapasS.Substring(0, 7));
            }
            else
            {
                txtCostoChapas.Text = Convert.ToString(resultadoCostoChapasS);
            }
        }

        public void Calcular13_CostoDiscos()
        {
            if (txtCharDiscos.Text == "" || txtCharDiscos.Text == null) { txtCharDiscos.Text = "0"; }
            if (lblValorCostoDisco.Text == "***" || lblValorCostoDisco.Text == null) { lblValorCostoDisco.Text = "0"; }

            double cantidaddiscos = Convert.ToDouble(txtCharDiscos.Text);
            double costodiscos = Convert.ToDouble(lblValorCostoDisco.Text);

            resultadoCostoDisco = cantidaddiscos * costodiscos;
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

        public void Calcular14_CostoPoliuretano()
        {
            if (lblCostoPoliuretano.Text == "***" || lblCostoPoliuretano.Text == null) { lblCostoPoliuretano.Text = "0"; }
            if (txtPesoPoliuretanoTraslape.Text == "*" || txtPesoPoliuretanoTraslape.Text == null) { txtPesoPoliuretanoTraslape.Text = "0"; }
            if (txtPesoPoliuretano.Text == "" || txtPesoPoliuretano.Text == null) { txtPesoPoliuretano.Text = "0"; }

            double costopoliuretano = Convert.ToDouble(lblCostoPoliuretano.Text);
            double pesopoliuretano = Convert.ToDouble(txtPesoPoliuretano.Text);

            resultadoCostoPoliuretano = costopoliuretano * pesopoliuretano;
            resultadoCostoPoliuretano = Math.Round(resultadoCostoPoliuretano, 2);

            string resultadoCostoPoliuretanoS = Convert.ToString(resultadoCostoPoliuretano);

            if (resultadoCostoPoliuretanoS.Length > 7)
            {
                txtCostoPoliuretanoL.Text = string.Format("{0}", resultadoCostoPoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtCostoPoliuretanoL.Text = Convert.ToString(resultadoCostoPoliuretanoS);
            }
        }

        public void Calcular15_CostoPoliuretanoTraslape()
        {
            if (txtPesoPoliuretanoTraslape.Text == "***" || txtPesoPoliuretanoTraslape.Text == null) { txtPesoPoliuretanoTraslape.Text = "0"; }

            double pesopoliuretano = Convert.ToDouble(txtPesoPoliuretanoTraslape.Text);

            resultadoCostoPoliuretanoTraslape = costoPoliuretanoTraslape * pesopoliuretano;
            resultadoCostoPoliuretanoTraslape = Math.Round(resultadoCostoPoliuretanoTraslape, 2);

            string resultadoCostoPoliuretanoTraslapeS = Convert.ToString(resultadoCostoPoliuretanoTraslape);

            if (resultadoCostoPoliuretanoTraslapeS.Length > 7)
            {
                txtCostoPoliuretanoTraslape.Text = string.Format("{0}", resultadoCostoPoliuretanoTraslapeS.Substring(0, 7));
            }
            else
            {
                txtCostoPoliuretanoTraslape.Text = Convert.ToString(resultadoCostoPoliuretanoTraslapeS);
            }
        }

        public void Calcular_CostoHoraHombre()
        {
            double costo = 0;

            if (datalistadotablaCalculosorasHombreVisivle.Rows.Count == 0)
            {
                costo = 0;
            }
            else
            {
                costo = Convert.ToDouble(datalistadotablaCalculosorasHombreVisivle.SelectedCells[10].Value.ToString());

            }

            costo = Math.Round(costo, 2);
            string costoS = Convert.ToString(costo);

            txtCostoHoraHombre.Text = costoS;
        }

        public void Calcular15_CostoCIF()
        {
            if (txtCostoAcero.Text == "" || txtCostoAcero.Text == null) { txtCostoAcero.Text = "0"; }
            if (txtCostoVarilla26.Text == "" || txtCostoVarilla26.Text == null) { txtCostoVarilla26.Text = "0"; }
            if (txtCostoCintillos.Text == "" || txtCostoCintillos.Text == null) { txtCostoCintillos.Text = "0"; }
            if (txtCostoChapas.Text == "" || txtCostoChapas.Text == null) { txtCostoChapas.Text = "0"; }
            if (txtCostoDisco.Text == "" || txtCostoDisco.Text == null) { txtCostoDisco.Text = "0"; }
            if (txtCostoPoliuretanoL.Text == "" || txtCostoPoliuretanoL.Text == null) { txtCostoPoliuretanoL.Text = "0"; }
            if (txtCostoPoliuretanoTraslape.Text == "" || txtCostoPoliuretanoTraslape.Text == null) { txtCostoPoliuretanoTraslape.Text = "0"; }
            if (txtCostoHoraHombre.Text == "" || txtCostoHoraHombre.Text == null) { txtCostoHoraHombre.Text = "0"; }

            double costoacero = Convert.ToDouble(txtCostoAcero.Text);
            double costovarilla26 = Convert.ToDouble(txtCostoVarilla26.Text);
            double costocintillos = Convert.ToDouble(txtCostoCintillos.Text);
            double costochapas = Convert.ToDouble(txtCostoChapas.Text);
            double costodisco = Convert.ToDouble(txtCostoDisco.Text);
            double costopoliuretano = Convert.ToDouble(txtCostoPoliuretanoL.Text);
            double costopoliuretanotraslape = Convert.ToDouble(txtCostoPoliuretanoTraslape.Text);
            double costohorahombre = Convert.ToDouble(txtCostoHoraHombre.Text);
            double porcentajeCIF = Convert.ToDouble(lblPorcentajeCIF.Text);

            resultadoCostoCIF = (costoacero + costovarilla26 + costocintillos + costochapas + costodisco + costopoliuretano + costopoliuretanotraslape + costohorahombre) * porcentajeCIF;
            resultadoCostoCIF = Math.Round(resultadoCostoCIF, 2);

            string resultadoCostoCIFS = Convert.ToString(resultadoCostoCIF);

            if (resultadoCostoCIFS.Length > 7)
            {
                txtCostoIndirectoFabricacion.Text = string.Format("{0}", resultadoCostoCIFS.Substring(0, 7));
            }
            else
            {
                txtCostoIndirectoFabricacion.Text = Convert.ToString(resultadoCostoCIFS);
            }
        }

        public void Calcular15_CostoTotal()
        {
            if (txtCostoAcero.Text == "" || txtCostoAcero.Text == null) { txtCostoAcero.Text = "0"; }
            if (txtCostoVarilla26.Text == "" || txtCostoVarilla26.Text == null) { txtCostoVarilla26.Text = "0"; }
            if (txtCostoCintillos.Text == "" || txtCostoCintillos.Text == null) { txtCostoCintillos.Text = "0"; }
            if (txtCostoChapas.Text == "" || txtCostoChapas.Text == null) { txtCostoChapas.Text = "0"; }
            if (txtCostoDisco.Text == "" || txtCostoDisco.Text == null) { txtCostoDisco.Text = "0"; }
            if (txtCostoPoliuretanoL.Text == "" || txtCostoPoliuretanoL.Text == null) { txtCostoPoliuretanoL.Text = "0"; }
            if (txtCostoPoliuretanoTraslape.Text == "" || txtCostoPoliuretanoTraslape.Text == null) { txtCostoPoliuretanoTraslape.Text = "0"; }
            if (txtCostoHoraHombre.Text == "" || txtCostoHoraHombre.Text == null) { txtCostoHoraHombre.Text = "0"; }
            if (txtCostoIndirectoFabricacion.Text == "" || txtCostoIndirectoFabricacion.Text == null) { txtCostoIndirectoFabricacion.Text = "0"; }

            double costoacero = Convert.ToDouble(txtCostoAcero.Text);
            double costovarilla26 = Convert.ToDouble(txtCostoVarilla26.Text);
            double costocintillos = Convert.ToDouble(txtCostoCintillos.Text);
            double costochapas = Convert.ToDouble(txtCostoChapas.Text);
            double costodisco = Convert.ToDouble(txtCostoDisco.Text);
            double costopoliuretano = Convert.ToDouble(txtCostoPoliuretanoL.Text);
            double costopoliuretanotraslape = Convert.ToDouble(txtCostoPoliuretanoTraslape.Text);
            double costohorahombre = Convert.ToDouble(txtCostoHoraHombre.Text);
            double costoindirectos = Convert.ToDouble(txtCostoIndirectoFabricacion.Text);

            if (cboTraslapePoliuretano.Text == "SI")
            {
                resultadoCostoTotal = costoacero + costovarilla26 + costocintillos + costochapas + costodisco + costopoliuretano + costopoliuretanotraslape + costohorahombre + costoindirectos;
            }
            else
            {
                resultadoCostoTotal = costoacero + costovarilla26 + costocintillos + costochapas + costodisco + costopoliuretano + costohorahombre + costoindirectos;
            }

            resultadoCostoTotal = Math.Round(resultadoCostoTotal, 2);

            string resultadoCostoTotalS = Convert.ToString(resultadoCostoTotal);

            if (resultadoCostoTotalS.Length > 7)
            {
                txtCostoProduccion.Text = string.Format("{0}", resultadoCostoTotalS.Substring(0, 7));
            }
            else
            {
                txtCostoProduccion.Text = Convert.ToString(resultadoCostoTotalS);
            }
        }
        //----------------------------------------------------------------------------------------------

        //VALIDACIÓN PARA SOLO NÚMEROS--------------------------------------------------------------------
        private void txtCantidadCotizar_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtFlL_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtAberura_KeyPress(object sender, KeyPressEventArgs e)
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

        private void btnLimpiar_Click(object sender, EventArgs e)
        {
            txtCantidadCotizar.Text = "0";
            txtSpa.Text = "0";
            txtFlL.Text = "0";
            txtL.Text = "0";
            txtNumeroCuerdas.Text = "0";
        }


    }
}
