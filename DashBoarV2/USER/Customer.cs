using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;
using MigraDoc.DocumentObjectModel;
using MigraDoc.Rendering;
using System.IO;

namespace DashBoarV2.USER
{
    public partial class Customer : UserControl
    {
        public Customer()
        {
            InitializeComponent();
            btnThem.Click += btnThem_Click;
            btnCapNhatKH.Click += btnCapNhatKH_Click;
            dgvKhachHang.SelectionChanged += dgvKhachHang_SelectionChanged;
            btnXoa.Click += btnXoa_Click;
            btnIn.Click += btnIn_Click;
            btnChonHet.Click += btnChonHet_Click;
        }

        private string connectionString = "Server=LAPTOP-LI3OEUOJ;Database=QuanLiNhaThuoc;Integrated Security=True;";

        private void LoadKhachHangData()
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                try
                {
                    conn.Open();
                    string query = "SELECT * FROM KhachHang";
                    SqlDataAdapter adapter = new SqlDataAdapter(query, conn);
                    DataTable dt = new DataTable();
                    adapter.Fill(dt);
                    dgvKhachHang.DataSource = dt;
                    dgvKhachHang.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi kết nối dữ liệu: " + ex.Message);
                }
            }
        }

        private void Customer_Load(object sender, EventArgs e)
        {
            LoadKhachHangData();
            SetupAutoCompleteForSearch();
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void ClearInputFields()
        {
            txtMaKH.Text = string.Empty;
            txtTenKH.Text = string.Empty;
            txtDiaChi.Text = string.Empty;
            txtSdtKH.Text = string.Empty;
            txtEmail.Text = string.Empty;
            dateNgaySinhKH.EditValue = null;
        }

        private ErrorProvider errorProvider = new ErrorProvider();

        private bool ValidateInput()
        {
            bool isValid = true;
            errorProvider.Clear();
            if (string.IsNullOrWhiteSpace(txtMaKH.Text))
            {
                errorProvider.SetError(txtMaKH, "Không được để trống mã khách hàng!");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(txtTenKH.Text))
            {
                errorProvider.SetError(txtTenKH, "Không được để trống tên khách hàng!");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(dateNgaySinhKH.Text))
            {
                errorProvider.SetError(dateNgaySinhKH, "Không được để trống ngày sinh!");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(txtDiaChi.Text))
            {
                errorProvider.SetError(txtDiaChi, "Không được để trống địa chỉ!");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(txtSdtKH.Text))
            {
                errorProvider.SetError(txtSdtKH, "Không được để trống số điện thoại!");
                isValid = false;
            }
            else if (!System.Text.RegularExpressions.Regex.IsMatch(txtSdtKH.Text, "^\\d{10}$"))
            {
                errorProvider.SetError(txtSdtKH, "Phải nhập 10 số");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(txtEmail.Text))
            {
                errorProvider.SetError(txtEmail, "Không được để trống email!");
                isValid = false;
            }
            else if (!txtEmail.Text.EndsWith("@gmail.com", StringComparison.OrdinalIgnoreCase))
            {
                errorProvider.SetError(txtEmail, "Nhãy nhập email đúng đuôi @gmail.com");
                isValid = false;
            }
            return isValid;
        }

        private bool IsDuplicateEmailOrPhone(string email, string sdt, string excludeMaKH = null)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = "SELECT COUNT(*) FROM KhachHang WHERE (Email = @Email OR SDT = @SDT)";
                if (!string.IsNullOrEmpty(excludeMaKH))
                {
                    query += " AND MaKhachHang <> @MaKhachHang";
                }
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@Email", email);
                cmd.Parameters.AddWithValue("@SDT", sdt);
                if (!string.IsNullOrEmpty(excludeMaKH))
                    cmd.Parameters.AddWithValue("@MaKhachHang", excludeMaKH);
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    int count = 0;
                    while (reader.Read())
                    {
                        count = reader.GetInt32(0);
                    }
                    return count > 0;
                }
            }
        }

        private void SetButtonStates(bool isAdding, bool isUpdating, bool isDeleting)
        {
            btnThem.Enabled = isAdding;
            btnThem.BackColor = System.Drawing.Color.FromArgb(0, 120, 215);
            if (!isAdding) btnThem.BackColor = System.Drawing.Color.LightGray;
            btnCapNhatKH.Enabled = isUpdating;
            btnCapNhatKH.BackColor = System.Drawing.Color.FromArgb(0, 120, 215);
            if (!isUpdating) btnCapNhatKH.BackColor = System.Drawing.Color.LightGray;
            btnXoa.Enabled = isDeleting;
            btnXoa.BackColor = System.Drawing.Color.IndianRed;
            if (!isDeleting) btnXoa.BackColor = System.Drawing.Color.LightGray;
        }

        private void dgvKhachHang_SelectionChanged(object sender, EventArgs e)
        {
            btnXoa.Enabled = dgvKhachHang.SelectedRows.Count == 1;
            btnCapNhatKH.Enabled = dgvKhachHang.SelectedRows.Count == 1;
            if (dgvKhachHang.SelectedRows.Count == 1)
            {
                var row = dgvKhachHang.SelectedRows[0];
                txtMaKH.Text = row.Cells["MaKhachHang"].Value?.ToString();
                txtTenKH.Text = row.Cells["HoTenKH"].Value?.ToString();
                dateNgaySinhKH.Text = row.Cells["NgaySinh"].Value?.ToString();
                txtDiaChi.Text = row.Cells["DiaChi"].Value?.ToString();
                txtSdtKH.Text = row.Cells["SDT"].Value?.ToString();
                txtEmail.Text = row.Cells["Email"].Value?.ToString();
                btnThem.Enabled = false;
                btnThem.BackColor = System.Drawing.Color.LightGray;
                btnCapNhatKH.BackColor = System.Drawing.Color.FromArgb(0, 120, 215);
                btnXoa.BackColor = System.Drawing.Color.IndianRed;
            }
            else
            {
                btnCapNhatKH.Enabled = false;
                btnCapNhatKH.BackColor = System.Drawing.Color.LightGray;
                btnXoa.Enabled = false;
                btnXoa.BackColor = System.Drawing.Color.LightGray;
                btnThem.Enabled = true;
                btnThem.BackColor = System.Drawing.Color.FromArgb(0, 120, 215);
            }
        }

        private void btnThem_Click(object sender, EventArgs e)
        {
            if (!ValidateInput())
                return;
            string maKH = txtMaKH.Text.Trim();
            string tenKH = txtTenKH.Text.Trim();
            string diaChi = txtDiaChi.Text.Trim();
            string sdt = txtSdtKH.Text.Trim();
            string email = txtEmail.Text.Trim();
            string ngaySinh = dateNgaySinhKH.Text.Trim();
            if (IsDuplicateEmailOrPhone(email, sdt))
            {
                MessageBox.Show("Số điện thoại hoặc email đã tồn tại");
                return;
            }
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                try
                {
                    conn.Open();
                    string insertQuery = @"INSERT INTO KhachHang (MaKhachHang, HoTenKH, NgaySinh, DiaChi, SDT, Email) VALUES (@MaKhachHang, @HoTenKH, @NgaySinh, @DiaChi, @SDT, @Email)";
                    SqlCommand cmd = new SqlCommand(insertQuery, conn);
                    cmd.Parameters.AddWithValue("@MaKhachHang", maKH);
                    cmd.Parameters.AddWithValue("@HoTenKH", tenKH);
                    cmd.Parameters.AddWithValue("@NgaySinh", ngaySinh);
                    cmd.Parameters.AddWithValue("@DiaChi", diaChi);
                    cmd.Parameters.AddWithValue("@SDT", sdt);
                    cmd.Parameters.AddWithValue("@Email", email);
                    cmd.ExecuteNonQuery();
                    MessageBox.Show("Thêm khách hàng thành công!");
                    LoadKhachHangData();
                    ClearInputFields();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi thêm khách hàng: " + ex.Message);
                }
            }
        }

        private void btnCapNhatKH_Click(object sender, EventArgs e)
        {
            if (dgvKhachHang.SelectedRows.Count == 1)
            {
                var confirm = MessageBox.Show("Bạn đang muốn cập nhật lại dữ liệu?", "Xác nhận cập nhật", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (confirm == DialogResult.Yes)
                {
                    string maKH = txtMaKH.Text.Trim();
                    string tenKH = txtTenKH.Text.Trim();
                    string diaChi = txtDiaChi.Text.Trim();
                    string sdt = txtSdtKH.Text.Trim();
                    string email = txtEmail.Text.Trim();
                    string ngaySinh = dateNgaySinhKH.Text.Trim();
                    if (IsDuplicateEmailOrPhone(email, sdt, maKH))
                    {
                        MessageBox.Show("Số điện thoại hoặc email đã tồn tại");
                        return;
                    }
                    using (SqlConnection conn = new SqlConnection(connectionString))
                    {
                        try
                        {
                            conn.Open();
                            string updateQuery = @"UPDATE KhachHang SET HoTenKH=@HoTenKH, NgaySinh=@NgaySinh, DiaChi=@DiaChi, SDT=@SDT, Email=@Email WHERE MaKhachHang=@MaKhachHang";
                            SqlCommand cmd = new SqlCommand(updateQuery, conn);
                            cmd.Parameters.AddWithValue("@MaKhachHang", maKH);
                            cmd.Parameters.AddWithValue("@HoTenKH", tenKH);
                            cmd.Parameters.AddWithValue("@NgaySinh", ngaySinh);
                            cmd.Parameters.AddWithValue("@DiaChi", diaChi);
                            cmd.Parameters.AddWithValue("@SDT", sdt);
                            cmd.Parameters.AddWithValue("@Email", email);
                            cmd.ExecuteNonQuery();
                            MessageBox.Show("Cập nhật khách hàng thành công!");
                            LoadKhachHangData();
                            // Chọn lại dòng vừa cập nhật
                            foreach (DataGridViewRow row in dgvKhachHang.Rows)
                            {
                                if (row.Cells["MaKhachHang"].Value?.ToString() == maKH)
                                {
                                    row.Selected = true;
                                    dgvKhachHang.CurrentCell = row.Cells[0];
                                    break;
                                }
                            }
                            ClearInputFields();
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show("Lỗi cập nhật khách hàng: " + ex.Message);
                        }
                    }
                }
            }
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (dgvKhachHang.SelectedRows.Count == 1)
            {
                var result = MessageBox.Show("Bạn có chắc muốn xóa không?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (result == DialogResult.Yes)
                {
                    string maKH = dgvKhachHang.SelectedRows[0].Cells["MaKhachHang"].Value?.ToString();
                    using (SqlConnection conn = new SqlConnection(connectionString))
                    {
                        try
                        {
                            conn.Open();
                            string deleteQuery = "DELETE FROM KhachHang WHERE MaKhachHang = @MaKhachHang";
                            SqlCommand cmd = new SqlCommand(deleteQuery, conn);
                            cmd.Parameters.AddWithValue("@MaKhachHang", maKH);
                            cmd.ExecuteNonQuery();
                            MessageBox.Show("Xóa khách hàng thành công!");
                            LoadKhachHangData();
                            ClearInputFields();
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show("Lỗi xóa khách hàng: " + ex.Message);
                        }
                    }
                }
            }
        }

        private void SetupAutoCompleteForSearch()
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                try
                {
                    conn.Open();
                    string query = "SELECT DISTINCT SDT FROM KhachHang WHERE SDT IS NOT NULL";
                    SqlCommand cmd = new SqlCommand(query, conn);
                    SqlDataReader reader = cmd.ExecuteReader();
                    AutoCompleteStringCollection sdtCollection = new AutoCompleteStringCollection();
                    while (reader.Read())
                    {
                        sdtCollection.Add(reader["SDT"].ToString());
                    }
                    reader.Close();
                    txtSearch.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                    txtSearch.AutoCompleteSource = AutoCompleteSource.CustomSource;
                    txtSearch.AutoCompleteCustomSource = sdtCollection;
                }
                catch (Exception ex)
                {
                    // Không cần báo lỗi khi autocomplete
                }
            }
        }

        private void txtSearch_TextChanged(object sender, EventArgs e)
        {
            string searchSDT = txtSearch.Text.Trim();
            if (string.IsNullOrEmpty(searchSDT))
            {
                LoadKhachHangData();
                return;
            }
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                try
                {
                    conn.Open();
                    string query = "SELECT * FROM KhachHang WHERE SDT LIKE @SDT";
                    SqlDataAdapter adapter = new SqlDataAdapter(query, conn);
                    adapter.SelectCommand.Parameters.AddWithValue("@SDT", "%" + searchSDT + "%");
                    DataTable dt = new DataTable();
                    adapter.Fill(dt);
                    dgvKhachHang.DataSource = dt;
                }
                catch (Exception ex)
                {
                    // Không cần báo lỗi khi tìm kiếm
                }
            }
        }

        public override void Refresh()
        {
            base.Refresh();
            SetupAutoCompleteForSearch();
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            LoadKhachHangData();
            SetupAutoCompleteForSearch();
            txtSearch.TextChanged += txtSearch_TextChanged;
        }

        private void btnIn_Click(object sender, EventArgs e)
        {
            // Nếu có dòng nào được chọn thì in các dòng được chọn, nếu không thì in toàn bộ bảng
            var rowsToPrint = dgvKhachHang.SelectedRows.Count > 0
                ? dgvKhachHang.SelectedRows.Cast<DataGridViewRow>().Where(r => !r.IsNewRow).ToList()
                : dgvKhachHang.Rows.Cast<DataGridViewRow>().Where(r => !r.IsNewRow).ToList();

            if (rowsToPrint.Count == 0)
            {
                MessageBox.Show("Không có dữ liệu để in.");
                return;
            }
            string filePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), $"KhachHang_DanhSach.pdf");
            try
            {
                var doc = new Document();
                doc.Info.Title = "Danh sách khách hàng";
                var section = doc.AddSection();
                section.PageSetup.TopMargin = "2cm";
                section.PageSetup.LeftMargin = "2.5cm";
                section.PageSetup.RightMargin = "2.5cm";
                doc.Styles[StyleNames.Normal].Font.Name = "Times New Roman";
                doc.Styles[StyleNames.Normal].Font.Size = 12;

                var title = section.AddParagraph("DANH SÁCH KHÁCH HÀNG");
                title.Format.Font.Size = 18;
                title.Format.Font.Bold = true;
                title.Format.Alignment = ParagraphAlignment.Center;
                title.Format.SpaceAfter = "0.5cm";

                // Tạo bảng căn giữa, wrap text
                var table = section.AddTable();
                table.Borders.Width = 0.75;
                table.Format.Alignment = ParagraphAlignment.Center;
                table.Rows.LeftIndent = 0;
                table.AddColumn("2.2cm"); // Mã KH
                table.AddColumn("3.2cm"); // Họ tên
                table.AddColumn("2.8cm"); // Ngày sinh
                table.AddColumn("4.2cm"); // Địa chỉ
                table.AddColumn("2.6cm"); // SĐT
                table.AddColumn("4.0cm"); // Email

                var header = table.AddRow();
                string[] headers = { "Mã KH", "Họ tên", "Ngày sinh", "Địa chỉ", "SĐT", "Email" };
                for (int i = 0; i < headers.Length; i++)
                {
                    var p = header.Cells[i].AddParagraph(headers[i]);
                    p.Format.Font.Bold = true;
                    p.Format.Alignment = ParagraphAlignment.Center;
                    header.Cells[i].Format.Alignment = ParagraphAlignment.Center;
                }

                foreach (var row in rowsToPrint)
                {
                    var r = table.AddRow();
                    r.Cells[0].AddParagraph(row.Cells["MaKhachHang"].Value?.ToString() ?? "").Format.Alignment = ParagraphAlignment.Left;
                    r.Cells[1].AddParagraph(row.Cells["HoTenKH"].Value?.ToString() ?? "").Format.Alignment = ParagraphAlignment.Left;
                    r.Cells[2].AddParagraph(row.Cells["NgaySinh"].Value?.ToString() ?? "").Format.Alignment = ParagraphAlignment.Left;
                    r.Cells[3].AddParagraph(row.Cells["DiaChi"].Value?.ToString() ?? "").Format.Alignment = ParagraphAlignment.Left;
                    r.Cells[4].AddParagraph(row.Cells["SDT"].Value?.ToString() ?? "").Format.Alignment = ParagraphAlignment.Left;
                    r.Cells[5].AddParagraph(row.Cells["Email"].Value?.ToString() ?? "").Format.Alignment = ParagraphAlignment.Left;
                    for (int i = 0; i < 6; i++)
                    {
                        r.Cells[i].Format.Alignment = ParagraphAlignment.Left;
                        // Enable word wrap for cell content
                        foreach (var para in r.Cells[i].Elements.OfType<Paragraph>())
                        {
                            para.Format.Alignment = ParagraphAlignment.Left;
                            para.Format.Font.Name = "Times New Roman";
                        }
                    }
                }

                section.AddParagraph("");
                section.AddParagraph("Người lập phiếu: ............................................................");
                section.AddParagraph("");
                section.AddParagraph("Chữ ký: ........................................................................");

                var pdfRenderer = new PdfDocumentRenderer(true);
                pdfRenderer.Document = doc;
                pdfRenderer.RenderDocument();
                pdfRenderer.PdfDocument.Save(filePath);

                MessageBox.Show($"Đã in danh sách khách hàng ra file {filePath}");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi in thông tin khách hàng: " + ex.Message);
            }
        }

        private void btnChonHet_Click(object sender, EventArgs e)
        {
            // Chọn tất cả các dòng trong DataGridView nhưng không đưa ra ngoài thông tin khách hàng
            foreach (DataGridViewRow row in dgvKhachHang.Rows)
            {
                row.Selected = true;
            }
        }

        private void panel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void lblAddressKH_Click(object sender, EventArgs e)
        {

        }
    }
}
