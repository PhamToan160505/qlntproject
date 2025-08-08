using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using MigraDoc.DocumentObjectModel;
using MigraDoc.Rendering;

namespace DashBoarV2.USER
{
    public partial class AddUser : UserControl
    {
        public AddUser()
        {
            InitializeComponent();
            dgvUser.SelectionChanged += dgvUser_SelectionChanged;
            btnXoa.Enabled = false;
            btnXoa.Click += btnXoa_Click;
            btnThem.Click += btnThem_Click;
            btnCapNhatProfile.Click += btnCapNhatProfile_Click;
            btnCapNhatProfile.Enabled = false;
            btnCapNhatProfile.BackColor = System.Drawing.Color.LightGray;
            btnIn.Click += btnIn_Click;
            btnChon.Click += btnChon_Click;
        }

        private string connectionString = "Server=LAPTOP-LI3OEUOJ;Database=QuanLiNhaThuoc;Integrated Security=True;";

        private void LoadUserData()
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                try
                {
                    conn.Open();
                    string query = "SELECT * FROM NguoiDung";
                    SqlDataAdapter adapter = new SqlDataAdapter(query, conn);
                    DataTable dt = new DataTable();
                    adapter.Fill(dt);
                    dgvUser.DataSource = dt;
                    dgvUser.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi kết nối dữ liệu: " + ex.Message);
                }
            }
        }

        private void LoadChucVu()
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                try
                {
                    conn.Open();
                    string query = "SELECT DISTINCT ChucVu FROM NguoiDung WHERE ChucVu IS NOT NULL";
                    SqlCommand cmd = new SqlCommand(query, conn);
                    SqlDataReader reader = cmd.ExecuteReader();
                    cmbChucVu.Items.Clear();
                    while (reader.Read())
                    {
                        cmbChucVu.Items.Add(reader["ChucVu"].ToString());
                    }
                    reader.Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi tải chức vụ: " + ex.Message);
                }
            }
        }

        private void SetupAutoCompleteForSearchUser()
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                try
                {
                    conn.Open();
                    string query = "SELECT DISTINCT SDT FROM NguoiDung WHERE SDT IS NOT NULL";
                    SqlCommand cmd = new SqlCommand(query, conn);
                    SqlDataReader reader = cmd.ExecuteReader();
                    AutoCompleteStringCollection sdtCollection = new AutoCompleteStringCollection();
                    while (reader.Read())
                    {
                        sdtCollection.Add(reader["SDT"].ToString());
                    }
                    reader.Close();
                    txtSearchUser.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                    txtSearchUser.AutoCompleteSource = AutoCompleteSource.CustomSource;
                    txtSearchUser.AutoCompleteCustomSource = sdtCollection;
                }
                catch (Exception ex)
                {
                    // Không cần báo lỗi khi autocomplete
                }
            }
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            LoadChucVu();
            LoadUserData();
            SetupAutoCompleteForSearchUser();
            txtSearchUser.TextChanged += txtSearchUser_TextChanged;
        }

        private void txtSearchUser_TextChanged(object sender, EventArgs e)
        {
            string searchSDT = txtSearchUser.Text.Trim();
            if (string.IsNullOrEmpty(searchSDT))
            {
                LoadUserData();
                return;
            }
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                try
                {
                    conn.Open();
                    string query = "SELECT * FROM NguoiDung WHERE SDT LIKE @SDT";
                    SqlDataAdapter adapter = new SqlDataAdapter(query, conn);
                    adapter.SelectCommand.Parameters.AddWithValue("@SDT", "%" + searchSDT + "%");
                    DataTable dt = new DataTable();
                    adapter.Fill(dt);
                    dgvUser.DataSource = dt;
                }
                catch (Exception ex)
                {
                    // Không cần báo lỗi khi tìm kiếm
                }
            }
        }

        private void txtSoDienThoai_TextChanged(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void txtUserName_TextChanged(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void dtpNgaySinh_ValueChanged(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void txtMatKhauHienTaiProfile_TextChanged(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void txtEmail_TextChanged(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void txtHoTen_TextChanged(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void txtVaiTroNguoiDung_TextChanged(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void AddUser_Load(object sender, EventArgs e)
        {

        }

        private void label11_Click(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void label10_Click(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void label9_Click(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void label5_Click(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void label4_Click(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void label3_Click(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void label1_Click(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void btnHuyProfile_Click(object sender, EventArgs e)
        {
            // TODO: Add logic if needed
        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void dgvUser_SelectionChanged(object sender, EventArgs e)
        {
            btnXoa.Enabled = dgvUser.SelectedRows.Count == 1;
            if (dgvUser.SelectedRows.Count == 1)
            {
                var row = dgvUser.SelectedRows[0];
                txtMaNguoiDung.Text = row.Cells["MaNguoiDung"].Value?.ToString();
                txtTenDangNhap.Text = row.Cells["TenDangNhap"].Value?.ToString();
                txtMatKhauHienTaiProfile.Text = row.Cells["MatKhau"].Value?.ToString();
                txtHoTen.Text = row.Cells["HoTen"].Value?.ToString();
                cmbChucVu.Text = row.Cells["ChucVu"].Value?.ToString();
                txtEmail.Text = row.Cells["Email"].Value?.ToString();
                txtSoDienThoai.Text = row.Cells["SDT"].Value?.ToString();
                btnCapNhatProfile.Enabled = true;
                btnCapNhatProfile.BackColor = System.Drawing.Color.FromArgb(0, 120, 215); // xanh sáng
                btnThem.Enabled = false;
                btnThem.BackColor = System.Drawing.Color.LightGray;
            }
            else
            {
                btnCapNhatProfile.Enabled = false;
                btnCapNhatProfile.BackColor = System.Drawing.Color.LightGray;
                btnThem.Enabled = true;
                btnThem.BackColor = System.Drawing.Color.FromArgb(0, 120, 215); // xanh sáng
            }
        }

        private void ClearInputFields()
        {
            txtMaNguoiDung.Text = string.Empty;
            txtTenDangNhap.Text = string.Empty;
            txtMatKhauHienTaiProfile.Text = string.Empty;
            txtHoTen.Text = string.Empty;
            cmbChucVu.SelectedIndex = -1;
            txtEmail.Text = string.Empty;
            txtSoDienThoai.Text = string.Empty;
            errorProvider.Clear();
        }

        private void btnThem_Click(object sender, EventArgs e)
        {
            if (!ValidateInput())
                return;
            string maNguoiDung = txtMaNguoiDung.Text.Trim();
            string tenDangNhap = txtTenDangNhap.Text.Trim();
            string matKhau = txtMatKhauHienTaiProfile.Text.Trim();
            string hoTen = txtHoTen.Text.Trim();
            string chucVu = cmbChucVu.Text.Trim();
            string email = txtEmail.Text.Trim();
            string sdt = txtSoDienThoai.Text.Trim();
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
                    string insertQuery = @"INSERT INTO NguoiDung (MaNguoiDung, TenDangNhap, MatKhau, HoTen, ChucVu, Email, SDT) VALUES (@MaNguoiDung, @TenDangNhap, @MatKhau, @HoTen, @ChucVu, @Email, @SDT)";
                    SqlCommand cmd = new SqlCommand(insertQuery, conn);
                    cmd.Parameters.AddWithValue("@MaNguoiDung", maNguoiDung);
                    cmd.Parameters.AddWithValue("@TenDangNhap", tenDangNhap);
                    cmd.Parameters.AddWithValue("@MatKhau", matKhau);
                    cmd.Parameters.AddWithValue("@HoTen", hoTen);
                    cmd.Parameters.AddWithValue("@ChucVu", chucVu);
                    cmd.Parameters.AddWithValue("@Email", email);
                    cmd.Parameters.AddWithValue("@SDT", sdt);
                    cmd.ExecuteNonQuery();
                    MessageBox.Show("Thêm người dùng thành công!");
                    LoadUserData();
                    ClearInputFields();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi thêm người dùng: " + ex.Message);
                }
            }
        }

        private void btnCapNhatProfile_Click(object sender, EventArgs e)
        {
            if (dgvUser.SelectedRows.Count == 1)
            {
                var confirm = MessageBox.Show("Bạn đang muốn cập nhật lại dữ liệu?", "Xác nhận cập nhật", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (confirm == DialogResult.Yes)
                {
                    string maNguoiDung = txtMaNguoiDung.Text.Trim();
                    string tenDangNhap = txtTenDangNhap.Text.Trim();
                    string matKhau = txtMatKhauHienTaiProfile.Text.Trim();
                    string hoTen = txtHoTen.Text.Trim();
                    string chucVu = cmbChucVu.Text.Trim();
                    string email = txtEmail.Text.Trim();
                    string sdt = txtSoDienThoai.Text.Trim();
                    if (IsDuplicateEmailOrPhone(email, sdt, maNguoiDung))
                    {
                        MessageBox.Show("Số điện thoại hoặc email đã tồn tại");
                        return;
                    }
                    using (SqlConnection conn = new SqlConnection(connectionString))
                    {
                        try
                        {
                            conn.Open();
                            string updateQuery = @"UPDATE NguoiDung SET TenDangNhap=@TenDangNhap, MatKhau=@MatKhau, HoTen=@HoTen, ChucVu=@ChucVu, Email=@Email, SDT=@SDT WHERE MaNguoiDung=@MaNguoiDung";
                            SqlCommand cmd = new SqlCommand(updateQuery, conn);
                            cmd.Parameters.AddWithValue("@MaNguoiDung", maNguoiDung);
                            cmd.Parameters.AddWithValue("@TenDangNhap", tenDangNhap);
                            cmd.Parameters.AddWithValue("@MatKhau", matKhau);
                            cmd.Parameters.AddWithValue("@HoTen", hoTen);
                            cmd.Parameters.AddWithValue("@ChucVu", chucVu);
                            cmd.Parameters.AddWithValue("@Email", email);
                            cmd.Parameters.AddWithValue("@SDT", sdt);
                            cmd.ExecuteNonQuery();
                            MessageBox.Show("Cập nhật người dùng thành công!");
                            LoadUserData();
                            // Chọn lại dòng vừa cập nhật
                            foreach (DataGridViewRow row in dgvUser.Rows)
                            {
                                if (row.Cells["MaNguoiDung"].Value?.ToString() == maNguoiDung)
                                {
                                    row.Selected = true;
                                    dgvUser.CurrentCell = row.Cells[0];
                                    break;
                                }
                            }
                            ClearInputFields();
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show("Lỗi cập nhật: " + ex.Message);
                        }
                    }
                }
            }
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (dgvUser.SelectedRows.Count == 1)
            {
                var result = MessageBox.Show("Bạn có chắc muốn xóa không?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (result == DialogResult.Yes)
                {
                    string maNguoiDung = dgvUser.SelectedRows[0].Cells["MaNguoiDung"].Value?.ToString();
                    using (SqlConnection conn = new SqlConnection(connectionString))
                    {
                        try
                        {
                            conn.Open();
                            string deleteQuery = "DELETE FROM NguoiDung WHERE MaNguoiDung = @MaNguoiDung";
                            SqlCommand cmd = new SqlCommand(deleteQuery, conn);
                            cmd.Parameters.AddWithValue("@MaNguoiDung", maNguoiDung);
                            cmd.ExecuteNonQuery();
                            MessageBox.Show("Xóa người dùng thành công!");
                            LoadUserData();
                            ClearInputFields();
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show("Lỗi xóa người dùng: " + ex.Message);
                        }
                    }
                }
            }
        }

        private ErrorProvider errorProvider = new ErrorProvider();

        private bool IsDuplicateEmailOrPhone(string email, string sdt, string excludeMaNguoiDung = null)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = "SELECT COUNT(*) FROM NguoiDung WHERE (Email = @Email OR SDT = @SDT)";
                if (!string.IsNullOrEmpty(excludeMaNguoiDung))
                {
                    query += " AND MaNguoiDung <> @MaNguoiDung";
                }
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@Email", email);
                cmd.Parameters.AddWithValue("@SDT", sdt);
                if (!string.IsNullOrEmpty(excludeMaNguoiDung))
                    cmd.Parameters.AddWithValue("@MaNguoiDung", excludeMaNguoiDung);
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

        private bool ValidateInput()
        {
            bool isValid = true;
            errorProvider.Clear();
            if (string.IsNullOrWhiteSpace(txtMaNguoiDung.Text))
            {
                errorProvider.SetError(txtMaNguoiDung, "Không được để trống mã người dùng!");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(txtTenDangNhap.Text))
            {
                errorProvider.SetError(txtTenDangNhap, "Không được để trống tên đăng nhập!");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(txtMatKhauHienTaiProfile.Text))
            {
                errorProvider.SetError(txtMatKhauHienTaiProfile, "Không được để trống mật khẩu!");
                isValid = false;
            }
            else if (!System.Text.RegularExpressions.Regex.IsMatch(txtMatKhauHienTaiProfile.Text, "^[a-zA-Z0-9]{10}$"))
            {
                errorProvider.SetError(txtMatKhauHienTaiProfile, "Mật khẩu phải gồm đúng 10 ký tự chữ hoặc số");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(txtHoTen.Text))
            {
                errorProvider.SetError(txtHoTen, "Không được để trống họ tên!");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(cmbChucVu.Text))
            {
                errorProvider.SetError(cmbChucVu, "Không được để trống chức vụ!");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(txtSoDienThoai.Text))
            {
                errorProvider.SetError(txtSoDienThoai, "Không được để trống số điện thoại!");
                isValid = false;
            }
            else if (!System.Text.RegularExpressions.Regex.IsMatch(txtSoDienThoai.Text, "^\\d{10}$"))
            {
                errorProvider.SetError(txtSoDienThoai, "Phải nhập 10 số");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(txtEmail.Text))
            {
                errorProvider.SetError(txtEmail, "Không được để trống email!");
                isValid = false;
            }
            else if (!txtEmail.Text.EndsWith("@Example.com", StringComparison.OrdinalIgnoreCase))
            {
                errorProvider.SetError(txtEmail, "Email phải có đuôi @Example.com");
                isValid = false;
            }
            return isValid;
        }

        private void btnChon_Click(object sender, EventArgs e)
        {
            // Chọn tất cả các dòng trong DataGridView
            foreach (DataGridViewRow row in dgvUser.Rows)
            {
                row.Selected = true;
            }
        }

        private void btnIn_Click(object sender, EventArgs e)
        {
            // Nếu có dòng nào được chọn thì in các dòng được chọn, nếu không thì in toàn bộ bảng
            var rowsToPrint = dgvUser.SelectedRows.Count > 0
                ? dgvUser.SelectedRows.Cast<DataGridViewRow>().Where(r => !r.IsNewRow).ToList()
                : dgvUser.Rows.Cast<DataGridViewRow>().Where(r => !r.IsNewRow).ToList();

            if (rowsToPrint.Count == 0)
            {
                MessageBox.Show("Không có dữ liệu để in.");
                return;
            }
            string filePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), $"NguoiDung_DanhSach.pdf");
            try
            {
                var doc = new MigraDoc.DocumentObjectModel.Document();
                doc.Info.Title = "Danh sách người dùng";
                var section = doc.AddSection();
                section.PageSetup.TopMargin = "2cm";
                section.PageSetup.LeftMargin = "2.5cm";
                section.PageSetup.RightMargin = "2.5cm";
                doc.Styles[MigraDoc.DocumentObjectModel.StyleNames.Normal].Font.Name = "Times New Roman";
                doc.Styles[MigraDoc.DocumentObjectModel.StyleNames.Normal].Font.Size = 12;

                var title = section.AddParagraph("DANH SÁCH NGƯỜI DÙNG");
                title.Format.Font.Size = 18;
                title.Format.Font.Bold = true;
                title.Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Center;
                title.Format.SpaceAfter = "0.5cm";

                // Tạo bảng căn giữa, wrap text
                var table = section.AddTable();
                table.Borders.Width = 0.75;
                table.Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Center;
                table.Rows.LeftIndent = 0;
                table.AddColumn("2.2cm"); // Mã ND
                table.AddColumn("3.2cm"); // Tên đăng nhập
                table.AddColumn("3.2cm"); // Họ tên
                table.AddColumn("2.8cm"); // Chức vụ
                table.AddColumn("2.6cm"); // SĐT
                table.AddColumn("4.0cm"); // Email

                var header = table.AddRow();
                string[] headers = { "Mã ND", "Tên đăng nhập", "Họ tên", "Chức vụ", "SĐT", "Email" };
                for (int i = 0; i < headers.Length; i++)
                {
                    var p = header.Cells[i].AddParagraph(headers[i]);
                    p.Format.Font.Bold = true;
                    p.Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Center;
                    header.Cells[i].Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Center;
                }

                foreach (var row in rowsToPrint)
                {
                    var r = table.AddRow();
                    r.Cells[0].AddParagraph(row.Cells["MaNguoiDung"].Value?.ToString() ?? "").Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Left;
                    r.Cells[1].AddParagraph(row.Cells["TenDangNhap"].Value?.ToString() ?? "").Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Left;
                    r.Cells[2].AddParagraph(row.Cells["HoTen"].Value?.ToString() ?? "").Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Left;
                    r.Cells[3].AddParagraph(row.Cells["ChucVu"].Value?.ToString() ?? "").Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Left;
                    r.Cells[4].AddParagraph(row.Cells["SDT"].Value?.ToString() ?? "").Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Left;
                    r.Cells[5].AddParagraph(row.Cells["Email"].Value?.ToString() ?? "").Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Left;
                    for (int i = 0; i < 6; i++)
                    {
                        r.Cells[i].Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Left;
                        foreach (var para in r.Cells[i].Elements.OfType<MigraDoc.DocumentObjectModel.Paragraph>())
                        {
                            para.Format.Alignment = MigraDoc.DocumentObjectModel.ParagraphAlignment.Left;
                            para.Format.Font.Name = "Times New Roman";
                        }
                    }
                }

                section.AddParagraph("");
                section.AddParagraph("Người lập phiếu: ............................................................");
                section.AddParagraph("");
                section.AddParagraph("Chữ ký: ........................................................................");

                var pdfRenderer = new MigraDoc.Rendering.PdfDocumentRenderer(true);
                pdfRenderer.Document = doc;
                pdfRenderer.RenderDocument();
                pdfRenderer.PdfDocument.Save(filePath);

                MessageBox.Show($"Đã in danh sách người dùng ra file {filePath}");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi in thông tin người dùng: " + ex.Message);
            }
        }
    }
}
