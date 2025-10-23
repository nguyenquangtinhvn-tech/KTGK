using KTGK.DAL.Models;
using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;

namespace KTGK
{
    public partial class frmSinhvien : Form
    {
        SqlConnection conn;
        SqlDataAdapter daLop, daSV;
        DataTable dtLop, dtSV;
        string connStr = @"Data Source=DESKTOP-NHTNTVU\MAY1;Initial Catalog=QuanLySV;Integrated Security=True";

        private bool isAdding = false;

        public frmSinhvien()
        {
            InitializeComponent();
        }

        private void frmSinhvien_Load(object sender, EventArgs e)
        {
            conn = new SqlConnection(connStr);
            LoadLop();
            LoadSinhVien();
            SetButtonState(false);
        }

        private void LoadLop()
        {
            using (SqlConnection conn = new SqlConnection(connStr))
            {
                conn.Open();
                string sql = "SELECT MaLop, TenLop FROM Lop";
                SqlDataAdapter da = new SqlDataAdapter(sql, conn);
                DataTable dt = new DataTable();
                da.Fill(dt);

                cboLop.DataSource = dt;
                cboLop.DisplayMember = "TenLop"; // Hiển thị tên lớp
                cboLop.ValueMember = "MaLop";    // Lưu giá trị mã lớp
            }
        }

        private void LoadSinhVien()
        {
            using (SqlConnection conn = new SqlConnection(connStr))
            {
                conn.Open();
                string sql = @"SELECT SV.MaSV, SV.HoTenSV, SV.NgaySinh, L.TenLop
                       FROM Sinhvien SV
                       JOIN Lop L ON SV.MaLop = L.MaLop";

                SqlDataAdapter da = new SqlDataAdapter(sql, conn);
                DataTable dt = new DataTable();
                da.Fill(dt);

                lvSinhvien.Items.Clear();

                foreach (DataRow row in dt.Rows)
                {
                    ListViewItem item = new ListViewItem(row["MaSV"].ToString());
                    item.SubItems.Add(row["HoTenSV"].ToString());
                    item.SubItems.Add(Convert.ToDateTime(row["NgaySinh"]).ToString("dd/MM/yyyy"));
                    item.SubItems.Add(row["TenLop"].ToString());
                    lvSinhvien.Items.Add(item);
                }
            }
        }


        private void HienThiThongTinChiTiet(ListViewItem item)
        {
            txtMaSV.Text = item.SubItems[0].Text;
            txtHotenSV.Text = item.SubItems[1].Text;

            if (DateTime.TryParse(item.SubItems[2].Text, out DateTime ngaySinh))
                dtNgaysinh.Value = ngaySinh;
            else
                dtNgaysinh.Value = DateTime.Now;

            cboLop.SelectedValue = item.SubItems[3].Text;
        }

        private void btThem_Click(object sender, EventArgs e)
        {
            isAdding = true;
            ClearInput();
            txtMaSV.Focus();
            SetButtonState(true);
            txtMaSV.ReadOnly = false;
        }

        private void ClearInput()
        {
            txtMaSV.Clear();
            txtHotenSV.Clear();
            if (cboLop.Items.Count > 0)
                cboLop.SelectedIndex = 0;
            dtNgaysinh.Value = DateTime.Now;
        }

        private void btLuu_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtMaSV.Text) || string.IsNullOrWhiteSpace(txtHotenSV.Text) || cboLop.SelectedValue == null)
            {
                MessageBox.Show("Vui lòng nhập đầy đủ Mã SV, Họ Tên và chọn Lớp!", "Lỗi nhập liệu", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string maSV = txtMaSV.Text.Trim();
            string hoTen = txtHotenSV.Text.Trim();
            DateTime ngaySinh = dtNgaysinh.Value;
            string maLop = cboLop.SelectedValue.ToString();

            try
            {
                if (isAdding)
                {
                    string checkSql = "SELECT COUNT(*) FROM Sinhvien WHERE MaSV = @MaSV";
                    SqlCommand checkCmd = new SqlCommand(checkSql, conn);
                    checkCmd.Parameters.AddWithValue("@MaSV", maSV);

                    conn.Open();
                    int count = (int)checkCmd.ExecuteScalar();
                    conn.Close();

                    if (count > 0)
                    {
                        MessageBox.Show("Mã sinh viên đã tồn tại! Vui lòng nhập mã khác.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    string sql = "INSERT INTO Sinhvien (MaSV, HoTenSV, NgaySinh, MaLop) VALUES (@MaSV, @HoTenSV, @NgaySinh, @MaLop)";
                    SqlCommand cmd = new SqlCommand(sql, conn);
                    cmd.Parameters.AddWithValue("@MaSV", maSV);
                    cmd.Parameters.AddWithValue("@HoTenSV", hoTen);
                    cmd.Parameters.AddWithValue("@NgaySinh", ngaySinh);
                    cmd.Parameters.AddWithValue("@MaLop", maLop);

                    conn.Open();
                    cmd.ExecuteNonQuery();
                    conn.Close();

                    MessageBox.Show("Thêm sinh viên thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    string sql = "UPDATE Sinhvien SET HoTenSV=@HoTenSV, NgaySinh=@NgaySinh, MaLop=@MaLop WHERE MaSV=@MaSV";
                    SqlCommand cmd = new SqlCommand(sql, conn);
                    cmd.Parameters.AddWithValue("@MaSV", maSV);
                    cmd.Parameters.AddWithValue("@HoTenSV", hoTen);
                    cmd.Parameters.AddWithValue("@NgaySinh", ngaySinh);
                    cmd.Parameters.AddWithValue("@MaLop", maLop);

                    conn.Open();
                    cmd.ExecuteNonQuery();
                    conn.Close();

                    MessageBox.Show("Cập nhật sinh viên thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                LoadSinhVien();
                ClearInput();
                SetButtonState(false);
                txtMaSV.ReadOnly = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi CSDL: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                if (conn.State == ConnectionState.Open)
                {
                    conn.Close();
                }
            }
        }


        private void btSua_Click(object sender, EventArgs e)
        {
            if (lvSinhvien.SelectedItems.Count == 0)
            {
                MessageBox.Show("Vui lòng chọn sinh viên cần sửa!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            isAdding = false;
            SetButtonState(true);
            txtMaSV.ReadOnly = true;
        }

        private void btXoa_Click(object sender, EventArgs e)
        {
            if (lvSinhvien.SelectedItems.Count == 0)
            {
                MessageBox.Show("Vui lòng chọn sinh viên cần xóa!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string ma = lvSinhvien.SelectedItems[0].SubItems[0].Text;
            string hoTen = lvSinhvien.SelectedItems[0].SubItems[1].Text;

            DialogResult result = MessageBox.Show($"Bạn có chắc chắn muốn xóa sinh viên {hoTen} ({ma})?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                try
                {
                    string sql = "DELETE FROM Sinhvien WHERE MaSV=@MaSV";
                    SqlCommand cmd = new SqlCommand(sql, conn);
                    cmd.Parameters.AddWithValue("@MaSV", ma);

                    conn.Open();
                    cmd.ExecuteNonQuery();
                    conn.Close();

                    MessageBox.Show("Xóa sinh viên thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LoadSinhVien();
                    ClearInput();
                    SetButtonState(false);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi khi xóa: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    if (conn.State == ConnectionState.Open)
                    {
                        conn.Close();
                    }
                }
            }
        }

        private void btKhong_Click(object sender, EventArgs e)
        {
            ClearInput();
            LoadSinhVien();
            SetButtonState(false);
            txtMaSV.ReadOnly = false;
        }

        private void lvSinhvien_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (lvSinhvien.SelectedItems.Count > 0)
            {
                ListViewItem item = lvSinhvien.SelectedItems[0];
                HienThiThongTinChiTiet(item);
                SetButtonState(false);
                txtMaSV.ReadOnly = true;
            }
        }

        private void btThoat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có chắc chắn muốn thoát khỏi Form?", "Xác nhận thoát", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                this.Close();
            }
        }

        private void SetButtonState(bool isOperationActive)
        {
            btThem.Enabled = !isOperationActive;
            btSua.Enabled = !isOperationActive && lvSinhvien.SelectedItems.Count > 0;
            btXoa.Enabled = !isOperationActive && lvSinhvien.SelectedItems.Count > 0;

            btLuu.Enabled = isOperationActive;
            btKhong.Enabled = isOperationActive;

            txtMaSV.ReadOnly = !isAdding && !isOperationActive;
            txtHotenSV.ReadOnly = !isOperationActive;
            dtNgaysinh.Enabled = isOperationActive;
            cboLop.Enabled = isOperationActive;

            lvSinhvien.Enabled = !isOperationActive;
        }
    }
}