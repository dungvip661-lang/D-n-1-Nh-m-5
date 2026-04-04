using DuAn1_Nhom4.BLL;
using DuAn1_Nhom4.GUI;
using DuAn1_Nhom4.Models;
using Microsoft.EntityFrameworkCore.Metadata.Internal;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace DuAn1_Nhom4
{
    public partial class QuanLySanPham : Form
    {
        GenericBLL<ChiTietSanPham> ctspBll = new GenericBLL<ChiTietSanPham>();
        GenericBLL<KichThuoc> ktBll = new GenericBLL<KichThuoc>();
        GenericBLL<MauSac> msBll = new GenericBLL<MauSac>();
        GenericBLL<ThuongHieu> thBll = new GenericBLL<ThuongHieu>();
        GenericBLL<NhaCungCap> nccBll = new GenericBLL<NhaCungCap>();
        public QuanLySanPham()
        {
            InitializeComponent();
            LoadDSSP();
            LoadDsKt();
            LoadDsMs();
            LoadTh();
            LoadKt();
            LoadMs();
            LoadNcc();
            rbConHang.Checked = true;
            btnLuuAddSP.Visible = false;
            btnLuuEditSP.Visible = false;
            btnHuyLuu.Visible = false;
        }
        #region Tab Thông Tin Sản Phẩm
        private void LoadDSSP()
        {
            var ds = ctspBll.GetAll(x => x.MaSpNavigation.MaNccNavigation, x => x.MaMauNavigation, x => x.MaKichThuocNavigation, x => x.MaSpNavigation.MaThuongHieuNavigation)
                .Select((x, Index) => new
                {
                    STT = Index + 1,
                    x.MaCtsp,
                    x.MaSpNavigation.TenSp,
                    x.DonGiaNhap,
                    x.SoLuong,
                    x.MaKichThuocNavigation?.TenKichThuoc,
                    x.MaSpNavigation.MaThuongHieuNavigation?.TenThuongHieu,
                    TenMau = x.MaMauNavigation?.TenMau,
                    x.MaSpNavigation.MaNccNavigation?.TenNcc,
                    x.MaSpNavigation.TrangThai
                }).ToList();
            dtgThongTinSP.DataSource = ds;
        }

        private void LoadKt()
        {
            var dskt = ktBll.GetAll();
            cbKichThuoc.DataSource = dskt;
            cbKichThuoc.DisplayMember = "TenKichThuoc";
            cbKichThuoc.ValueMember = "MaKichThuoc";
        }

        private void LoadMs()
        {
            // 1. Lấy dữ liệu mới nhất từ BLL
            var dsMs = msBll.GetAll();

            // 2. Tạm thời ngắt kết nối với nguồn cũ (Reset)
            cbMau.DataSource = null;

            // 3. Gán nguồn dữ liệu mới
            cbMau.DataSource = dsMs;
            cbMau.DisplayMember = "TenMau";
            cbMau.ValueMember = "MaMau";
        }

        private void LoadNcc()
        {
            var dsNcc = nccBll.GetAll();
            cbNcc.DataSource = dsNcc;
            cbNcc.DisplayMember = "TenNcc";
            cbNcc.ValueMember = "MaNcc";
        }
        private void Clear()
        {
            txtMa.Clear();
            txtTen.Clear();
            txtDonGia.Clear();
            txtSoLuong.Clear();
            txtTim.Clear();

            // Thêm phần này để các ô tự chọn quay về mục đầu tiên
            if (cbTH.Items.Count > 0) cbTH.SelectedIndex = 0;       // Thương hiệu
            if (cbMau.Items.Count > 0) cbMau.SelectedIndex = 0;     // Màu sắc
            if (cbKichThuoc.Items.Count > 0) cbKichThuoc.SelectedIndex = 0; // Kích thước
            if (cbNcc.Items.Count > 0) cbNcc.SelectedIndex = 0;    // Nhà cung cấp

            rbConHang.Checked = true; // Mặc định chọn trạng thái Còn hàng
        }
        private void addSp()
        {
            try
            {
                // 1. Kiểm tra dữ liệu số trước
                if (!decimal.TryParse(txtDonGia.Text, out decimal donGiaNhap) ||
                    !int.TryParse(txtSoLuong.Text, out int soLuong) ||
                    soLuong < 0 || donGiaNhap < 0)
                {
                    MessageBox.Show("Đơn giá và số lượng phải là số dương!", "Thông báo");
                    return;
                }

                if (string.IsNullOrWhiteSpace(txtTen.Text))
                {
                    MessageBox.Show("Vui lòng nhập tên sản phẩm!");
                    return;
                }

                // 2. TẠO MỚI SẢN PHẨM (Nếu bạn muốn tạo mới hoàn toàn)
                SanPham sp = new SanPham();
                sp.TenSp = txtTen.Text.Trim();
                sp.MaNcc = Convert.ToInt32(cbNcc.SelectedValue);
                sp.MaThuongHieu = Convert.ToInt32(cbTH.SelectedValue);
                sp.TrangThai = rbConHang.Checked ? "Còn hàng" : "Ngừng kinh doanh";

                // 3. TẠO CHI TIẾT SẢN PHẨM
                ChiTietSanPham ctsp = new ChiTietSanPham();
                ctsp.DonGiaNhap = donGiaNhap;
                ctsp.SoLuong = soLuong;
                ctsp.MaKichThuoc = Convert.ToInt32(cbKichThuoc.SelectedValue);
                ctsp.MaMau = Convert.ToInt32(cbMau.SelectedValue);

                // Gán mối quan hệ: Chi tiết này thuộc về sản phẩm vừa tạo
                ctsp.MaSpNavigation = sp;

                // 4. LƯU (Gọi thông qua BLL của Chi tiết sản phẩm)
                ctspBll.Add(ctsp);

                LoadDSSP();
                Clear();
                MessageBox.Show("Thêm sản phẩm và chi tiết thành công!");
            }
            catch (Exception ex)
            {
                // Hiện lỗi chi tiết nhất từ SQL Server để Debug
                var inner = ex.InnerException != null ? ex.InnerException.Message : ex.Message;
                MessageBox.Show("Lỗi Database: " + inner);
            }
        }
        private void deleteSp()
        {
            try
            {
                // Kiểm tra nếu không nhập mã
                if (string.IsNullOrWhiteSpace(txtMa.Text))
                {
                    MessageBox.Show("Vui lòng chọn dữ liệu cần xóa!");
                    return;
                }

                int id = int.Parse(txtMa.Text);

                var timId = ctspBll.GetById(id);

                if (timId == null)
                {
                    MessageBox.Show("Không tìm thấy sản phẩm cần xóa!");
                    return;
                }

                // Xác nhận xóa
                DialogResult result = MessageBox.Show(
                    "Bạn có chắc chắn muốn xóa không?",
                    "Xác nhận xóa",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning
                );

                if (result == DialogResult.No)
                    return;

                ctspBll.Delete(id);
                LoadDSSP();
                Clear();

                MessageBox.Show("Xóa thành công!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }

        private void editSp()
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtMa.Text))
                {
                    MessageBox.Show("Vui lòng chọn dữ liệu cần sửa!");
                    return;
                }

                int id = int.Parse(txtMa.Text);
                var timId = ctspBll.GetById(id);

                if (timId == null)
                {
                    MessageBox.Show("Không tìm thấy sản phẩm cần sửa!");
                    return;
                }

                if (string.IsNullOrWhiteSpace(txtTen.Text) ||
                    !decimal.TryParse(txtDonGia.Text, out decimal donGiaNhap) ||
                    !int.TryParse(txtSoLuong.Text, out int soLuong))
                {
                    MessageBox.Show("Vui lòng nhập đúng và đầy đủ thông tin!");
                    return;
                }
                if (int.TryParse(txtSoLuong.Text, out int value))
                {
                    if (value < 0)
                    {
                        MessageBox.Show("Không được nhập số âm!");
                        return;
                    }
                }
                if (int.TryParse(txtSoLuong.Text, out int ok))
                {
                    if (ok < 0)
                    {
                        MessageBox.Show("Không được nhập số âm!");
                        return;
                    }
                }

                // Cập nhật dữ liệu
                timId.MaSpNavigation.TenSp = txtTen.Text.Trim();
                timId.DonGiaNhap = donGiaNhap;
                timId.SoLuong = soLuong;

                // Gán ID, không gán tên
                timId.MaKichThuoc = Convert.ToInt32(cbKichThuoc.SelectedValue);
                timId.MaSpNavigation.MaThuongHieu = Convert.ToInt32(cbTH.SelectedValue);
                timId.MaMau = Convert.ToInt32(cbMau.SelectedValue);
                timId.MaSpNavigation.MaNcc = Convert.ToInt32(cbNcc.SelectedValue);
                timId.MaSpNavigation.TrangThai = rbConHang.Checked ? "Còn hàng" : "Ngừng kinh doanh";

                ctspBll.Update(timId);
                LoadDSSP();
                Clear();

                MessageBox.Show("Sửa thành công!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }

        private void findSp()
        {
            string keyword = txtTim.Text.Trim().ToLower();
            var danhSach = ctspBll.GetAll(x => x.MaSpNavigation);

            var ketQua = danhSach.Where(x =>
                x.MaSpNavigation.TenSp.ToLower().Contains(keyword) ||
                x.MaSpNavigation.MaThuongHieuNavigation.TenThuongHieu.ToString().ToLower().Contains(keyword) ||
                x.MaSpNavigation.MaNccNavigation.TenNcc.ToString().ToLower().Contains(keyword)
            ).Select((x, Index) => new
            {
                STT = Index + 1,
                x.MaCtsp,
                x.MaSpNavigation.TenSp,
                x.DonGiaNhap,
                x.SoLuong,
                x.MaKichThuocNavigation?.TenKichThuoc,
                x.MaSpNavigation.MaThuongHieuNavigation?.TenThuongHieu,
                x.MaMauNavigation?.TenMau,
                x.MaSpNavigation.MaNccNavigation?.TenNcc,
                x.MaSpNavigation.TrangThai
            }).ToList();

            // Hiển thị lên DataGridView
            dtgThongTinSP.DataSource = ketQua;
        }


        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void QuanLySanPham_Load(object sender, EventArgs e)
        {
            // 1. Tải dữ liệu ban đầu
            LoadKt(); LoadMs(); LoadTh(); LoadNcc(); LoadDSSP();

            // 2. Lấy thông tin vai trò (Sử dụng cả MaVaiTro hoặc ChucVu tùy theo logic của bạn)
            int maVaiTro = Program.MaVaiTroDangNhap;
            string chucVu = Program.ChucVuDangNhap;

            // 3. Thực hiện phân quyền cho NHÂN VIÊN BÁN HÀNG
            // Giả sử mã vai trò của nhân viên bán hàng là 3 (hoặc kiểm tra theo tên chức vụ)
            if (maVaiTro != 1 && maVaiTro != 2)
            {
                // Ẩn các nút thao tác dữ liệu
                btnThem.Visible = false;
                btnSua.Visible = false;
                btnXoa.Visible = false;
                btnLamMoi.Visible = true;

                // --- PHẦN QUAN TRỌNG: ẨN TAB MÀU & KÍCH THƯỚC ---
                // Giả sử TabControl của bạn tên là tabControl1 
                // Và TabPage chứa Màu/Kích thước tên là tpMauKichThuoc (hoặc tabControl1.TabPages[1])
                if (tabControl1.TabPages.Contains(tabThuocTinh))
                {
                    tabControl1.TabPages.Remove(tabThuocTinh);
                }

                // Khóa các ô nhập liệu ở Tab Sản phẩm để chỉ cho phép XEM
                ThietLapCheDoChinhSua(false);

                // Chặn thêm các ComboBox nếu hàm ThietLapCheDoChinhSua chưa làm
                txtTen.ReadOnly = true;
                txtDonGia.ReadOnly = true;
                txtSoLuong.ReadOnly = true;
                cbKichThuoc.Enabled = false;
                cbMau.Enabled = false;
            }
        }
        private void PhanQuyenNguoiDung()
        {
            // Lấy ID vai trò từ hệ thống đăng nhập của bạn
            int vaiTro = Program.MaVaiTroDangNhap;

            // Nếu là Kiểm kho (3) hoặc Bán hàng (4)
            if (vaiTro == 3 || vaiTro == 4)
            {
                // Ẩn các nút thao tác dữ liệu
                btnThem.Visible = false;
                btnSua.Visible = false;
                btnXoa.Visible = false;
                btnLamMoi.Visible = true; // Vẫn cho làm mới để cập nhật bảng

                // Khóa các ô nhập liệu (ReadOnly) để chỉ cho phép xem
                txtMa.ReadOnly = true;
                txtTen.ReadOnly = true;
                txtDonGia.ReadOnly = true;
                txtSoLuong.ReadOnly = true;

                // Khóa các ComboBox
                cbTH.Enabled = false;
                cbMau.Enabled = false;
                cbKichThuoc.Enabled = false;
                cbNcc.Enabled = false;

                // Khóa các RadioButton trạng thái
                rbConHang.Enabled = false;
                rbNgung.Enabled = false;
            }
            else
            {
                // Quản trị viên (1) và Quản lý kho (2) thì hiện đầy đủ
                btnThem.Visible = true;
                btnSua.Visible = true;
                btnXoa.Visible = true;
            }
        }

        private void btnThem_Click(object sender, EventArgs e)
        {
            // 1. GỌI HÀM CLEAR NGAY ĐẦU TIÊN
            Clear();

            // 2. Tự động sinh mã mới cho sản phẩm sắp thêm
            txtMa.Text = SinhMaTuDong();
            txtMa.ReadOnly = true;
            txtMa.Enabled = false; // Khóa mã lại không cho sửa tay

            // 3. MỞ KHÓA các ô để nhập liệu (Giống bên Nhân viên)
            txtTen.ReadOnly = false;
            txtDonGia.ReadOnly = false;
            txtSoLuong.ReadOnly = false;

            // 4. MỞ KHÓA các ô tự chọn bên phải
            cbTH.Enabled = true;
            cbMau.Enabled = true;
            cbKichThuoc.Enabled = true;
            cbNcc.Enabled = true;

            // 5. Điều khiển các nút bấm (Ẩn Thêm/Sửa/Xóa, Hiện Lưu/Hủy)
            btnHuyLuu.Visible = true;
            btnLuuAddSP.Visible = true;

            btnThem.Visible = false;
            btnSua.Visible = false;
            btnXoa.Visible = false;
            btnLamMoi.Visible = false;

            // Đưa con trỏ chuột vào ô Tên để bắt đầu gõ luôn cho nhanh
            txtTen.Focus();
        }
        // Giả sử hàm này lấy mã mới dựa trên số lượng sản phẩm hiện có hoặc số lớn nhất trong DB
        private string SinhMaTuDong()
        {
            // 1. Kết nối DB và đếm số lượng sản phẩm (Ví dụ đơn giản)
            // 2. Logic: "SP" + (Số lượng + 1)
            // Ở đây mình ví dụ logic tạo mã theo thời gian để đảm bảo không trùng:
            return "SP" + DateTime.Now.ToString("yyyyMMddHHmmss");

            // Hoặc nếu bạn muốn số thứ tự (SP001, SP002), bạn cần viết 1 câu truy vấn 
            // "SELECT MAX(MaSP) FROM SanPham" rồi xử lý chuỗi.
        }
        private void btnSua_Click(object sender, EventArgs e)
        {
            txtTen.ReadOnly = false;
            txtDonGia.ReadOnly = false;
            txtSoLuong.ReadOnly = false;

            btnHuyLuu.Visible = true;
            btnLuuEditSP.Visible = true;

            btnThem.Visible = false;
            btnSua.Visible = false;
            btnXoa.Visible = false;
            btnLamMoi.Visible = false;      // Thương hiệu
            cbTH.Enabled = true;       // Thương hiệu
            cbMau.Enabled = true;   // Màu sắc
            cbKichThuoc.Enabled = true; // Kích thước
            cbNcc.Enabled = true;      // Nhà cung cấp
        }
        private void btnLuuAddSP_Click(object sender, EventArgs e)
        {
            addSp();
        }
        private void btnXoa_Click(object sender, EventArgs e)
        {
            deleteSp();
        }
        private void btnLuuEditSP_Click(object sender, EventArgs e)
        {
            editSp();
        }
        private void btnHuyLuu_Click(object sender, EventArgs e)
        {

            txtTen.ReadOnly = true;
            txtDonGia.ReadOnly = true;
            txtSoLuong.ReadOnly = true;

            btnHuyLuu.Visible = false;
            btnLuuEditSP.Visible = false;
            btnLuuAddSP.Visible = false;

            btnThem.Visible = true;
            btnSua.Visible = true;
            btnXoa.Visible = true;
            btnLamMoi.Visible = true;

            allowCellClick = true;
        }
        private bool allowCellClick = true;

        private void dtgThongTinSP_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            // 1. Kiểm tra điều kiện click hợp lệ
            if (!allowCellClick || e.RowIndex < 0) return;

            try
            {
                DataGridViewRow row = dtgThongTinSP.Rows[e.RowIndex];
                int maVaiTro = Program.MaVaiTroDangNhap; // Lấy mã vai trò từ hệ thống đăng nhập

                // 2. Đổ dữ liệu cơ bản lên các điều khiển
                txtMa.Text = row.Cells["MaCtsp"].Value?.ToString();
                txtTen.Text = row.Cells["TenSp"].Value?.ToString();
                txtSoLuong.Text = row.Cells["SoLuong"].Value?.ToString();
                cbKichThuoc.Text = row.Cells["TenKichThuoc"].Value?.ToString();
                cbMau.Text = row.Cells["TenMau"].Value?.ToString();
                cbTH.Text = row.Cells["TenThuongHieu"].Value?.ToString();
                cbNcc.Text = row.Cells["TenNcc"].Value?.ToString();

                // 3. Phân quyền hiển thị đơn giá (Chỉ bán hàng mới bị giới hạn)
                if (maVaiTro == 4) // Nhân viên bán hàng
                {
                    // Nếu bạn có cột giá bán riêng thì lấy cột đó, nếu không thì hiển thị giá nhập nhưng khóa lại
                    txtDonGia.Text = row.Cells["DonGiaNhap"].Value?.ToString();
                    // labelDonGia.Text = "Giá niêm yết"; // Tùy chọn đổi nhãn hiển thị
                }
                else
                {
                    txtDonGia.Text = row.Cells["DonGiaNhap"].Value?.ToString();
                }

                // 4. Gán RadioButton theo trạng thái
                string trangThai = row.Cells["TrangThai"].Value?.ToString();
                rbConHang.Checked = (trangThai == "Còn hàng");
                rbNgung.Checked = (trangThai == "Ngừng kinh doanh");

                // 5. Khóa/Mở khóa chỉnh sửa ngay tại đây để an toàn tuyệt đối
                // Chỉ Quản trị viên (1) và Quản lý kho (2) mới được quyền sửa
                bool coQuyenSua = (maVaiTro == 1 || maVaiTro == 2);
                ThietLapCheDoChinhSua(coQuyenSua);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Có lỗi khi hiển thị chi tiết: " + ex.Message, "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // Hàm phụ trợ để khóa/mở các ô nhập liệu nhanh
        private void ThietLapCheDoChinhSua(bool allows)
        {
            txtTen.ReadOnly = !allows;
            txtDonGia.ReadOnly = !allows;
            txtSoLuong.ReadOnly = !allows;
            cbTH.Enabled = allows;
            cbMau.Enabled = allows;
            cbKichThuoc.Enabled = allows;
            cbNcc.Enabled = allows;
            rbConHang.Enabled = allows;
            rbNgung.Enabled = allows;
        }

        private void btnLamMoi_Click(object sender, EventArgs e)
        {
            Clear();
        }

        private void txtTim_TextChanged(object sender, EventArgs e)
        {
            findSp();
        }
        #endregion
        #region Tab Thuộc Tính Sản Phẩm
        private void LoadDsKt()
        {
            var dsKt = ktBll.GetAll()
                .Select((x, Index) => new
                {
                    STT = Index + 1,
                    x.MaKichThuoc,
                    x.TenKichThuoc
                }).ToList();
            dgvKt.DataSource = dsKt;
        }

        private void LoadDsMs()
        {
            var dsMs = msBll.GetAll()
                .Select((x, Index) => new
                {
                    STT = Index + 1,
                    x.MaMau,
                    x.TenMau
                }).ToList();
            dgvMs.DataSource = dsMs;
        }

        private void Clear2()
        {
            txbKt.Clear();
            txbMs.Clear();
        }
        private void AddKt()
        {
            try
            {
                string tenKt = txbKt.Text.Trim();
                if (string.IsNullOrWhiteSpace(tenKt))
                {
                    MessageBox.Show("Vui lòng nhập kích thước!");
                    return;
                }

                if (ktBll.Exists(x => x.TenKichThuoc.ToLower() == tenKt.ToLower()))
                {
                    MessageBox.Show("Kích thước này đã tồn tại!");
                    return;
                }

                ktBll.Add(new KichThuoc { TenKichThuoc = tenKt });
                LoadDsKt();
                txbKt.Clear();
                MessageBox.Show("Thêm kích thước thành công!");
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }
        private void AddMs()
        {
            try
            {
                string tenMoi = txbMs.Text.Trim();
                if (string.IsNullOrWhiteSpace(tenMoi))
                {
                    MessageBox.Show("Vui lòng nhập tên màu sắc!");
                    return;
                }

                // Kiểm tra trùng lặp (không phân biệt hoa thường)
                if (msBll.Exists(x => x.TenMau.ToLower() == tenMoi.ToLower()))
                {
                    MessageBox.Show("Tên màu này đã tồn tại!");
                    return;
                }

                Models.MauSac ms = new Models.MauSac { TenMau = tenMoi };
                msBll.Add(ms);

                LoadMs();
                Clear2(); // Hoặc txbMs.Clear();
                MessageBox.Show("Thêm màu sắc thành công!");
            }
            catch (Exception ex) { MessageBox.Show("Lỗi: " + ex.Message); }
        }

        private void editMs()
        {
            try
            {
                if (dgvMs.CurrentRow == null) return;

                int ma = int.Parse(dgvMs.CurrentRow.Cells["MaMau"].Value.ToString());
                var mau = msBll.GetById(ma);

                // SỬA: Phải lấy từ txbMs
                mau.TenMau = txbMs.Text.Trim();

                msBll.Update(mau);
                LoadMs();
                MessageBox.Show("Sửa màu sắc thành công!");
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        private void deleteMs()
        {
            try
            {
                if (dgvMs.CurrentRow == null) return;
                int ma = int.Parse(dgvMs.CurrentRow.Cells["MaMau"].Value.ToString());

                if (MessageBox.Show("Bạn có chắc muốn xóa màu này?", "Xác nhận", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    // SỬA: Dùng msBll thay vì ktBll
                    msBll.Delete(ma);
                    LoadMs();
                    MessageBox.Show("Xóa thành công!");
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }
        private void editKt()
        {
            try
            {
                if (dgvKt.Rows.Count == 0)
                {
                    MessageBox.Show($"Vui lòng chọn dòng cần sửa!");
                    return;
                }

                var duLieu = int.Parse(dgvKt.CurrentRow.Cells["MaKichThuoc"].Value.ToString());
                var timDuLieu = ktBll.GetById(duLieu);

                timDuLieu.TenKichThuoc = txbKt.Text.Trim();

                ktBll.Update(timDuLieu);
                LoadDsKt();
                Clear2();
                MessageBox.Show($"Sửa thành công!");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

        }

        private void deleteKt()
        {
            try
            {
                if (dgvKt.RowCount == 0)
                {
                    MessageBox.Show($"Vui lòng chọn dòng cần xóa!");
                    return;
                }
                int maKichThuoc = int.Parse(dgvKt.CurrentRow.Cells["MaKichThuoc"].Value.ToString());
                var timMa = ktBll.GetById(maKichThuoc);

                var confirm = MessageBox.Show("Bạn có chắc chắn muốn xóa?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (confirm == DialogResult.No) return;

                ktBll.Delete(maKichThuoc);
                LoadDsKt();

                MessageBox.Show($"Xóa thành công!");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi xảy ra: " + ex.Message);
            }

        }
        #endregion

        private void btnAddKt_Click(object sender, EventArgs e)
        {
            AddKt();
        }

        private void btnEditKt_Click(object sender, EventArgs e)
        {
            editKt();
        }

        private void btnDeleteKt_Click(object sender, EventArgs e)
        {
            deleteKt();
        }

        private void btnAddMs_Click(object sender, EventArgs e)
        {
            AddMs();    // Gọi hàm thêm vào DB
            LoadMs();   // PHẢI CÓ: Gọi lại hàm này để đổ dữ liệu mới từ DB lên ComboBox/Grid
            LoadDSSP(); // (Nếu cần) Cập nhật lại bảng danh sách sản phẩm
        }

        private void btnEditMs_Click(object sender, EventArgs e)
        {
            editMs();
        }

        private void btnDeleteMs_Click(object sender, EventArgs e)
        {
            deleteMs();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            Clear2();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Clear2();
        }

        private void dgvKt_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void dgvKt_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                txbKt.Text = dgvKt.Rows[e.RowIndex].Cells["TenKichThuoc"].Value.ToString();
            }
        }

        private void dgvMs_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                txbMs.Text = dgvMs.Rows[e.RowIndex].Cells["TenMau"].Value.ToString();
            }
        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void label7_Click(object sender, EventArgs e)
        {

        }

        private void txtMa_TextChanged(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void txtDonGia_TextChanged(object sender, EventArgs e)
        {

        }

        private void cbTH_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void dgvMs_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
        private void LoadTh()
        {
            var dsThuongHieu = thBll.GetAll()
                .Select((x, Index) => new
                {
                    STT = Index + 1,
                    x.MaThuongHieu,
                    x.TenThuongHieu
                }).ToList();

            // Đổ vào ComboBox
            cbTH.DataSource = dsThuongHieu;
            cbTH.DisplayMember = "TenThuongHieu";
            cbTH.ValueMember = "MaThuongHieu";

            // Đổ vào DataGridView
            dataGridView1.DataSource = null;
            dataGridView1.DataSource = dsThuongHieu;
        }
        private void AddTH()
        {
            try
            {
                // Sử dụng tên ô nhập hiện tại của bạn (nếu chưa đổi được sang cbTH thì dùng textBox1)
                string tenTH = textBox1.Text.Trim();

                if (string.IsNullOrWhiteSpace(tenTH))
                {
                    MessageBox.Show("Vui lòng nhập tên thương hiệu!");
                    return;
                }

                // Tạo đối tượng và gọi hàm Add (dùng thBll thay vì thuongHieuBLL)
                var th = new ThuongHieu { TenThuongHieu = tenTH };
                thBll.Add(th); // Gọi trực tiếp, không để trong if

                MessageBox.Show("Thêm thương hiệu thành công!");
                LoadTh(); // Cập nhật lại danh sách
                textBox1.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }

        private void EditTH()
        {
            try
            {
                if (cbTH.SelectedValue == null) return;
                int id = int.Parse(cbTH.SelectedValue.ToString());

                var th = thBll.GetById(id);
                th.TenThuongHieu = cbTH.Text.Trim();

                thBll.Update(th);
                LoadTh();
                MessageBox.Show("Cập nhật thương hiệu thành công!");
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }
        private void DeleteTH()
        {
            if (cbTH.SelectedValue != null && int.TryParse(cbTH.SelectedValue.ToString(), out int id))
            {
                // Sửa chỗ này: Gọi hàm trực tiếp
                thBll.Delete(id);
                MessageBox.Show("Đã xóa thương hiệu!");
                LoadTh();
            }
        }
        private void ClearTH()
        {
            cbTH.SelectedIndex = -1;
            cbTH.Text = "";
        }
        // --- PHẦN SỰ KIỆN CHO CÁC NÚT THƯƠNG HIỆU ---

        // Nút Thêm Thương hiệu (Button 6)
        private void button6_Click(object sender, EventArgs e)
        {
            AddTH();      // Gọi hàm xử lý thêm
            LoadDSSP();   // Cập nhật lại bảng danh sách sản phẩm (nếu có hiển thị cột Thương hiệu)
        }

        // Nút Sửa Thương hiệu (Button 5)
        private void button5_Click(object sender, EventArgs e)
        {
            // Xác nhận trước khi sửa
            var res = MessageBox.Show("Bạn có chắc chắn muốn sửa thương hiệu này?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (res == DialogResult.Yes)
            {
                EditTH();
                LoadDSSP();
            }
        }

        // Nút Xóa Thương hiệu (Button 4)
        private void button4_Click(object sender, EventArgs e)
        {
            // Xác nhận trước khi xóa
            var res = MessageBox.Show("Xóa thương hiệu có thể ảnh hưởng đến sản phẩm liên quan. Bạn vẫn muốn xóa?", "Cảnh báo", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (res == DialogResult.Yes)
            {
                DeleteTH();
                LoadDSSP();
            }
        }

        // Nút Làm mới Thương hiệu (Button 3)
        private void button3_Click(object sender, EventArgs e)
        {
            cbTH.SelectedIndex = -1;
            cbTH.Text = "";
        }

        private void dataGridView1_RowPrePaint(object sender, DataGridViewRowPrePaintEventArgs e)
        {
            // Lấy đối tượng DataGridView
            var grid = sender as DataGridView;

            // Tính toán số thứ tự (Index bắt đầu từ 0 nên phải cộng thêm 1)
            string rowIdx = (e.RowIndex + 1).ToString();

            // Cấu hình định dạng chữ (căn giữa)
            var centerFormat = new StringFormat()
            {
                Alignment = StringAlignment.Center,
                LineAlignment = StringAlignment.Center
            };

            // Xác định vị trí hình chữ nhật để vẽ số (nằm ở cột đầu tiên bên trái)
            var headerBounds = new Rectangle(e.RowBounds.Left, e.RowBounds.Top, grid.RowHeadersWidth, e.RowBounds.Height);

            // Thực hiện vẽ số
            e.Graphics.DrawString(rowIdx, this.Font, SystemBrushes.ControlText, headerBounds, centerFormat);
        }
    }
}

