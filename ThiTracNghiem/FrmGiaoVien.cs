using DevExpress.XtraEditors;
using DevExpress.XtraGrid.Views.Grid;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ThiTracNghiem
{
    public partial class FrmGiaoVien : Form
    {
        private Boolean isThem = false;
        private Boolean isSua = false;
        private Stack<Recovery> stackUndo = new Stack<Recovery>();
        private Stack<Recovery> stackRedo = new Stack<Recovery>();
        private String beforeUpdateString;

        public FrmGiaoVien()
        {
            InitializeComponent();
        }

        private void FrmGiaoVien_Load(object sender, EventArgs e)
        {
            DS.EnforceConstraints = false;

            // Cấp "chìa khóa" cho từng TableAdapter giống bên FrmKhoa
            // NOTE: use KHOA table adapter (tbKhoaADT) instead of DSKHOA so we reuse the same stored-procedure-backed
            // source as FrmKhoa. Then rewire the binding sources so the teacher list groups by KHOA correctly.
            this.tbKhoaADT.Connection.ConnectionString = Program.connstr;
            this.tbLopADT.Connection.ConnectionString = Program.connstr;
            this.tbBoDeADT.Connection.ConnectionString = Program.connstr;
            this.tbGVDKyADT.Connection.ConnectionString = Program.connstr;
            this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;

            // Fill dữ liệu
            try
            {
                // Fill KHOA (use same source as FrmKhoa)
                this.tbKhoaADT.Fill(this.DS.KHOA);

                // Re-bind the combo and relation binding sources to use KHOA table
                this.bdsKhoa.DataSource = this.DS;
                this.bdsKhoa.DataMember = "KHOA";

                // Configure department combo to use KHOA table (data may be populated by FrmKhoa)
                this.cbbTenKhoa.DisplayMember = "TENKH";
                this.cbbTenKhoa.ValueMember = "MAKH";
                // Bind the ComboBox to the departments binding source so it shows items
                this.cbbTenKhoa.DataSource = this.bdsKhoa;

                // Fill remaining tables first so GIAOVIEN/MAKH exist before control bindings are created
                this.tbLopADT.Fill(this.DS.LOP);
                this.tbBoDeADT.Fill(this.DS.BODE);
                this.tbGVDKyADT.Fill(this.DS.GIAOVIEN_DANGKY);
                this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);

                // Bind teachers to the GIAOVIEN table
                this.bdsGiaoVien.DataSource = this.DS;
                this.bdsGiaoVien.DataMember = "GIAOVIEN";

                // Recreate control bindings (create bindings after GIAOVIEN is loaded)
                this.cbbTenKhoa.DataBindings.Clear();
                this.cbbTenKhoa.DataBindings.Add("SelectedValue", this.bdsGiaoVien, "MAKH", true, DataSourceUpdateMode.OnPropertyChanged);

                this.txtMaKhoa.DataBindings.Clear();
                this.txtMaKhoa.DataBindings.Add("EditValue", this.bdsGiaoVien, "MAKH", true, DataSourceUpdateMode.OnPropertyChanged);

                // Ensure text controls bound to GIAOVIEN columns are (re)created after table is loaded
                this.txtMaGV.DataBindings.Clear();
                this.txtMaGV.DataBindings.Add("EditValue", this.bdsGiaoVien, "MAGV", true, DataSourceUpdateMode.OnPropertyChanged);

                this.txtHoGV.DataBindings.Clear();
                this.txtHoGV.DataBindings.Add("EditValue", this.bdsGiaoVien, "HO", true, DataSourceUpdateMode.OnPropertyChanged);

                this.txtTenGV.DataBindings.Clear();
                this.txtTenGV.DataBindings.Add("EditValue", this.bdsGiaoVien, "TEN", true, DataSourceUpdateMode.OnPropertyChanged);

                this.txtDiaChi.DataBindings.Clear();
                // Guard binding: ensure the GIAOVIEN table and DIACHI column exist to avoid binding exceptions
                if (this.DS != null && this.DS.Tables.Contains("GIAOVIEN") && this.DS.GIAOVIEN.Columns.Contains("DIACHI"))
                {
                    this.txtDiaChi.DataBindings.Add("EditValue", this.bdsGiaoVien, "DIACHI", true, DataSourceUpdateMode.OnPropertyChanged);
                }
                else
                {
                    // If DIACHI is missing, skip the binding to prevent ArgumentException.
                    // Optionally log or create the column depending on desired behavior.
                    System.Diagnostics.Debug.WriteLine("Warning: DIACHI column not found in GIAOVIEN — skipping txtDiaChi binding.");
                }
            }
            catch (Exception ex)
            {
                // Nếu vẫn lỗi, nó sẽ văng đúng thông báo, không treo ứng dụng
                XtraMessageBox.Show("Lỗi nạp dữ liệu: " + ex.Message);
            }


            // 4. Phân quyền hiển thị
            if (Program.mGroup == "COSO")
            {
                btnThem.Visibility = btnHuy.Visibility = btnGhi.Visibility = btnXoa.Visibility = btnSua.Visibility
                       = btnUndo.Visibility = btnRedo.Visibility = DevExpress.XtraBars.BarItemVisibility.Always;
            }
            else if (Program.mGroup == "TRUONG")
            {
                btnThem.Visibility = btnHuy.Visibility = btnGhi.Visibility = btnXoa.Visibility = btnSua.Visibility
                    = btnUndo.Visibility = btnRedo.Visibility = DevExpress.XtraBars.BarItemVisibility.Never;
            }

            checkStateUndoRedo();
            btnHuy.Enabled = btnGhi.Enabled = false;
        }

        private void CbbTenKhoa_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (this.cbbTenKhoa.SelectedValue == null)
                {
                    this.bdsGiaoVien.RemoveFilter();
                    return;
                }
                if (this.cbbTenKhoa.SelectedValue is DataRowView) return;

                string maKhoa = this.cbbTenKhoa.SelectedValue.ToString();
                if (string.IsNullOrEmpty(maKhoa))
                {
                    this.bdsGiaoVien.RemoveFilter();
                }
                else
                {
                    this.bdsGiaoVien.Filter = "MAKH = '" + maKhoa + "'";
                }
            }
            catch
            {
                // ignore filter errors during initialization
            }
        }

        private void btnGhi_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            bool isValid = ValidateEmpty(); //Kiem tra ma, ho, ten, dia chi giao vien empty
            if (!isValid) return;
            btnHuy.Enabled = btnGhi.Enabled = false;

            if(isThem)
            {
                //Kiem tra ma va ten mon hoc ton tai
                String sql = "EXEC SP_KT_Giao_Vien_Ton_Tai N'" + txtMaGV.Text.Trim() + "'";
                try
                {
                    int kq = Program.ExecSqlNonQuery(sql);
                    if (kq == 1)
                    {
                        btnHuy.Enabled = btnGhi.Enabled = true;

                        txtMaGV.Focus();
                        return;
                    }
                    else
                    {
                        string maGV = txtMaGV.Text.Trim();

                        stackUndo.Push(new Recovery("N'" + maGV + "', N'" + txtHoGV.Text.Trim() + "', N'"
                        + txtTenGV.Text.Trim() + "', N'" + txtDiaChi.Text.Trim() + "', N'" + txtMaKhoa.Text.Trim() + "'", "INSERT", maGV));


                        WriteToDB();

                        bdsGiaoVien.Position = bdsGiaoVien.Find("MAGV", maGV);

                        isThem = false;

                        XtraMessageBox.Show("Thêm giáo viên thành công!", "", MessageBoxButtons.OK);

                        checkStateUndoRedo();
                        return;

                    }
                }
                catch (Exception ex)
                {
                    XtraMessageBox.Show("Lỗi thêm giáo viên " + ex.Message, "", MessageBoxButtons.OK);
                }
                finally
                {
                    Program.conn.Close();
                }
                

            }
            else if(isSua)
            {
                string maGV = txtMaGV.Text.Trim();

                stackUndo.Push(new Recovery("N'" + maGV + "', N'" + txtHoGV.Text.Trim() + "', N'"
                    + txtTenGV.Text.Trim() + "', N'" + txtDiaChi.Text.Trim() + "', N'" + txtMaKhoa.Text.Trim() + "'", beforeUpdateString, "UPDATE", maGV));
                WriteToDB();
                isSua = false;
                bdsGiaoVien.Position = bdsGiaoVien.Find("MAGV", maGV);
                XtraMessageBox.Show("Sửa giáo viên thành công!", "", MessageBoxButtons.OK);
                checkStateUndoRedo();
                return;

            }


        }

        private void btnThem_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {

            try
            {

                gcGiaoVien.Enabled = false;
                bdsGiaoVien.AddNew();
                btnGhi.Enabled = btnHuy.Enabled = true;
                isThem = true;
                txtMaGV.Enabled = txtHoGV.Enabled = txtTenGV.Enabled = txtDiaChi.Enabled = true;
                // Allow user to select department while adding a new teacher
                cbbTenKhoa.Enabled = true;
                txtMaKhoa.Enabled = false;
                txtMaGV.Focus();
                btnThem.Enabled = btnSua.Enabled = btnTaiLai.Enabled
                    = btnUndo.Enabled = btnRedo.Enabled = btnXoa.Enabled = false;

            }
            catch (Exception ex)
            {
                XtraMessageBox.Show("Lỗi thêm môn học " + ex.Message, "", MessageBoxButtons.OK);
            }
        }

        private void btnSua_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (bdsGiaoVien.Count == 0)
            {
                XtraMessageBox.Show("Không có giáo viên để sửa!", "", MessageBoxButtons.OK);
            }
            else
            {
                btnGhi.Enabled = btnHuy.Enabled = true;
                gcGiaoVien.Enabled = true;
                txtMaGV.Enabled = false;
                txtHoGV.Enabled = txtTenGV.Enabled = txtDiaChi.Enabled = true;
                txtMaKhoa.Enabled = cbbTenKhoa.Enabled = false;
                isSua = true;
                btnThem.Enabled = btnTaiLai.Enabled = btnSua.Enabled
                    = btnUndo.Enabled = btnRedo.Enabled = btnXoa.Enabled = false;
                beforeUpdateString = "N'" + txtMaGV.Text.Trim() + "', N'" + txtHoGV.Text.Trim() + "', N'"
                    + txtTenGV.Text.Trim() + "', N'" + txtDiaChi.Text.Trim() + "', N'" + txtMaKhoa.Text.Trim() + "'";
            }

        }

        private void btnXoa_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            // Handle deletion, with special-case for newly added (unsaved) rows
            try
            {
                if (bdsGiaoVien.Count == 0)
                {
                    XtraMessageBox.Show("Không có giáo viên để xóa.", "", MessageBoxButtons.OK);
                    return;
                }

                var drv = bdsGiaoVien.Current as DataRowView;
                if (drv != null && drv.Row != null && drv.Row.RowState == DataRowState.Added)
                {
                    // Just cancel the new row locally
                    bdsGiaoVien.RemoveCurrent();
                    XtraMessageBox.Show("Đã hủy tạo mới giáo viên.", "", MessageBoxButtons.OK);
                    return;
                }

                // Confirm delete for existing row
                if (XtraMessageBox.Show($"Bạn có chắc muốn xóa giáo viên {txtMaGV.Text.Trim()}?", "Xác nhận", MessageBoxButtons.YesNo) != DialogResult.Yes)
                    return;

                // Remove current and try to persist. If DB prevents delete (FK or stored-proc), catch and show message.
                bdsGiaoVien.RemoveCurrent();
                try
                {
                    this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;
                    this.tbGiaoVienADT.Update(this.DS.GIAOVIEN);
                    this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);
                    XtraMessageBox.Show("Xóa giáo viên thành công.", "", MessageBoxButtons.OK);
                }
                catch (Exception ex)
                {
                    // Reload to restore removed row and show error
                    this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;
                    this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);
                    XtraMessageBox.Show("Không thể xóa giáo viên: " + ex.Message, "", MessageBoxButtons.OK);
                }

                checkStateUndoRedo();
            }
            catch (Exception ex)
            {
                XtraMessageBox.Show("Lỗi xóa giáo viên: " + ex.Message, "", MessageBoxButtons.OK);
            }
        }


        private void btnUndo_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (stackUndo.Count > 0)
            {
                //Lay cai moi them vao trong stack
                Recovery undo = stackUndo.Pop();
                if (undo.Type.Equals("INSERT"))
                {
                    //Neu them thi xoa no di
                    String sql = "EXEC SP_Phuc_Hoi_Xoa_GV " + undo.SqlString;
                    try
                    {
                        Program.myReader = Program.ExecSqlDataReader(sql);
                        if (Program.myReader == null) return;
                        Program.myReader.Read();

                        String kq = Program.myReader.GetString(0);
                        if (kq.Equals("1"))
                        {
                            XtraMessageBox.Show("Giáo viên đã có trong bộ đề, không thể xóa", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                        else if (kq.Equals("2"))
                        {
                            XtraMessageBox.Show("Giáo viên đã tồn tại trong giảng viên đăng ký, không thể xóa", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                        else if (kq.Equals("0")) // Xoa thanh cong
                        {
                            stackRedo.Push(new Recovery(undo.SqlString, "INSERT", undo.MaPosition));

                            this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;
                            this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);
                            XtraMessageBox.Show("Phục hồi thành công, đã xóa giáo viên", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                        else
                        {
                            XtraMessageBox.Show("Phục hồi thất bại", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                    }
                    catch (Exception ex)
                    {
                        XtraMessageBox.Show("Phục hồi thất bại "  + ex.Message, "", MessageBoxButtons.OK);
                        checkStateUndoRedo();
                        return;
                    }
                    finally
                    {
                        Program.myReader.Close();
                    }

                }
                else if (undo.Type.Equals("UPDATE"))
                {
                    // Neu sua thi lay mamh va tenmh truoc khi sua
                    String sql = "EXEC SP_Phuc_Hoi_Sua_GV " + undo.SqlBeforeUpdateString;
                    try
                    {
                        Program.myReader = Program.ExecSqlDataReader(sql);
                        if (Program.myReader == null) return;
                        Program.myReader.Read();

                        String kq = Program.myReader.GetString(0);
                        if (kq.Equals("0")) //Sua thanh cong
                        {
                            this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;
                            this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);
                            isSua = isThem = false;

                            bdsGiaoVien.Position = bdsGiaoVien.Find("MAGV", undo.MaPosition);
                            stackRedo.Push(new Recovery(undo.SqlString, undo.SqlBeforeUpdateString, undo.Type, undo.MaPosition));
                            XtraMessageBox.Show("Phục hồi thành công, đã sửa lại giáo viên", "", MessageBoxButtons.OK);

                            checkStateUndoRedo();
                            return;
                        }
                        else
                        {
                            XtraMessageBox.Show("Phục hồi thất bại", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                    }
                    catch (Exception ex)
                    {
                        XtraMessageBox.Show("Phục hồi thất bại", "", MessageBoxButtons.OK);
                        checkStateUndoRedo();
                        return;
                    }
                    finally
                    {
                        Program.myReader.Close();

                    }

                }
                else if (undo.Type.Equals("DELETE"))
                {
                    //Them lai
                    String sql = "EXEC SP_Phuc_Hoi_Them_GV " + undo.SqlString;
                    try
                    {
                        Program.myReader = Program.ExecSqlDataReader(sql);
                        if (Program.myReader == null) return;
                        Program.myReader.Read();

                        String kq = Program.myReader.GetString(0);

                        if (kq.Equals("1"))
                        {
                            XtraMessageBox.Show("Mã giáo viên đã tồn tại, không thể phục hồi", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                        else if (kq.Equals("0")) // Them thanh cong
                        {
                            stackRedo.Push(new Recovery(undo.SqlString, undo.Type, undo.MaPosition));

                            this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;    // if current row is a new unsaved row -> remove locally
    var drv = bdsGiaoVien.Current as DataRowView;
    if (drv != null && drv.Row != null && drv.Row.RowState == DataRowState.Added)
    {
        bdsGiaoVien.RemoveCurrent();
        // optionally persist (if you want to commit the change)
        this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;
        this.tbGiaoVienADT.Update(this.DS.GIAOVIEN);
        XtraMessageBox.Show("Đã huỷ tạo mới giáo viên.", "", MessageBoxButtons.OK);
        return;
    }    string magv = txtMaGV.Text.Trim();
    if (string.IsNullOrEmpty(magv))
    {
        XtraMessageBox.Show("MAGV trống — không thể thực hiện xoá. Kiểm tra binding.", "", MessageBoxButtons.OK);
        return;
    }
// then call your SP with magv
                            this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);
                            bdsGiaoVien.Position = bdsGiaoVien.Find("MAGV", undo.MaPosition);
                            XtraMessageBox.Show("Phục hồi thành công, đã thêm lại giáo viên", "", MessageBoxButtons.OK);

                            checkStateUndoRedo();
                            return;
                        }
                        else
                        {
                            XtraMessageBox.Show("Phục hồi thất bại", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                    }
                    catch (Exception ex)
                    {
                        XtraMessageBox.Show("Phục hồi thất bại " + ex.Message, "", MessageBoxButtons.OK);
                        checkStateUndoRedo();
                        return;
                    }
                    finally
                    {
                        Program.myReader.Close();

                    }

                }
            }
        }

        private void btnRedo_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (stackRedo.Count > 0)
            {
                Recovery redo = stackRedo.Pop();
                if (redo.Type.Equals("INSERT"))
                {
                    //Them lai
                    String sql = "EXEC SP_Phuc_Hoi_Them_GV " + redo.SqlString;
                    try
                    {
                        Program.myReader = Program.ExecSqlDataReader(sql);
                        if (Program.myReader == null) return;
                        Program.myReader.Read();

                        String kq = Program.myReader.GetString(0);

                        if (kq.Equals("1"))
                        {
                            XtraMessageBox.Show("Mã giáo viên đã tồn tại, không thể phục hồi", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                        else if (kq.Equals("0")) // Them thanh cong
                        {
                            stackUndo.Push(new Recovery(redo.SqlString, redo.Type, redo.MaPosition));

                            this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;
                            this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);

                            bdsGiaoVien.Position = bdsGiaoVien.Find("MAGV", redo.MaPosition);
                            XtraMessageBox.Show("Phục hồi thành công, đã thêm lại giáo viên", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                        else
                        {
                            XtraMessageBox.Show("Phục hồi thất bại", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                    }
                    catch (Exception ex)
                    {
                        XtraMessageBox.Show("Phục hồi thất bại " + ex.Message, "", MessageBoxButtons.OK);
                        checkStateUndoRedo();
                        return;
                    }
                    finally
                    {
                        Program.myReader.Close();
                    }

                }
                else if(redo.Type.Equals("UPDATE"))
                {
                    //Neu sua thi lay thong tin giao vien sau khi sua
                    String sql = "EXEC SP_Phuc_Hoi_Sua_GV " + redo.SqlString;
                    try
                    {
                        Program.myReader = Program.ExecSqlDataReader(sql);
                        if (Program.myReader == null) return;
                        Program.myReader.Read();

                        String kq = Program.myReader.GetString(0);
                        if (kq.Equals("0")) //Sua thanh cong
                        {
                            stackUndo.Push(new Recovery(redo.SqlString, redo.SqlBeforeUpdateString, redo.Type, redo.MaPosition));
                            this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;
                            this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);
                            isSua = isThem = false;
                            bdsGiaoVien.Position = bdsGiaoVien.Find("MAGV", redo.MaPosition);

                            XtraMessageBox.Show("Phục hồi thành công, đã sửa lại giáo viên", "", MessageBoxButtons.OK);

                            checkStateUndoRedo();
                            return;
                        }
                        else
                        {
                            XtraMessageBox.Show("Phục hồi thất bại", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                    }
                    catch (Exception ex)
                    {
                        XtraMessageBox.Show("Phục hồi thất bại " + ex.Message, "", MessageBoxButtons.OK);
                        checkStateUndoRedo();
                        return;
                    }
                    finally
                    {
                        Program.myReader.Close();

                    }


                }
                else if(redo.Type.Equals("DELETE"))
                {
                    //Xoa di
                    String sql = "EXEC SP_Phuc_Hoi_Xoa_GV " + redo.SqlString;
                    try
                    {
                        Program.myReader = Program.ExecSqlDataReader(sql);
                        if (Program.myReader == null) return;
                        Program.myReader.Read();

                        String kq = Program.myReader.GetString(0);
                        if (kq.Equals("1"))
                        {
                            XtraMessageBox.Show("Giáo viên đã có trong bộ đề, không thể xóa", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                        else if (kq.Equals("2"))
                        {
                            XtraMessageBox.Show("Môn học đã tồn tại trong giáo viên đăng ký, không thể xóa", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                        else if (kq.Equals("0")) // Xoa thanh cong
                        {
                            stackUndo.Push(new Recovery(redo.SqlString, redo.Type, redo.MaPosition));

                            this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;
                            this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);
                            XtraMessageBox.Show("Phục hồi thành công, đã xóa giáo viên", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                        else
                        {
                            XtraMessageBox.Show("Phục hồi thất bại", "", MessageBoxButtons.OK);
                            checkStateUndoRedo();
                            return;
                        }
                    }
                    catch (Exception ex)
                    {
                        XtraMessageBox.Show("Phục hồi thất bại "  + ex.Message, "", MessageBoxButtons.OK);
                        checkStateUndoRedo();
                        return;
                    }
                    finally
                    {
                        Program.myReader.Close();

                    }

                }
            }
        }

        private void btnThoat_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (isThem == true)
            {
                if (XtraMessageBox.Show("Bạn đang tạo mới giáo viên, bạn có muốn ghi thông tin này?", "", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    btnGhi_ItemClick(sender, e);
                }

            }
            else if (isSua == true)
            {
                if (XtraMessageBox.Show("Bạn đang sửa giáo viên, bạn có muốn ghi thông tin này?", "", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    btnGhi_ItemClick(sender, e);
                }

            }

            this.Close();
        }

        private void btnTaiLai_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                
                this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;
                this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);
            }
            catch (Exception ex)
            {
                XtraMessageBox.Show("Lỗi tải lại :" + ex.Message, "", MessageBoxButtons.OK);
                return;
            }
        }

        private void btnHuy_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (bdsKhoa.Count > 0)
            {
                cbbTenKhoa.SelectedValue = ((DataRowView)this.bdsKhoa.Current).Row["MAKH"].ToString();

            }
            bdsGiaoVien.CancelEdit();
            btnHuy.Enabled = btnGhi.Enabled = false;
            isSua = isThem = false;
            txtMaGV.Enabled = txtHoGV.Enabled = txtTenGV.Enabled = txtDiaChi.Enabled = txtMaKhoa.Enabled = cbbTenKhoa.Enabled = false;
            btnThem.Enabled = btnTaiLai.Enabled = btnSua.Enabled = btnXoa.Enabled = true;
            this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;
            this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);
            gcGiaoVien.Enabled = true;
            checkStateUndoRedo();

        }

       
        private void checkStateUndoRedo()
        {
            if (stackRedo.Count > 0)
            {
                btnRedo.Enabled = true;
            }
            else
            {
                btnRedo.Enabled = false;
            }

            if (stackUndo.Count > 0)
            {
                btnUndo.Enabled = true;
            }
            else
            {
                btnUndo.Enabled = false;
            }

        }

        private void gridView1_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            GridView view = sender as GridView;
            if (e.RowHandle == view.FocusedRowHandle)
            {
                e.Appearance.BackColor = Color.LawnGreen;
            }
        }

        private void gridView2_RowCellStyle(object sender, RowCellStyleEventArgs e)
        {
            GridView view = sender as GridView;
            if (e.RowHandle == view.FocusedRowHandle)
            {
                e.Appearance.BackColor = Color.LawnGreen;
            }

        }

        public bool ValidateEmpty()
        {
            if (txtMaGV.Text.Trim().Equals(""))
            {
                XtraMessageBox.Show("Mã giáo viên không được để trống, vui lòng nhập lại", "", MessageBoxButtons.OK);
                txtMaGV.Focus();
                return false;
            }

            if (txtHoGV.Text.Trim().Equals(""))
            {
                XtraMessageBox.Show("Họ giảng viên không được để trống, vui lòng nhập lại", "", MessageBoxButtons.OK);
                txtHoGV.Focus();
                return false;
            }

            if (txtTenGV.Text.Trim().Equals(""))
            {
                XtraMessageBox.Show("Tên giáo viên không được để trống, vui lòng nhập lại", "", MessageBoxButtons.OK);
                txtTenGV.Focus();
                return false;
            }

            if (txtDiaChi.Text.Trim().Equals(""))
            {
                XtraMessageBox.Show("Địa chỉ giáo viên không được để trống, vui lòng nhập lại", "", MessageBoxButtons.OK);
                txtDiaChi.Focus();
                return false;
            }

            if (Regex.IsMatch(txtHoGV.Text, Program.FULLNAME_PATTERN) == false)
            {
                XtraMessageBox.Show("Họ của người chỉ có chữ cái và khoảng trắng", "", MessageBoxButtons.OK);
                txtHoGV.Focus();
                return false;
            }

            if (Regex.IsMatch(txtTenGV.Text, Program.FULLNAME_PATTERN) == false)
            {
                XtraMessageBox.Show("Tên của người chỉ có chữ cái và khoảng trắng", "", MessageBoxButtons.OK);
                txtTenGV.Focus();
                return false;
            }

            if (txtMaGV.Text.Trim().Length > 8)
            {
                XtraMessageBox.Show("Mã giáo viên không được lớn hơn 8 kí tự ", "", MessageBoxButtons.OK);
                txtMaGV.Focus();
                return false;
            }

            if (txtHoGV.Text.Trim().Length > 40)
            {
                XtraMessageBox.Show("Họ giáo viên không được lớn hơn 40 kí tự ", "", MessageBoxButtons.OK);
                txtHoGV.Focus();
                return false;
            }
            if (txtTenGV.Text.Trim().Length > 10)
            {
                XtraMessageBox.Show("Tên giáo viên không được lớn hơn 10 kí tự ", "", MessageBoxButtons.OK);
                txtTenGV.Focus();
                return false;
            }

            if (txtDiaChi.Text.Trim().Length > 100)
            {
                XtraMessageBox.Show("Địa chỉ giáo viên không được lớn hơn 100 kí tự ", "", MessageBoxButtons.OK);
                txtDiaChi.Focus();
                return false;
            }

            return true;
        }

        private void WriteToDB()
        {
            gcGiaoVien.Enabled = true;
            txtMaGV.Enabled = txtHoGV.Enabled = txtTenGV.Enabled = txtDiaChi.Enabled =  false;
            btnThem.Enabled = btnTaiLai.Enabled = btnSua.Enabled = btnXoa.Enabled = true;
            try
            {
                // Ensure adapter uses correct connection before updating
                this.tbGiaoVienADT.Connection.ConnectionString = Program.connstr;
                bdsGiaoVien.EndEdit();
                bdsGiaoVien.ResetCurrentItem();
                this.tbGiaoVienADT.Update(this.DS.GIAOVIEN);
                this.tbGiaoVienADT.Fill(this.DS.GIAOVIEN);
            }
            catch (Exception ex)
            {
                XtraMessageBox.Show("Lỗi ghi giáo viên" + ex.Message, "", MessageBoxButtons.OK);
            }
        }

      
    }
}
