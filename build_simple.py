"""Self-contained builder & tester for QTJ_Simple (Minimalist White & Blue Access App).
Structure:
  - 4 Tables: SanPham, KhachHang, DonHang, ChiTietDonHang
  - 3 Relationships (Enforce RI; Cascade Update only on SanPham.MaSanPham)
  - 1 Saved Query: qryLocDonTheoTuan
  - 1 Report: rptTongHopDoanhThu
  - 3 Main Forms: frmThemDonHang (+ sfrmChiTietDonHang), frmQuanLyTonKho, frmTimKiemDon (+ sfrmDanhSachDon)
  - + frmKhachHang (customer editor & purchase history fields)
  - 1 VBA Module: modSimple
  - 1 Macro: AutoExec
"""
import gc
import os
import random
import re
import time
import ctypes
import ctypes.wintypes
from datetime import datetime, timedelta
import win32com.client
import pythoncom

OUT_DIR = r"C:\VisualStudio_Workspace\MicrosoftAccess\QTJ\QTJ_Simple"
EMPTY_DB = os.path.join(OUT_DIR, "QTJ_Simple_Empty.accdb")
DEMO_DB = os.path.join(OUT_DIR, "QTJ_Simple.accdb")
TMP_TEST_DB = os.path.join(OUT_DIR, "_tmp_test_simple.accdb")
PDF_OUT = os.path.join(OUT_DIR, "rptTongHopDoanhThu.pdf")
SHOT_DIR = os.path.join(OUT_DIR, "Screenshots")

os.makedirs(OUT_DIR, exist_ok=True)
os.makedirs(SHOT_DIR, exist_ok=True)

# DAO Types & Attributes
DB_BOOLEAN = 1
DB_BYTE = 2
DB_LONG = 4
DB_CURRENCY = 5
DB_DOUBLE = 7
DB_DATE = 8
DB_TEXT = 10
DB_MEMO = 12
DB_AUTOINCR_FIELD = 16
DB_FIXED_FIELD = 1
DB_RELATION_UPDATE_CASCADE = 256
DB_OPEN_DYNASET = 2

# Access Object & Control Types
AC_FORM = 2
AC_REPORT = 3
AC_MACRO = 4
AC_MODULE = 5
AC_LABEL = 100
AC_RECTANGLE = 101
AC_COMMAND_BUTTON = 104
AC_TEXTBOX = 109
AC_COMBOBOX = 111
AC_SUBFORM = 112
AC_TOGGLE_BUTTON = 122

SEC_DETAIL = 0
SEC_HEADER = 1

CURRENCY_FMT = '#,##0" đ"'


def rgb(hex_str: str) -> int:
    h = hex_str.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return r + (g << 8) + (b << 16)


# Minimalist White & Blue Palette
C_WHITE = rgb("#FFFFFF")
C_NAV_BG = rgb("#F8FAFC")
C_BLUE = rgb("#1D4ED8")
C_BLUE_LIGHT = rgb("#DBEAFE")
C_BLUE_ACCENT = rgb("#2563EB")
C_TEXT = rgb("#0F172A")
C_TEXT_MUTED = rgb("#475569")
C_BORDER = rgb("#CBD5E1")
C_ROW_ALT = rgb("#F8FAFC")
C_GREEN_TXT = rgb("#166534")
C_GREEN_BG = rgb("#DCFCE7")
C_ORANGE_TXT = rgb("#9A3412")
C_ORANGE_BG = rgb("#FFEDD5")
C_RED_TXT = rgb("#991B1B")
C_RED_BG = rgb("#FEE2E2")
C_RED = rgb("#DC2626")

TOPBAR_TITLE = "Phần mềm quản lý kho và khách hàng"


def vn_encode(text: str) -> str:
    def repl(m):
        raw = m.group(1)
        out = []
        for ch in raw:
            o = ord(ch)
            if o < 128:
                out.append('""' if ch == '"' else ch)
            else:
                out.append(f"\\u{o:04X}")
        return f'Vn("{"".join(out)}")'
    return re.sub(r"@@VN\((.*?)\)@@", repl, text)


def set_prop(obj, name: str, prop_type: int, value):
    try:
        obj.Properties(name).Value = value
    except Exception:
        obj.Properties.Append(obj.CreateProperty(name, prop_type, value))


def apply_field_props(td, props_map: dict):
    for fname, plist in props_map.items():
        fld = td.Fields(fname)
        for pname, ptype, pval in plist:
            set_prop(fld, pname, ptype, pval)


def add_index(td, name: str, fields: list, primary=False, unique=False, ignore_nulls=False):
    idx = td.CreateIndex(name)
    idx.Primary = primary
    idx.Unique = unique
    idx.IgnoreNulls = ignore_nulls
    for fn in fields:
        idx.Fields.Append(idx.CreateField(fn))
    td.Indexes.Append(idx)


def combo_valuelist(plist: list, row_source: str):
    plist.extend([
        ("DisplayControl", DB_LONG, AC_COMBOBOX),
        ("RowSourceType", DB_TEXT, "Value List"),
        ("RowSource", DB_TEXT, row_source),
        ("BoundColumn", DB_LONG, 1),
        ("ColumnCount", DB_LONG, 1),
        ("LimitToList", DB_BOOLEAN, True),
    ])


def combo_query(plist: list, row_source: str, col_count: int, col_widths: str):
    plist.extend([
        ("DisplayControl", DB_LONG, AC_COMBOBOX),
        ("RowSourceType", DB_TEXT, "Table/Query"),
        ("RowSource", DB_TEXT, row_source),
        ("BoundColumn", DB_LONG, 1),
        ("ColumnCount", DB_LONG, col_count),
        ("ColumnWidths", DB_TEXT, col_widths),
        ("LimitToList", DB_BOOLEAN, True),
    ])


# ==============================================================================
# 1. SCHEMA: EXACT 4 TABLES & 3 RELATIONSHIPS
# ==============================================================================
def build_schema(db):
    # Table 1: SanPham
    td_sp = db.CreateTableDef("SanPham")
    sp_p = {}

    f = td_sp.CreateField("MaSanPham", DB_TEXT, 20)
    f.Required = True
    f.AllowZeroLength = False
    f.ValidationRule = 'Like "???*"'
    f.ValidationText = "Mã sản phẩm phải có tối thiểu 3 ký tự."
    td_sp.Fields.Append(f)
    sp_p["MaSanPham"] = [("Format", DB_TEXT, ">"), ("Caption", DB_TEXT, "Mã sản phẩm")]

    f = td_sp.CreateField("TenSanPham", DB_TEXT, 100)
    f.Required = True
    f.AllowZeroLength = False
    td_sp.Fields.Append(f)
    sp_p["TenSanPham"] = [("Caption", DB_TEXT, "Tên sản phẩm")]

    f = td_sp.CreateField("SoLuong", DB_LONG)
    f.Required = True
    f.DefaultValue = "0"
    f.ValidationRule = ">=0"
    f.ValidationText = "Số lượng tồn không được âm."
    td_sp.Fields.Append(f)
    sp_p["SoLuong"] = [("Format", DB_TEXT, "#,##0"), ("Caption", DB_TEXT, "Số lượng")]

    f = td_sp.CreateField("GiaBan", DB_CURRENCY)
    f.Required = True
    f.DefaultValue = ""
    f.ValidationRule = ">0"
    f.ValidationText = "Giá bán phải lớn hơn 0."
    td_sp.Fields.Append(f)
    sp_p["GiaBan"] = [("Format", DB_TEXT, CURRENCY_FMT), ("DecimalPlaces", DB_LONG, 0), ("Caption", DB_TEXT, "Giá bán")]

    f = td_sp.CreateField("LoaiBac", DB_TEXT, 30)
    f.Required = True
    f.AllowZeroLength = False
    f.DefaultValue = '"Bạc 925"'
    td_sp.Fields.Append(f)
    p = [("Caption", DB_TEXT, "Loại bạc")]
    combo_valuelist(p, '"Bạc 925";"Bạc 950";"Bạc 999";"Bạc 9999"')
    sp_p["LoaiBac"] = p

    f = td_sp.CreateField("KhoiLuong", DB_DOUBLE)
    f.Required = True
    f.DefaultValue = ""
    f.ValidationRule = ">0"
    f.ValidationText = "Khối lượng phải lớn hơn 0."
    td_sp.Fields.Append(f)
    sp_p["KhoiLuong"] = [("Format", DB_TEXT, "#,##0.00"), ("DecimalPlaces", DB_LONG, 2), ("Caption", DB_TEXT, "Khối lượng (g)")]

    f = td_sp.CreateField("LoaiTrangSuc", DB_TEXT, 50)
    f.Required = True
    f.AllowZeroLength = False
    f.DefaultValue = '"Nhẫn"'
    td_sp.Fields.Append(f)
    p = [("Caption", DB_TEXT, "Loại trang sức")]
    combo_valuelist(p, '"Nhẫn";"Dây chuyền";"Mặt dây chuyền";"Lắc tay";"Vòng tay";"Bông tai";"Lắc chân";"Bộ trang sức"')
    sp_p["LoaiTrangSuc"] = p

    f = td_sp.CreateField("Size", DB_TEXT, 30)
    f.Required = False
    f.AllowZeroLength = False
    td_sp.Fields.Append(f)
    sp_p["Size"] = [("Caption", DB_TEXT, "Size")]

    f = td_sp.CreateField("XuatXu", DB_TEXT, 30)
    f.Required = True
    f.AllowZeroLength = False
    f.DefaultValue = '"Việt Nam"'
    td_sp.Fields.Append(f)
    p = [("Caption", DB_TEXT, "Xuất xứ")]
    combo_valuelist(p, '"Việt Nam";"Trung Quốc";"Thái Lan"')
    sp_p["XuatXu"] = p

    add_index(td_sp, "PrimaryKey", ["MaSanPham"], primary=True, unique=True)
    add_index(td_sp, "idxTenSanPham", ["TenSanPham"])
    db.TableDefs.Append(td_sp)
    apply_field_props(td_sp, sp_p)

    # Table 2: KhachHang
    td_kh = db.CreateTableDef("KhachHang")
    kh_p = {}

    f = td_kh.CreateField("MaKhachHang", DB_LONG)
    f.Attributes = DB_AUTOINCR_FIELD | DB_FIXED_FIELD
    td_kh.Fields.Append(f)
    kh_p["MaKhachHang"] = [("Format", DB_TEXT, '"KH"0000'), ("Caption", DB_TEXT, "Mã khách hàng")]

    f = td_kh.CreateField("TenKhachHang", DB_TEXT, 100)
    f.Required = True
    f.AllowZeroLength = False
    td_kh.Fields.Append(f)
    kh_p["TenKhachHang"] = [("Caption", DB_TEXT, "Tên khách hàng")]

    f = td_kh.CreateField("SoDienThoai", DB_TEXT, 10)
    f.Required = False
    f.AllowZeroLength = False
    f.ValidationRule = 'Is Null Or Like "0#########"'
    f.ValidationText = "Số điện thoại phải gồm 10 chữ số và bắt đầu bằng số 0."
    td_kh.Fields.Append(f)
    kh_p["SoDienThoai"] = [("Caption", DB_TEXT, "Số điện thoại")]

    f = td_kh.CreateField("DiaChi", DB_TEXT, 255)
    f.Required = False
    f.AllowZeroLength = False
    td_kh.Fields.Append(f)
    kh_p["DiaChi"] = [("Caption", DB_TEXT, "Địa chỉ")]

    f = td_kh.CreateField("TongHoaDonDaMua", DB_LONG)
    f.Required = True
    f.DefaultValue = "0"
    f.ValidationRule = ">=0"
    f.ValidationText = "Tổng hóa đơn đã mua không được âm."
    td_kh.Fields.Append(f)
    kh_p["TongHoaDonDaMua"] = [("Format", DB_TEXT, "#,##0"), ("Caption", DB_TEXT, "Tổng hóa đơn đã mua")]

    f = td_kh.CreateField("SanPhamDaMua", DB_MEMO)
    f.Required = False
    f.AllowZeroLength = True
    td_kh.Fields.Append(f)
    kh_p["SanPhamDaMua"] = [("Caption", DB_TEXT, "Sản phẩm đã mua")]

    f = td_kh.CreateField("NgayDangKy", DB_DATE)
    f.Required = True
    f.DefaultValue = "Date()"
    f.ValidationRule = "<=Date()"
    f.ValidationText = "Ngày đăng ký không được lớn hơn ngày hiện tại."
    td_kh.Fields.Append(f)
    kh_p["NgayDangKy"] = [("Format", DB_TEXT, "dd/mm/yyyy"), ("Caption", DB_TEXT, "Ngày đăng ký")]

    add_index(td_kh, "PrimaryKey", ["MaKhachHang"], primary=True, unique=True)
    add_index(td_kh, "idxTenKhachHang", ["TenKhachHang"])
    add_index(td_kh, "idxSoDienThoai", ["SoDienThoai"], unique=True, ignore_nulls=True)
    db.TableDefs.Append(td_kh)
    apply_field_props(td_kh, kh_p)

    # Table 3: DonHang
    td_dh = db.CreateTableDef("DonHang")
    dh_p = {}

    f = td_dh.CreateField("MaDonHang", DB_LONG)
    f.Attributes = DB_AUTOINCR_FIELD | DB_FIXED_FIELD
    td_dh.Fields.Append(f)
    dh_p["MaDonHang"] = [("Format", DB_TEXT, '"DH"00000'), ("Caption", DB_TEXT, "Mã đơn hàng")]

    f = td_dh.CreateField("MaKhachHang", DB_LONG)
    f.Required = True
    f.DefaultValue = ""
    td_dh.Fields.Append(f)
    p = [("Caption", DB_TEXT, "Khách hàng")]
    combo_query(p, "SELECT MaKhachHang, TenKhachHang FROM KhachHang ORDER BY TenKhachHang;", 2, "0cm;5cm")
    dh_p["MaKhachHang"] = p

    f = td_dh.CreateField("NgayLap", DB_DATE)
    f.Required = True
    f.DefaultValue = "Now()"
    f.ValidationRule = "<=Now()"
    f.ValidationText = "Ngày lập không được lớn hơn hiện tại."
    td_dh.Fields.Append(f)
    dh_p["NgayLap"] = [("Format", DB_TEXT, "dd/mm/yyyy hh:nn"), ("Caption", DB_TEXT, "Ngày lập")]

    f = td_dh.CreateField("GiamGia", DB_CURRENCY)
    f.Required = True
    f.DefaultValue = "0"
    f.ValidationRule = ">=0"
    f.ValidationText = "Giảm giá không được âm."
    td_dh.Fields.Append(f)
    dh_p["GiamGia"] = [("Format", DB_TEXT, CURRENCY_FMT), ("DecimalPlaces", DB_LONG, 0), ("Caption", DB_TEXT, "Giảm giá")]

    f = td_dh.CreateField("TongTien", DB_CURRENCY)
    f.Required = True
    f.DefaultValue = "0"
    f.ValidationRule = ">=0"
    f.ValidationText = "Tổng tiền không được âm."
    td_dh.Fields.Append(f)
    dh_p["TongTien"] = [("Format", DB_TEXT, CURRENCY_FMT), ("DecimalPlaces", DB_LONG, 0), ("Caption", DB_TEXT, "Tổng tiền")]

    f = td_dh.CreateField("TrangThai", DB_TEXT, 30)
    f.Required = True
    f.AllowZeroLength = False
    f.DefaultValue = '"Chờ thanh toán"'
    td_dh.Fields.Append(f)
    p = [("Caption", DB_TEXT, "Trạng thái")]
    combo_valuelist(p, '"Chờ thanh toán";"Hoàn thành";"Đã hủy"')
    dh_p["TrangThai"] = p

    add_index(td_dh, "PrimaryKey", ["MaDonHang"], primary=True, unique=True)
    add_index(td_dh, "idxMaKhachHang", ["MaKhachHang"])
    add_index(td_dh, "idxNgayLap", ["NgayLap"])
    db.TableDefs.Append(td_dh)
    apply_field_props(td_dh, dh_p)

    # Table 4: ChiTietDonHang
    td_ct = db.CreateTableDef("ChiTietDonHang")
    ct_p = {}

    f = td_ct.CreateField("MaChiTiet", DB_LONG)
    f.Attributes = DB_AUTOINCR_FIELD | DB_FIXED_FIELD
    td_ct.Fields.Append(f)
    ct_p["MaChiTiet"] = [("Format", DB_TEXT, '"CT"00000'), ("Caption", DB_TEXT, "Mã chi tiết")]

    f = td_ct.CreateField("MaDonHang", DB_LONG)
    f.Required = True
    f.DefaultValue = ""
    td_ct.Fields.Append(f)
    ct_p["MaDonHang"] = [("Caption", DB_TEXT, "Mã đơn hàng")]

    f = td_ct.CreateField("MaSanPham", DB_TEXT, 20)
    f.Required = True
    f.AllowZeroLength = False
    td_ct.Fields.Append(f)
    p = [("Caption", DB_TEXT, "Sản phẩm")]
    combo_query(p, "SELECT MaSanPham, TenSanPham, GiaBan, SoLuong FROM SanPham ORDER BY TenSanPham;", 4, "1.8cm;5.2cm;2.4cm;1.4cm")
    ct_p["MaSanPham"] = p

    f = td_ct.CreateField("SoLuong", DB_LONG)
    f.Required = True
    f.DefaultValue = "1"
    f.ValidationRule = ">0"
    f.ValidationText = "Số lượng phải lớn hơn 0."
    td_ct.Fields.Append(f)
    ct_p["SoLuong"] = [("Format", DB_TEXT, "#,##0"), ("Caption", DB_TEXT, "Số lượng")]

    f = td_ct.CreateField("DonGia", DB_CURRENCY)
    f.Required = True
    f.DefaultValue = ""
    f.ValidationRule = ">0"
    f.ValidationText = "Đơn giá phải lớn hơn 0."
    td_ct.Fields.Append(f)
    ct_p["DonGia"] = [("Format", DB_TEXT, CURRENCY_FMT), ("DecimalPlaces", DB_LONG, 0), ("Caption", DB_TEXT, "Đơn giá")]

    f = td_ct.CreateField("GiamGia", DB_CURRENCY)
    f.Required = True
    f.DefaultValue = "0"
    f.ValidationRule = ">=0"
    f.ValidationText = "Giảm giá dòng không được âm."
    td_ct.Fields.Append(f)
    ct_p["GiamGia"] = [("Format", DB_TEXT, CURRENCY_FMT), ("DecimalPlaces", DB_LONG, 0), ("Caption", DB_TEXT, "Giảm giá")]

    td_ct.ValidationRule = "[GiamGia]<=[SoLuong]*[DonGia]"
    td_ct.ValidationText = "Giảm giá không được vượt quá thành tiền."
    add_index(td_ct, "PrimaryKey", ["MaChiTiet"], primary=True, unique=True)
    add_index(td_ct, "idxCTMaDonHang", ["MaDonHang"])
    add_index(td_ct, "idxCTMaSanPham", ["MaSanPham"])
    db.TableDefs.Append(td_ct)
    apply_field_props(td_ct, ct_p)

    # 3 Relationships
    for rname, tbl, ftbl, col, fcol, attrs in [
        ("rel_KhachHang_DonHang", "KhachHang", "DonHang", "MaKhachHang", "MaKhachHang", 0),
        ("rel_DonHang_ChiTietDonHang", "DonHang", "ChiTietDonHang", "MaDonHang", "MaDonHang", 0),
        ("rel_SanPham_ChiTietDonHang", "SanPham", "ChiTietDonHang", "MaSanPham", "MaSanPham", DB_RELATION_UPDATE_CASCADE),
    ]:
        rel = db.CreateRelation(rname, tbl, ftbl, attrs)
        rf = rel.CreateField(col)
        rf.ForeignName = fcol
        rel.Fields.Append(rf)
        db.Relations.Append(rel)

    # Default Walk-in customer
    rs = db.OpenRecordset("KhachHang", DB_OPEN_DYNASET)
    rs.AddNew()
    rs.Fields("TenKhachHang").Value = "Khách lẻ"
    rs.Fields("TongHoaDonDaMua").Value = 0
    rs.Update()
    rs.Close()


# ==============================================================================
# 2. EXACT 1 SAVED QUERY: qryLocDonTheoTuan
# ==============================================================================
def build_queries(db):
    sql = """SELECT
    dh.MaDonHang,
    dh.NgayLap,
    kh.TenKhachHang,
    kh.SoDienThoai,
    dh.GiamGia,
    dh.TongTien,
    dh.TrangThai
FROM DonHang AS dh
INNER JOIN KhachHang AS kh ON dh.MaKhachHang = kh.MaKhachHang
WHERE dh.NgayLap >= DateAdd("d", -6, Date()) AND dh.NgayLap < DateAdd("d", 1, Date())
ORDER BY dh.NgayLap DESC, dh.MaDonHang DESC;"""
    db.CreateQueryDef("qryLocDonTheoTuan", sql)
    rs = db.QueryDefs("qryLocDonTheoTuan").OpenRecordset()
    rs.Close()


# ==============================================================================
# 3. VBA MODULE: modSimple (Pure ASCII with Vn() + MessageBoxW)
# ==============================================================================
MOD_SIMPLE = r'''Attribute VB_Name = "modSimple"
Option Compare Database
Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Function MessageBoxW Lib "user32" ( _
        ByVal hwnd As LongPtr, _
        ByVal lpText As LongPtr, _
        ByVal lpCaption As LongPtr, _
        ByVal wType As Long) As Long
    Private Declare PtrSafe Function ShowWindow Lib "user32" ( _
        ByVal hwnd As LongPtr, _
        ByVal nCmdShow As Long) As Long
#Else
    Private Declare Function MessageBoxW Lib "user32" ( _
        ByVal hwnd As Long, _
        ByVal lpText As Long, _
        ByVal lpCaption As Long, _
        ByVal wType As Long) As Long
    Private Declare Function ShowWindow Lib "user32" ( _
        ByVal hwnd As Long, _
        ByVal nCmdShow As Long) As Long
#End If

Private Const SW_HIDE As Long = 0
Private Const SW_SHOWMAXIMIZED As Long = 3

Public gCheDoThietKe As Boolean
Public gActiveMaDH As Long

Public Function Vn(ByVal s As String) As String
    Dim res As String, i As Long, code As Long
    i = 1
    Do While i <= Len(s)
        If Mid$(s, i, 2) = "\u" And i + 5 <= Len(s) Then
            code = CLng("&H" & Mid$(s, i + 2, 4))
            res = res & ChrW$(code)
            i = i + 6
        Else
            res = res & Mid$(s, i, 1)
            i = i + 1
        End If
    Loop
    Vn = res
End Function

Public Function MsgBoxVN(ByVal Prompt As String, Optional ByVal Buttons As Long = vbOKOnly + vbInformation) As Long
    MsgBoxVN = MessageBoxW(0, StrPtr(Prompt), StrPtr(@@VN(Phần mềm quản lý kho và khách hàng)@@), Buttons)
End Function

Public Function StatusPending() As String: StatusPending = @@VN(Chờ thanh toán)@@: End Function
Public Function StatusCompleted() As String: StatusCompleted = @@VN(Hoàn thành)@@: End Function
Public Function StatusCancelled() As String: StatusCancelled = @@VN(Đã hủy)@@: End Function
Public Function WalkInName() As String: WalkInName = @@VN(Khách lẻ)@@: End Function
Public Function SqlStr(ByVal s As String) As String: SqlStr = "'" & Replace(s, "'", "''") & "'": End Function

Public Sub AnCuaSoAccess()
    On Error Resume Next
    ShowWindow Application.hWndAccessApp, SW_HIDE
End Sub

Public Sub HienCuaSoAccess()
    On Error Resume Next
    ShowWindow Application.hWndAccessApp, SW_SHOWMAXIMIZED
End Sub

Public Sub MoForm(ByVal TargetForm As String, Optional ByVal CurrentForm As String = "")
    On Error GoTo ErrHandler
    gCheDoThietKe = False
    DoCmd.OpenForm TargetForm
    If Len(CurrentForm) > 0 And CurrentForm <> TargetForm Then
        If CurrentProject.AllForms(CurrentForm).IsLoaded Then
            DoCmd.Close acForm, CurrentForm, acSaveNo
        End If
    End If
    AnCuaSoAccess
    Exit Sub
ErrHandler:
    MsgBoxVN Err.Description, vbExclamation + vbOKOnly
End Sub

Public Sub MoBaoCao()
    On Error GoTo ErrHandler
    HienCuaSoAccess
    DoCmd.OpenReport "rptTongHopDoanhThu", acViewPreview
    Exit Sub
ErrHandler:
    MsgBoxVN Err.Description, vbExclamation + vbOKOnly
End Sub

Public Sub MoThietKe()
    On Error Resume Next
    gCheDoThietKe = True
    HienCuaSoAccess
    Dim fn As Variant
    For Each fn In Array("frmThemDonHang", "frmQuanLyTonKho", "frmTimKiemDon", "frmKhachHang")
        If CurrentProject.AllForms(CStr(fn)).IsLoaded Then
            DoCmd.Close acForm, CStr(fn), acSaveNo
        End If
    Next fn
    DoCmd.ShowToolbar "Ribbon", acToolbarYes
    DoCmd.SelectObject acTable, "SanPham", True
End Sub

Public Sub ThoatApp()
    If MsgBoxVN(@@VN(Bạn có muốn thoát phần mềm?)@@, vbYesNo + vbQuestion) = vbYes Then
        gCheDoThietKe = True
        Application.Quit acQuitSaveNone
    End If
End Sub

Public Function GetWalkInId() As Long
    Dim db As DAO.Database, rs As DAO.Recordset
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT MaKhachHang FROM KhachHang WHERE TenKhachHang = " & SqlStr(WalkInName()), dbOpenSnapshot)
    If Not rs.EOF Then
        GetWalkInId = rs!MaKhachHang
        rs.Close
        Exit Function
    End If
    rs.Close
    Set rs = db.OpenRecordset("KhachHang", dbOpenDynaset)
    rs.AddNew
    rs!TenKhachHang = WalkInName()
    rs!TongHoaDonDaMua = 0
    rs.Update
    rs.Bookmark = rs.LastModified
    GetWalkInId = rs!MaKhachHang
    rs.Close
End Function

Public Sub CapNhatKhachHang(ByVal MaKH As Long, Optional ByRef DbIn As DAO.Database = Nothing)
    Dim db As DAO.Database, rs As DAO.Recordset
    Dim cnt As Long, spList As String
    If DbIn Is Nothing Then Set db = CurrentDb Else Set db = DbIn

    Set rs = db.OpenRecordset( _
        "SELECT Count(*) AS C FROM DonHang WHERE MaKhachHang = " & MaKH & _
        " AND TrangThai = " & SqlStr(StatusCompleted()), dbOpenSnapshot)
    cnt = CLng(Nz(rs!C, 0))
    rs.Close

    Set rs = db.OpenRecordset( _
        "SELECT DISTINCT sp.TenSanPham FROM (ChiTietDonHang AS ct " & _
        "INNER JOIN DonHang AS dh ON ct.MaDonHang = dh.MaDonHang) " & _
        "INNER JOIN SanPham AS sp ON ct.MaSanPham = sp.MaSanPham " & _
        "WHERE dh.MaKhachHang = " & MaKH & " AND dh.TrangThai = " & SqlStr(StatusCompleted()) & _
        " ORDER BY sp.TenSanPham", dbOpenSnapshot)
    spList = ""
    Do While Not rs.EOF
        spList = spList & IIf(Len(spList) > 0, ", ", "") & rs!TenSanPham
        rs.MoveNext
    Loop
    rs.Close

    Set rs = db.OpenRecordset("SELECT * FROM KhachHang WHERE MaKhachHang = " & MaKH, dbOpenDynaset)
    If Not rs.EOF Then
        rs.Edit
        rs!TongHoaDonDaMua = cnt
        If Len(spList) > 0 Then rs!SanPhamDaMua = spList Else rs!SanPhamDaMua = Null
        rs.Update
    End If
    rs.Close
End Sub

Public Function CapNhatTatCaKhachHang() As Boolean
    Dim db As DAO.Database, rs As DAO.Recordset
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT MaKhachHang FROM KhachHang", dbOpenSnapshot)
    Do While Not rs.EOF
        CapNhatKhachHang rs!MaKhachHang, db
        rs.MoveNext
    Loop
    rs.Close
    CapNhatTatCaKhachHang = True
End Function

Public Function ThanhToanDonHang(ByVal MaDH As Long, Optional ByRef OutMsg As String = "") As Boolean
    On Error GoTo ErrHandler
    Dim ws As DAO.Workspace, db As DAO.Database
    Dim rsDH As DAO.Recordset, rsCT As DAO.Recordset, rsSP As DAO.Recordset
    Dim inTrans As Boolean, tongHang As Currency, giam As Currency, soDong As Long

    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb
    ws.BeginTrans: inTrans = True

    Set rsDH = db.OpenRecordset("SELECT * FROM DonHang WHERE MaDonHang = " & MaDH, dbOpenDynaset)
    If rsDH.EOF Then
        rsDH.Close: ws.Rollback: inTrans = False
        OutMsg = @@VN(Không tìm thấy đơn hàng.)@@
        Exit Function
    End If
    If rsDH!TrangThai <> StatusPending() Then
        rsDH.Close: ws.Rollback: inTrans = False
        OutMsg = @@VN(Chỉ thanh toán đơn hàng đang Chờ thanh toán.)@@
        Exit Function
    End If

    Set rsCT = db.OpenRecordset("SELECT * FROM ChiTietDonHang WHERE MaDonHang = " & MaDH, dbOpenSnapshot)
    tongHang = 0: soDong = 0
    Do While Not rsCT.EOF
        soDong = soDong + 1
        Set rsSP = db.OpenRecordset("SELECT MaSanPham, TenSanPham, SoLuong FROM SanPham WHERE MaSanPham = " & SqlStr(rsCT!MaSanPham), dbOpenDynaset)
        If rsSP.EOF Then
            rsSP.Close: rsCT.Close: rsDH.Close: ws.Rollback: inTrans = False
            OutMsg = @@VN(Sản phẩm không tồn tại.)@@
            Exit Function
        End If
        If rsSP!SoLuong < rsCT!SoLuong Then
            OutMsg = @@VN(Không đủ tồn kho cho )@@ & rsSP!TenSanPham & " (" & rsSP!SoLuong & ")."
            rsSP.Close: rsCT.Close: rsDH.Close: ws.Rollback: inTrans = False
            Exit Function
        End If
        rsSP.Edit
        rsSP!SoLuong = rsSP!SoLuong - rsCT!SoLuong
        rsSP.Update
        rsSP.Close

        tongHang = tongHang + (CCur(rsCT!SoLuong) * rsCT!DonGia - rsCT!GiamGia)
        rsCT.MoveNext
    Loop
    rsCT.Close

    If soDong = 0 Then
        rsDH.Close: ws.Rollback: inTrans = False
        OutMsg = @@VN(Đơn hàng chưa có sản phẩm.)@@
        Exit Function
    End If

    giam = CCur(Nz(rsDH!GiamGia, 0))
    If giam < 0 Or giam > tongHang Then
        rsDH.Close: ws.Rollback: inTrans = False
        OutMsg = @@VN(Giảm giá vượt quá tổng tiền hàng.)@@
        Exit Function
    End If

    rsDH.Edit
    rsDH!TongTien = tongHang - giam
    rsDH!TrangThai = StatusCompleted()
    rsDH.Update
    CapNhatKhachHang rsDH!MaKhachHang, db
    rsDH.Close

    ws.CommitTrans: inTrans = False
    OutMsg = @@VN(Thanh toán thành công.)@@
    ThanhToanDonHang = True
    Exit Function
ErrHandler:
    If inTrans Then ws.Rollback
    OutMsg = Err.Description
    ThanhToanDonHang = False
End Function

Public Function HuyDonHang(ByVal MaDH As Long, Optional ByRef OutMsg As String = "") As Boolean
    On Error GoTo ErrHandler
    Dim ws As DAO.Workspace, db As DAO.Database
    Dim rsDH As DAO.Recordset, rsCT As DAO.Recordset, rsSP As DAO.Recordset
    Dim inTrans As Boolean, oldStatus As String, maKH As Long

    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb
    ws.BeginTrans: inTrans = True

    Set rsDH = db.OpenRecordset("SELECT * FROM DonHang WHERE MaDonHang = " & MaDH, dbOpenDynaset)
    If rsDH.EOF Then
        rsDH.Close: ws.Rollback: inTrans = False
        OutMsg = @@VN(Không tìm thấy đơn hàng.)@@
        Exit Function
    End If
    oldStatus = rsDH!TrangThai
    maKH = rsDH!MaKhachHang

    If oldStatus = StatusCancelled() Then
        rsDH.Close: ws.Rollback: inTrans = False
        OutMsg = @@VN(Đơn hàng đã bị hủy trước đó.)@@
        Exit Function
    End If

    If oldStatus = StatusCompleted() Then
        Set rsCT = db.OpenRecordset("SELECT MaSanPham, SoLuong FROM ChiTietDonHang WHERE MaDonHang = " & MaDH, dbOpenSnapshot)
        Do While Not rsCT.EOF
            Set rsSP = db.OpenRecordset("SELECT MaSanPham, SoLuong FROM SanPham WHERE MaSanPham = " & SqlStr(rsCT!MaSanPham), dbOpenDynaset)
            If Not rsSP.EOF Then
                rsSP.Edit
                rsSP!SoLuong = rsSP!SoLuong + rsCT!SoLuong
                rsSP.Update
            End If
            rsSP.Close
            rsCT.MoveNext
        Loop
        rsCT.Close
    End If

    rsDH.Edit
    rsDH!TrangThai = StatusCancelled()
    rsDH.Update
    rsDH.Close

    If oldStatus = StatusCompleted() Then
        CapNhatKhachHang maKH, db
    End If

    ws.CommitTrans: inTrans = False
    OutMsg = @@VN(Đã hủy đơn hàng.)@@
    HuyDonHang = True
    Exit Function
ErrHandler:
    If inTrans Then ws.Rollback
    OutMsg = Err.Description
    HuyDonHang = False
End Function
'''


def build_vba(acc):
    bas_path = os.path.join(OUT_DIR, "_modSimple.bas")
    code = vn_encode(MOD_SIMPLE)
    code.encode("ascii")
    with open(bas_path, "w", encoding="ascii") as f:
        f.write(code)
    acc.LoadFromText(AC_MODULE, "modSimple", bas_path)
    acc.DoCmd.OpenModule("modSimple")
    acc.DoCmd.RunCommand(125)
    acc.DoCmd.Close(AC_MODULE, "modSimple", 1)
    os.remove(bas_path)


# ==============================================================================
# 4. UI HELPERS (Pure Minimalist White & Blue, NO Logo, NO Subtitles)
# ==============================================================================
def new_form(acc, width: int, detail_h: int, caption: str, record_source: str = "",
             default_view: int = 0, header_h: int = 0, popup: bool = True,
             scrollbars: int = 0, nav_buttons: bool = False):
    frm = acc.CreateForm()
    tmp = frm.Name
    frm.Caption = caption
    frm.Width = width
    frm.DefaultView = default_view
    try:
        frm.ViewsAllowed = 1
        frm.AllowDatasheetView = False
    except Exception:
        pass
    frm.RecordSelectors = False
    frm.NavigationButtons = nav_buttons
    frm.DividingLines = False
    frm.ScrollBars = scrollbars
    frm.BorderStyle = 2 if popup else 0
    frm.AutoCenter = True
    frm.PopUp = popup
    frm.Modal = False
    if popup:
        frm.MinMaxButtons = 3
        frm.CloseButton = True
    if record_source:
        frm.RecordSource = record_source
    frm.Detail.Height = detail_h
    frm.Detail.BackColor = C_WHITE
    if default_view == 1:
        frm.Detail.AlternateBackColor = C_ROW_ALT
    if header_h > 0:
        acc.RunCommand(36)
        frm.FormHeader.Height = header_h
        frm.FormHeader.BackColor = C_WHITE
    return tmp


def close_form(acc, tmp: str, final_name: str, vba_code: str = ""):
    if vba_code:
        frm = acc.Forms(tmp)
        ascii_code = vn_encode(vba_code)
        ascii_code.encode("ascii")
        frm.HasModule = True
        mod = frm.Module
        if mod.CountOfLines > 0:
            mod.DeleteLines(1, mod.CountOfLines)
        mod.AddFromString(ascii_code)
        del frm
    gc.collect()
    acc.DoCmd.Close(AC_FORM, tmp, 1)
    if tmp != final_name:
        acc.DoCmd.Rename(final_name, AC_FORM, tmp)


def rect(acc, fn, name, l, t, w, h, sec=SEC_DETAIL, bg=C_WHITE, bd=C_BORDER):
    c = acc.CreateControl(fn, AC_RECTANGLE, sec, "", "", l, t, w, h)
    c.Name = name
    c.BackStyle = 1
    c.BackColor = bg
    c.BorderStyle = 1 if bd is not None else 0
    if bd is not None:
        c.BorderColor = bd
        c.BorderWidth = 1
    c.SpecialEffect = 0
    return c


def lbl(acc, fn, name, cap, l, t, w, h, sec=SEC_DETAIL, size=10, bold=False, color=C_TEXT, align=1):
    c = acc.CreateControl(fn, AC_LABEL, sec, "", "", l, t, w, h)
    c.Name = name
    c.Caption = cap.replace("&", "&&")
    c.FontName = "Segoe UI"
    c.FontSize = size
    c.FontBold = bold
    c.ForeColor = color
    c.TextAlign = align
    c.BackStyle = 0
    c.BorderStyle = 0
    return c


def txt(acc, fn, name, src, l, t, w, h, sec=SEC_DETAIL, size=10, bold=False, fmt="", locked=False, align=1, border=True):
    c = acc.CreateControl(fn, AC_TEXTBOX, sec, "", src, l, t, w, h)
    c.Name = name
    c.FontName = "Segoe UI"
    c.FontSize = size
    c.FontBold = bold
    c.ForeColor = C_TEXT
    c.BackStyle = 1 if border else 0
    c.BackColor = C_WHITE
    c.BorderStyle = 1 if border else 0
    c.BorderColor = C_BORDER
    c.SpecialEffect = 0
    c.Locked = locked
    c.TextAlign = align
    if fmt:
        c.Format = fmt
    return c


def cbo(acc, fn, name, src, l, t, w, h, sec=SEC_DETAIL, rtype="Value List", rsrc="", ccount=1, cwidths="4cm", size=10):
    c = acc.CreateControl(fn, AC_COMBOBOX, sec, "", src, l, t, w, h)
    c.Name = name
    c.FontName = "Segoe UI"
    c.FontSize = size
    c.ForeColor = C_TEXT
    c.BackColor = C_WHITE
    c.BorderStyle = 1
    c.BorderColor = C_BORDER
    c.SpecialEffect = 0
    c.RowSourceType = rtype
    c.RowSource = rsrc
    c.ColumnCount = ccount
    c.ColumnWidths = cwidths
    c.BoundColumn = 1
    c.LimitToList = True
    return c


def btn(acc, fn, name, cap, l, t, w, h, sec=SEC_DETAIL, color=C_BLUE, size=10, bold=True, onclick="[Event Procedure]"):
    c = acc.CreateControl(fn, AC_COMMAND_BUTTON, sec, "", "", l, t, w, h)
    c.Name = name
    c.Caption = cap.replace("&", "&&")
    c.FontName = "Segoe UI"
    c.FontSize = size
    c.FontBold = bold
    c.UseTheme = False
    c.BackStyle = 1
    c.BackColor = C_WHITE
    c.ForeColor = color
    c.BorderStyle = 1
    c.BorderColor = C_BORDER
    c.Shape = 1
    c.Gradient = 0
    c.Bevel = 0
    c.Glow = 0
    c.Shadow = 0
    c.CursorOnHover = 1
    if onclick:
        c.OnClick = onclick
    return c


def add_fc(ctrl, text_val, fg, bg):
    fc = ctrl.FormatConditions.Add(1, 0, f'[{ctrl.ControlSource}]="{text_val}"')
    fc.ForeColor = fg
    fc.BackColor = bg
    fc.FontBold = True


def add_topbar(acc, tmp: str, width: int, active_key: str):
    """Exact blue topbar with ONLY 'Phần mềm quản lý kho và khách hàng' + clean white nav strip."""
    rect(acc, tmp, "topBar", 0, 0, width, 680, SEC_HEADER, C_BLUE, C_BLUE)
    lbl(acc, tmp, "lblTopTitle", TOPBAR_TITLE, 240, 140, width - 480, 400, SEC_HEADER, 15, True, C_WHITE, align=1)
    rect(acc, tmp, "navStrip", 0, 680, width, 600, SEC_HEADER, C_NAV_BG, C_BORDER)

    nav_items = [
        ("btnNavThem", "Thêm đơn hàng", "Them", 180, 1950),
        ("btnNavKho", "Quản lý tồn kho", "Kho", 2210, 1950),
        ("btnNavTim", "Tìm kiếm đơn", "Tim", 4240, 1850),
        ("btnNavKH", "Khách hàng", "KH", 6170, 1600),
        ("btnNavBC", "Báo cáo doanh thu", "BC", 7850, 2150),
        ("btnNavTK", "Thiết kế", "TK", width - 2520, 1180),
        ("btnNavThoat", "Thoát", "Thoat", width - 1260, 1080),
    ]
    for bname, cap, key, x, bw in nav_items:
        col = C_BLUE if key == active_key else (C_RED if key == "Thoat" else C_TEXT_MUTED)
        b = btn(acc, tmp, bname, cap, x, 790, bw, 380, SEC_HEADER, col, 9, key == active_key or key == "Thoat")
        if key == active_key:
            rect(acc, tmp, "navActiveLine", x, 1190, bw, 50, SEC_HEADER, C_BLUE, C_BLUE)


def nav_vba_block(current_form: str) -> str:
    return f'''
Private Sub btnNavThem_Click(): MoForm "frmThemDonHang", "{current_form}": End Sub
Private Sub btnNavKho_Click(): MoForm "frmQuanLyTonKho", "{current_form}": End Sub
Private Sub btnNavTim_Click(): MoForm "frmTimKiemDon", "{current_form}": End Sub
Private Sub btnNavKH_Click(): MoForm "frmKhachHang", "{current_form}": End Sub
Private Sub btnNavBC_Click(): MoBaoCao: End Sub
Private Sub btnNavTK_Click(): MoThietKe: End Sub
Private Sub btnNavThoat_Click(): ThoatApp: End Sub
'''


# ==============================================================================
# 5. FORMS: 3 MAIN + 2 SUBFORMS + CUSTOMER
# ==============================================================================
def build_forms(acc):
    W = 13200

    # 1. sfrmChiTietDonHang (Continuous subform)
    tmp = new_form(acc, 12400, 420, "Chi tiết đơn hàng", "ChiTietDonHang", default_view=1, header_h=380, popup=False, scrollbars=2)
    lbl(acc, tmp, "h1", "Sản phẩm", 80, 60, 5000, 260, SEC_HEADER, 9, True, C_BLUE)
    lbl(acc, tmp, "h2", "Số lượng", 5160, 60, 1250, 260, SEC_HEADER, 9, True, C_BLUE, align=2)
    lbl(acc, tmp, "h3", "Đơn giá", 6490, 60, 1900, 260, SEC_HEADER, 9, True, C_BLUE, align=3)
    lbl(acc, tmp, "h4", "Giảm giá", 8470, 60, 1750, 260, SEC_HEADER, 9, True, C_BLUE, align=3)
    lbl(acc, tmp, "h5", "Thành tiền", 10300, 60, 1950, 260, SEC_HEADER, 9, True, C_BLUE, align=3)

    cbo(acc, tmp, "cboMaSanPham", "MaSanPham", 80, 40, 5000, 330, SEC_DETAIL, "Table/Query",
        "SELECT MaSanPham, TenSanPham, GiaBan, SoLuong FROM SanPham ORDER BY TenSanPham;", 4, "1.8cm;5.4cm;2.4cm;1.4cm", 9)
    txt(acc, tmp, "txtSoLuong", "SoLuong", 5160, 40, 1250, 330, SEC_DETAIL, 9, True, "#,##0", align=2)
    txt(acc, tmp, "txtDonGia", "DonGia", 6490, 40, 1900, 330, SEC_DETAIL, 9, False, CURRENCY_FMT, align=3)
    txt(acc, tmp, "txtGiamGia", "GiamGia", 8470, 40, 1750, 330, SEC_DETAIL, 9, False, CURRENCY_FMT, align=3)
    txt(acc, tmp, "txtThanhTien", "=[SoLuong]*[DonGia]-Nz([GiamGia],0)", 10300, 40, 1950, 330, SEC_DETAIL, 9, True, CURRENCY_FMT, True, align=3, border=False)

    vba_sfrm_ct = r'''Option Compare Database
Option Explicit

Private Sub cboMaSanPham_AfterUpdate()
    On Error Resume Next
    If IsNull(Me!cboMaSanPham) Then Exit Sub
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT GiaBan FROM SanPham WHERE MaSanPham = " & SqlStr(Me!cboMaSanPham), dbOpenSnapshot)
    If Not rs.EOF Then
        Me!txtDonGia = rs!GiaBan
        If IsNull(Me!txtSoLuong) Or Me!txtSoLuong <= 0 Then Me!txtSoLuong = 1
        If IsNull(Me!txtGiamGia) Then Me!txtGiamGia = 0
    End If
    rs.Close
    If Not Me.Parent Is Nothing Then Me.Parent.Recalc
End Sub

Private Sub txtSoLuong_AfterUpdate(): If Not Me.Parent Is Nothing Then Me.Parent.Recalc: End Sub
Private Sub txtGiamGia_AfterUpdate(): If Not Me.Parent Is Nothing Then Me.Parent.Recalc: End Sub
'''
    close_form(acc, tmp, "sfrmChiTietDonHang", vba_sfrm_ct)

    # 2. frmThemDonHang (Main Form 1 - Startup)
    tmp = new_form(acc, W, 6200, TOPBAR_TITLE, "DonHang", default_view=0, header_h=1280, popup=True, nav_buttons=True)
    add_topbar(acc, tmp, W, "Them")

    rect(acc, tmp, "cardTop", 240, 180, W - 480, 1180, SEC_DETAIL, C_WHITE, C_BORDER)
    lbl(acc, tmp, "l1", "Mã đơn hàng", 420, 340, 1500, 280, SEC_DETAIL, 9, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtMaDH", "MaDonHang", 1980, 310, 1900, 340, SEC_DETAIL, 10, True, '"DH"00000', locked=True)

    lbl(acc, tmp, "l2", "Ngày lập", 4200, 340, 1150, 280, SEC_DETAIL, 9, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtNgayLap", "NgayLap", 5400, 310, 2600, 340, SEC_DETAIL, 10, fmt="dd/mm/yyyy hh:nn")

    lbl(acc, tmp, "l3", "Trạng thái", 8380, 340, 1200, 280, SEC_DETAIL, 9, True, C_TEXT_MUTED)
    st = txt(acc, tmp, "txtTrangThai", "TrangThai", 9620, 310, 3050, 340, SEC_DETAIL, 10, True, locked=True, align=2)
    add_fc(st, "Hoàn thành", C_GREEN_TXT, C_GREEN_BG)
    add_fc(st, "Chờ thanh toán", C_ORANGE_TXT, C_ORANGE_BG)
    add_fc(st, "Đã hủy", C_RED_TXT, C_RED_BG)

    lbl(acc, tmp, "l4", "Khách hàng", 420, 840, 1500, 280, SEC_DETAIL, 9, True, C_TEXT_MUTED)
    cbo(acc, tmp, "cboKH", "MaKhachHang", 1980, 810, 6020, 340, SEC_DETAIL, "Table/Query",
        "SELECT MaKhachHang, TenKhachHang FROM KhachHang ORDER BY MaKhachHang;", 2, "0cm;6cm")

    lbl(acc, tmp, "l5", "Giảm giá đơn", 8380, 840, 1450, 280, SEC_DETAIL, 9, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtGiamGia", "GiamGia", 9880, 810, 2790, 340, SEC_DETAIL, 10, fmt=CURRENCY_FMT, align=3)

    sf = acc.CreateControl(tmp, AC_SUBFORM, SEC_DETAIL, "", "", 240, 1540, W - 480, 3050)
    sf.Name = "sfrmCT"
    sf.SourceObject = "sfrmChiTietDonHang"
    sf.LinkMasterFields = "MaDonHang"
    sf.LinkChildFields = "MaDonHang"
    sf.BorderStyle = 1
    sf.BorderColor = C_BORDER
    sf.SpecialEffect = 0

    rect(acc, tmp, "cardBot", 240, 4760, W - 480, 1260, SEC_DETAIL, C_WHITE, C_BORDER)
    lbl(acc, tmp, "ls1", "Tổng tiền hàng", 440, 4960, 1800, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtTongHang", '=Nz(DSum("SoLuong*DonGia-GiamGia","ChiTietDonHang","MaDonHang=" & Nz([MaDonHang],0)),0)',
        2280, 4930, 2400, 360, SEC_DETAIL, 12, True, CURRENCY_FMT, True, align=3, border=False)

    lbl(acc, tmp, "ls2", "Tổng thanh toán", 5200, 4960, 2000, 300, SEC_DETAIL, 11, True, C_BLUE)
    t_pay = txt(acc, tmp, "txtPhaiTra", '=IIf(Nz([txtTongHang],0)-Nz([GiamGia],0)<0,0,Nz([txtTongHang],0)-Nz([GiamGia],0))',
                7260, 4910, 2600, 400, SEC_DETAIL, 14, True, CURRENCY_FMT, True, align=3, border=False)
    t_pay.ForeColor = C_BLUE

    btn(acc, tmp, "btnMoi", "Đơn mới", 440, 5420, 1900, 440, SEC_DETAIL, C_BLUE, 10)
    btn(acc, tmp, "btnThanhToan", "Thanh toán", 2480, 5420, 2100, 440, SEC_DETAIL, C_GREEN_TXT, 10)
    btn(acc, tmp, "btnHuy", "Hủy đơn", 4720, 5420, 1900, 440, SEC_DETAIL, C_RED, 10)

    vba_them = r'''Option Compare Database
Option Explicit

Private Sub Form_Load()
    gCheDoThietKe = False
    AnCuaSoAccess
    If gActiveMaDH > 0 Then
        Me.Filter = "MaDonHang = " & gActiveMaDH
        Me.FilterOn = True
        gActiveMaDH = 0
    Else
        Me.FilterOn = False
    End If
    ApplyLock
End Sub

Private Sub Form_Current()
    ApplyLock
End Sub

Private Sub ApplyLock()
    On Error Resume Next
    Dim p As Boolean
    p = (Nz(Me!txtTrangThai, "") = StatusPending()) Or Me.NewRecord
    Me!sfrmCT.Locked = Not p
    Me!txtGiamGia.Locked = Not p
    Me.Recalc
End Sub

Private Sub txtGiamGia_AfterUpdate(): Me.Recalc: End Sub

Private Sub btnMoi_Click()
    Me.FilterOn = False
    DoCmd.GoToRecord , , acNewRec
    Me!cboKH = GetWalkInId()
    Me!txtNgayLap = Now()
    Me!txtGiamGia = 0
    Me!TongTien = 0
    Me!txtTrangThai = StatusPending()
    DoCmd.RunCommand acCmdSaveRecord
    ApplyLock
End Sub

Private Sub btnThanhToan_Click()
    Dim msg As String
    If Me.NewRecord Or IsNull(Me!MaDonHang) Then Exit Sub
    If Me.Dirty Then DoCmd.RunCommand acCmdSaveRecord
    If ThanhToanDonHang(Me!MaDonHang, msg) Then
        Me.Requery
        ApplyLock
    End If
    MsgBoxVN msg, vbInformation + vbOKOnly
End Sub

Private Sub btnHuy_Click()
    Dim msg As String
    If Me.NewRecord Or IsNull(Me!MaDonHang) Then Exit Sub
    If MsgBoxVN(@@VN(Bạn có chắc muốn hủy đơn hàng này?)@@, vbYesNo + vbQuestion) = vbYes Then
        If HuyDonHang(Me!MaDonHang, msg) Then
            Me.Requery
            ApplyLock
        End If
        MsgBoxVN msg, vbInformation + vbOKOnly
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    If Not gCheDoThietKe Then
        If Not CurrentProject.AllForms("frmQuanLyTonKho").IsLoaded And _
           Not CurrentProject.AllForms("frmTimKiemDon").IsLoaded And _
           Not CurrentProject.AllForms("frmKhachHang").IsLoaded Then
            gCheDoThietKe = True
            Application.Quit acQuitSaveNone
        End If
    End If
End Sub
''' + nav_vba_block("frmThemDonHang")
    close_form(acc, tmp, "frmThemDonHang", vba_them)

    # 3. frmQuanLyTonKho (Main Form 2)
    tmp = new_form(acc, W, 6200, TOPBAR_TITLE, "SanPham", default_view=0, header_h=1280, popup=True, nav_buttons=True)
    add_topbar(acc, tmp, W, "Kho")

    # Filter bar
    rect(acc, tmp, "cardFilt", 240, 180, W - 480, 740, SEC_DETAIL, C_WHITE, C_BORDER)
    lbl(acc, tmp, "lf1", "Tìm mã / tên", 420, 410, 1450, 280, SEC_DETAIL, 9, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtTim", "", 1900, 370, 2600, 350, SEC_DETAIL, 10)

    lbl(acc, tmp, "lf2", "Loại trang sức", 4760, 410, 1550, 280, SEC_DETAIL, 9, True, C_TEXT_MUTED)
    cbo(acc, tmp, "cboLocLoai", "", 6340, 370, 2100, 350, SEC_DETAIL, "Value List",
        '"Tất cả";"Nhẫn";"Dây chuyền";"Mặt dây chuyền";"Lắc tay";"Vòng tay";"Bông tai";"Lắc chân";"Bộ trang sức"', 1, "4cm")

    lbl(acc, tmp, "lf3", "Xuất xứ", 8680, 410, 950, 280, SEC_DETAIL, 9, True, C_TEXT_MUTED)
    cbo(acc, tmp, "cboLocXX", "", 9680, 370, 1800, 350, SEC_DETAIL, "Value List",
        '"Tất cả";"Việt Nam";"Trung Quốc";"Thái Lan"', 1, "3.5cm")

    btn(acc, tmp, "btnXoaLoc", "Tất cả", 11660, 360, 1100, 370, SEC_DETAIL, C_BLUE, 9)

    # Product fields card (9 fields)
    rect(acc, tmp, "cardBody", 240, 1100, W - 480, 3720, SEC_DETAIL, C_WHITE, C_BORDER)

    lbl(acc, tmp, "l1", "Mã sản phẩm", 440, 1420, 1850, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtMaSP", "MaSanPham", 2360, 1390, 3400, 360, SEC_DETAIL, 10, True, fmt=">")

    lbl(acc, tmp, "l2", "Loại bạc", 6600, 1420, 1750, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    cbo(acc, tmp, "cboLoaiBac", "LoaiBac", 8450, 1390, 4200, 360, SEC_DETAIL, "Value List",
        '"Bạc 925";"Bạc 950";"Bạc 999";"Bạc 9999"', 1, "5cm")

    lbl(acc, tmp, "l3", "Tên sản phẩm", 440, 2060, 1850, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtTenSP", "TenSanPham", 2360, 2030, 3400, 360, SEC_DETAIL, 10)

    lbl(acc, tmp, "l4", "Khối lượng (g)", 6600, 2060, 1750, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtKL", "KhoiLuong", 8450, 2030, 4200, 360, SEC_DETAIL, 10, fmt="#,##0.00", align=3)

    lbl(acc, tmp, "l5", "Số lượng tồn", 440, 2700, 1850, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtSL", "SoLuong", 2360, 2670, 3400, 360, SEC_DETAIL, 10, True, fmt="#,##0", align=3)

    lbl(acc, tmp, "l6", "Loại trang sức", 6600, 2700, 1750, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    cbo(acc, tmp, "cboLoaiTS", "LoaiTrangSuc", 8450, 2670, 4200, 360, SEC_DETAIL, "Value List",
        '"Nhẫn";"Dây chuyền";"Mặt dây chuyền";"Lắc tay";"Vòng tay";"Bông tai";"Lắc chân";"Bộ trang sức"', 1, "5cm")

    lbl(acc, tmp, "l7", "Giá bán", 440, 3340, 1850, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtGia", "GiaBan", 2360, 3310, 3400, 360, SEC_DETAIL, 10, True, fmt=CURRENCY_FMT, align=3)

    lbl(acc, tmp, "l8", "Size", 6600, 3340, 1750, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtSize", "Size", 8450, 3310, 4200, 360, SEC_DETAIL, 10)

    lbl(acc, tmp, "l9", "Xuất xứ", 440, 3980, 1850, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    cbo(acc, tmp, "cboXuatXu", "XuatXu", 2360, 3950, 3400, 360, SEC_DETAIL, "Value List",
        '"Việt Nam";"Trung Quốc";"Thái Lan"', 1, "5cm")

    # Action bar
    rect(acc, tmp, "cardAct", 240, 5000, W - 480, 960, SEC_DETAIL, C_WHITE, C_BORDER)
    btn(acc, tmp, "btnThem", "Thêm mới", 440, 5260, 1800, 440, SEC_DETAIL, C_BLUE, 10)
    btn(acc, tmp, "btnLuu", "Lưu", 2380, 5260, 1400, 440, SEC_DETAIL, C_BLUE, 10)
    btn(acc, tmp, "btnXoa", "Xóa", 3920, 5260, 1400, 440, SEC_DETAIL, C_RED, 10)

    lbl(acc, tmp, "lNhap", "Số lượng nhập", 6200, 5340, 1650, 280, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtNhapThem", "", 7900, 5300, 1200, 360, SEC_DETAIL, 10, True, fmt="#,##0", align=3)
    btn(acc, tmp, "btnNhap", "Nhập thêm", 9260, 5260, 1900, 440, SEC_DETAIL, C_GREEN_TXT, 10)

    vba_kho = r'''Option Compare Database
Option Explicit

Private Sub Form_Load()
    Me!cboLocLoai = @@VN(Tất cả)@@
    Me!cboLocXX = @@VN(Tất cả)@@
    Me!txtNhapThem = 5
End Sub

Private Sub ApplyFilter()
    Dim f As String, kw As String
    f = "1=1"
    kw = Replace(Trim$(Nz(Me!txtTim, "")), "'", "''")
    If Len(kw) > 0 Then f = f & " AND (MaSanPham LIKE '*" & kw & "*' OR TenSanPham LIKE '*" & kw & "*')"
    If Nz(Me!cboLocLoai, "") <> "" And Me!cboLocLoai <> @@VN(Tất cả)@@ Then
        f = f & " AND LoaiTrangSuc = " & SqlStr(Me!cboLocLoai)
    End If
    If Nz(Me!cboLocXX, "") <> "" And Me!cboLocXX <> @@VN(Tất cả)@@ Then
        f = f & " AND XuatXu = " & SqlStr(Me!cboLocXX)
    End If
    Me.Filter = f
    Me.FilterOn = True
End Sub

Private Sub txtTim_AfterUpdate(): ApplyFilter: End Sub
Private Sub cboLocLoai_AfterUpdate(): ApplyFilter: End Sub
Private Sub cboLocXX_AfterUpdate(): ApplyFilter: End Sub

Private Sub btnXoaLoc_Click()
    Me!txtTim = ""
    Me!cboLocLoai = @@VN(Tất cả)@@
    Me!cboLocXX = @@VN(Tất cả)@@
    Me.FilterOn = False
    Me.Requery
End Sub

Private Sub btnThem_Click()
    DoCmd.GoToRecord , , acNewRec
    Me!cboLoaiBac = @@VN(Bạc 925)@@
    Me!cboLoaiTS = @@VN(Nhẫn)@@
    Me!cboXuatXu = @@VN(Việt Nam)@@
    Me!txtSL = 0
    Me!txtMaSP.SetFocus
End Sub

Private Sub btnLuu_Click()
    On Error GoTo ErrHandler
    If Len(Trim$(Nz(Me!txtMaSP, ""))) < 3 Then
        MsgBoxVN @@VN(Mã sản phẩm tối thiểu 3 ký tự.)@@, vbExclamation + vbOKOnly
        Exit Sub
    End If
    Me!txtMaSP = UCase$(Trim$(Me!txtMaSP))
    DoCmd.RunCommand acCmdSaveRecord
    MsgBoxVN @@VN(Đã lưu sản phẩm.)@@, vbInformation + vbOKOnly
    Exit Sub
ErrHandler:
    MsgBoxVN Err.Description, vbExclamation + vbOKOnly
End Sub

Private Sub btnNhap_Click()
    Dim addQty As Long
    If Me.NewRecord Or IsNull(Me!MaSanPham) Then Exit Sub
    addQty = Val(Nz(Me!txtNhapThem, 0))
    If addQty <= 0 Then
        MsgBoxVN @@VN(Số lượng nhập phải lớn hơn 0.)@@, vbExclamation + vbOKOnly
        Exit Sub
    End If
    Me!txtSL = Nz(Me!txtSL, 0) + addQty
    DoCmd.RunCommand acCmdSaveRecord
    MsgBoxVN @@VN(Đã cập nhật số lượng tồn.)@@, vbInformation + vbOKOnly
End Sub

Private Sub btnXoa_Click()
    On Error GoTo ErrHandler
    If Me.NewRecord Or IsNull(Me!MaSanPham) Then Exit Sub
    If MsgBoxVN(@@VN(Xóa sản phẩm này?)@@, vbYesNo + vbQuestion) = vbYes Then
        CurrentDb.Execute "DELETE FROM SanPham WHERE MaSanPham = " & SqlStr(Me!MaSanPham), dbFailOnError
        Me.Requery
    End If
    Exit Sub
ErrHandler:
    MsgBoxVN @@VN(Không thể xóa sản phẩm đã có trong đơn hàng.)@@, vbExclamation + vbOKOnly
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    If Not gCheDoThietKe Then
        If Not CurrentProject.AllForms("frmThemDonHang").IsLoaded And _
           Not CurrentProject.AllForms("frmTimKiemDon").IsLoaded And _
           Not CurrentProject.AllForms("frmKhachHang").IsLoaded Then
            gCheDoThietKe = True
            Application.Quit acQuitSaveNone
        End If
    End If
End Sub
''' + nav_vba_block("frmQuanLyTonKho")
    close_form(acc, tmp, "frmQuanLyTonKho", vba_kho)

    # 4. sfrmDanhSachDon (Subform for frmTimKiemDon)
    rsrc_ds = (
        "SELECT dh.MaDonHang, dh.NgayLap, kh.TenKhachHang, kh.SoDienThoai, dh.GiamGia, dh.TongTien, dh.TrangThai "
        "FROM DonHang AS dh INNER JOIN KhachHang AS kh ON dh.MaKhachHang = kh.MaKhachHang "
        "ORDER BY dh.NgayLap DESC, dh.MaDonHang DESC;"
    )
    tmp = new_form(acc, 12400, 420, "Danh sách đơn hàng", rsrc_ds, default_view=1, header_h=380, popup=False, scrollbars=2)
    acc.Forms(tmp).AllowAdditions = False
    acc.Forms(tmp).AllowDeletions = False
    acc.Forms(tmp).AllowEdits = False

    lbl(acc, tmp, "h1", "Mã đơn", 80, 60, 1250, 260, SEC_HEADER, 9, True, C_BLUE)
    lbl(acc, tmp, "h2", "Ngày lập", 1410, 60, 2100, 260, SEC_HEADER, 9, True, C_BLUE)
    lbl(acc, tmp, "h3", "Khách hàng", 3590, 60, 2800, 260, SEC_HEADER, 9, True, C_BLUE)
    lbl(acc, tmp, "h4", "Số điện thoại", 6470, 60, 1550, 260, SEC_HEADER, 9, True, C_BLUE)
    lbl(acc, tmp, "h5", "Tổng tiền", 8100, 60, 1850, 260, SEC_HEADER, 9, True, C_BLUE, align=3)
    lbl(acc, tmp, "h6", "Trạng thái", 10050, 60, 2150, 260, SEC_HEADER, 9, True, C_BLUE, align=2)

    txt(acc, tmp, "t1", "MaDonHang", 80, 40, 1250, 330, SEC_DETAIL, 9, True, '"DH"00000', locked=True, border=False)
    txt(acc, tmp, "t2", "NgayLap", 1410, 40, 2100, 330, SEC_DETAIL, 9, False, "dd/mm/yyyy hh:nn", locked=True, border=False)
    txt(acc, tmp, "t3", "TenKhachHang", 3590, 40, 2800, 330, SEC_DETAIL, 9, True, locked=True, border=False)
    txt(acc, tmp, "t4", "SoDienThoai", 6470, 40, 1550, 330, SEC_DETAIL, 9, False, locked=True, border=False)
    txt(acc, tmp, "t5", "TongTien", 8100, 40, 1850, 330, SEC_DETAIL, 9, True, CURRENCY_FMT, locked=True, align=3, border=False)
    st2 = txt(acc, tmp, "t6", "TrangThai", 10050, 40, 2150, 330, SEC_DETAIL, 9, True, locked=True, align=2, border=False)
    add_fc(st2, "Hoàn thành", C_GREEN_TXT, C_GREEN_BG)
    add_fc(st2, "Chờ thanh toán", C_ORANGE_TXT, C_ORANGE_BG)
    add_fc(st2, "Đã hủy", C_RED_TXT, C_RED_BG)

    vba_sfrm_ds = r'''Option Compare Database
Option Explicit

Private Sub Form_Current()
    On Error Resume Next
    If Not Me.Parent Is Nothing Then
        Me.Parent!txtChonMaDH = Nz(Me!MaDonHang, 0)
    End If
End Sub

Private Sub Form_DblClick(Cancel As Integer)
    If Not IsNull(Me!MaDonHang) Then
        gActiveMaDH = Me!MaDonHang
        MoForm "frmThemDonHang", "frmTimKiemDon"
    End If
End Sub
'''
    close_form(acc, tmp, "sfrmDanhSachDon", vba_sfrm_ds)

    # 5. frmTimKiemDon (Main Form 3)
    tmp = new_form(acc, W, 6200, TOPBAR_TITLE, "", default_view=0, header_h=1280, popup=True)
    add_topbar(acc, tmp, W, "Tim")

    rect(acc, tmp, "cardFilt", 240, 180, W - 480, 780, SEC_DETAIL, C_WHITE, C_BORDER)
    lbl(acc, tmp, "lf1", "Tìm mã / tên / SĐT", 420, 430, 2000, 280, SEC_DETAIL, 9, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtTim", "", 2460, 390, 2800, 350, SEC_DETAIL, 10)

    lbl(acc, tmp, "lf2", "Trạng thái", 5480, 430, 1100, 280, SEC_DETAIL, 9, True, C_TEXT_MUTED)
    cbo(acc, tmp, "cboTT", "", 6620, 390, 2050, 350, SEC_DETAIL, "Value List",
        '"Tất cả";"Hoàn thành";"Chờ thanh toán";"Đã hủy"', 1, "3.8cm")

    tgl = acc.CreateControl(tmp, AC_TOGGLE_BUTTON, SEC_DETAIL, "", "", 8880, 370, 1950, 390)
    tgl.Name = "tglTuan"
    tgl.Caption = "Lọc theo tuần"
    tgl.FontName = "Segoe UI"
    tgl.FontSize = 9
    tgl.FontBold = True
    tgl.UseTheme = False
    tgl.BackColor = C_WHITE
    tgl.ForeColor = C_BLUE
    tgl.BorderStyle = 1
    tgl.BorderColor = C_BORDER
    tgl.OnClick = "[Event Procedure]"

    btn(acc, tmp, "btnTatCa", "Tất cả", 10980, 370, 900, 390, SEC_DETAIL, C_TEXT_MUTED, 9)
    btn(acc, tmp, "btnMo", "Mở đơn", 11980, 370, 820, 390, SEC_DETAIL, C_BLUE, 9)

    sf = acc.CreateControl(tmp, AC_SUBFORM, SEC_DETAIL, "", "", 240, 1140, W - 480, 4800)
    sf.Name = "sfrmDS"
    sf.SourceObject = "sfrmDanhSachDon"
    sf.BorderStyle = 1
    sf.BorderColor = C_BORDER
    sf.SpecialEffect = 0

    tb_sel = txt(acc, tmp, "txtChonMaDH", "", 240, 5980, 800, 180, SEC_DETAIL, 8)
    tb_sel.Visible = False

    vba_tim = r'''Option Compare Database
Option Explicit

Private Sub Form_Load()
    Me!cboTT = @@VN(Tất cả)@@
    Me!tglTuan = False
    ApplyFilter
End Sub

Private Sub ApplyFilter()
    Dim f As String, kw As String
    f = "1=1"
    kw = Replace(Trim$(Nz(Me!txtTim, "")), "'", "''")
    If Len(kw) > 0 Then
        If IsNumeric(kw) Then
            f = f & " AND (MaDonHang = " & CLng(kw) & " OR SoDienThoai LIKE '*" & kw & "*')"
        Else
            f = f & " AND (TenKhachHang LIKE '*" & kw & "*' OR SoDienThoai LIKE '*" & kw & "*')"
        End If
    End If
    If Nz(Me!cboTT, "") <> "" And Me!cboTT <> @@VN(Tất cả)@@ Then
        f = f & " AND TrangThai = " & SqlStr(Me!cboTT)
    End If
    With Me!sfrmDS.Form
        If Me!tglTuan = True Then
            .RecordSource = "qryLocDonTheoTuan"
        Else
            .RecordSource = "SELECT dh.MaDonHang, dh.NgayLap, kh.TenKhachHang, kh.SoDienThoai, dh.GiamGia, dh.TongTien, dh.TrangThai " & _
                            "FROM DonHang AS dh INNER JOIN KhachHang AS kh ON dh.MaKhachHang = kh.MaKhachHang " & _
                            "ORDER BY dh.NgayLap DESC, dh.MaDonHang DESC;"
        End If
        .Filter = f
        .FilterOn = True
        .Requery
    End With
End Sub

Private Sub txtTim_AfterUpdate(): ApplyFilter: End Sub
Private Sub cboTT_AfterUpdate(): ApplyFilter: End Sub
Private Sub tglTuan_Click(): ApplyFilter: End Sub

Private Sub btnTatCa_Click()
    Me!txtTim = ""
    Me!cboTT = @@VN(Tất cả)@@
    Me!tglTuan = False
    ApplyFilter
End Sub

Private Sub btnMo_Click()
    Dim id As Long
    id = Val(Nz(Me!txtChonMaDH, 0))
    If id > 0 Then
        gActiveMaDH = id
        MoForm "frmThemDonHang", "frmTimKiemDon"
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    If Not gCheDoThietKe Then
        If Not CurrentProject.AllForms("frmThemDonHang").IsLoaded And _
           Not CurrentProject.AllForms("frmQuanLyTonKho").IsLoaded And _
           Not CurrentProject.AllForms("frmKhachHang").IsLoaded Then
            gCheDoThietKe = True
            Application.Quit acQuitSaveNone
        End If
    End If
End Sub
''' + nav_vba_block("frmTimKiemDon")
    close_form(acc, tmp, "frmTimKiemDon", vba_tim)

    # 6. frmKhachHang
    tmp = new_form(acc, W, 6200, TOPBAR_TITLE, "KhachHang", default_view=0, header_h=1280, popup=True, nav_buttons=True)
    add_topbar(acc, tmp, W, "KH")

    rect(acc, tmp, "cardFilt", 240, 180, W - 480, 740, SEC_DETAIL, C_WHITE, C_BORDER)
    lbl(acc, tmp, "lf1", "Tìm tên / SĐT", 420, 410, 1750, 280, SEC_DETAIL, 9, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtTim", "", 2240, 370, 4200, 350, SEC_DETAIL, 10)
    btn(acc, tmp, "btnXoaLoc", "Tất cả", 6640, 360, 1200, 370, SEC_DETAIL, C_BLUE, 9)

    rect(acc, tmp, "cardBody", 240, 1100, W - 480, 3720, SEC_DETAIL, C_WHITE, C_BORDER)
    lbl(acc, tmp, "l1", "Mã khách hàng", 440, 1400, 2200, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtMaKH", "MaKhachHang", 2740, 1370, 2600, 360, SEC_DETAIL, 10, True, '"KH"0000', locked=True)

    lbl(acc, tmp, "l2", "Ngày đăng ký", 6700, 1400, 1900, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtNgayDK", "NgayDangKy", 8700, 1370, 3900, 360, SEC_DETAIL, 10, fmt="dd/mm/yyyy")

    lbl(acc, tmp, "l3", "Tên khách hàng", 440, 2020, 2200, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtTenKH", "TenKhachHang", 2740, 1990, 3600, 360, SEC_DETAIL, 10)

    lbl(acc, tmp, "l4", "Số điện thoại", 6700, 2020, 1900, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtSDT", "SoDienThoai", 8700, 1990, 3900, 360, SEC_DETAIL, 10)

    lbl(acc, tmp, "l5", "Địa chỉ", 440, 2640, 2200, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtDiaChi", "DiaChi", 2740, 2610, 9860, 360, SEC_DETAIL, 10)

    lbl(acc, tmp, "l6", "Tổng hóa đơn đã mua", 440, 3260, 2200, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtTongHD", "TongHoaDonDaMua", 2740, 3230, 2600, 360, SEC_DETAIL, 10, True, "#,##0", locked=True, align=3)

    lbl(acc, tmp, "l7", "Sản phẩm đã mua", 440, 3880, 2200, 300, SEC_DETAIL, 10, True, C_TEXT_MUTED)
    txt(acc, tmp, "txtSPDaMua", "SanPhamDaMua", 2740, 3850, 9860, 740, SEC_DETAIL, 10, locked=True)

    rect(acc, tmp, "cardAct", 240, 5000, W - 480, 960, SEC_DETAIL, C_WHITE, C_BORDER)
    btn(acc, tmp, "btnThem", "Thêm mới", 440, 5260, 1800, 440, SEC_DETAIL, C_BLUE, 10)
    btn(acc, tmp, "btnLuu", "Lưu", 2380, 5260, 1400, 440, SEC_DETAIL, C_BLUE, 10)
    btn(acc, tmp, "btnCapNhat", "Cập nhật", 3920, 5260, 1800, 440, SEC_DETAIL, C_GREEN_TXT, 10)

    vba_kh = r'''Option Compare Database
Option Explicit

Private Sub txtTim_AfterUpdate()
    Dim kw As String
    kw = Replace(Trim$(Nz(Me!txtTim, "")), "'", "''")
    If Len(kw) > 0 Then
        Me.Filter = "TenKhachHang LIKE '*" & kw & "*' OR SoDienThoai LIKE '*" & kw & "*'"
        Me.FilterOn = True
    Else
        Me.FilterOn = False
    End If
End Sub

Private Sub btnXoaLoc_Click()
    Me!txtTim = ""
    Me.FilterOn = False
    Me.Requery
End Sub

Private Sub btnThem_Click()
    DoCmd.GoToRecord , , acNewRec
    Me!txtNgayDK = Date
    Me!txtTongHD = 0
    Me!txtTenKH.SetFocus
End Sub

Private Sub btnLuu_Click()
    On Error GoTo ErrHandler
    If Len(Trim$(Nz(Me!txtTenKH, ""))) < 2 Then
        MsgBoxVN @@VN(Tên khách hàng tối thiểu 2 ký tự.)@@, vbExclamation + vbOKOnly
        Exit Sub
    End If
    If Trim$(Nz(Me!txtSDT, "")) = "" Then Me!txtSDT = Null
    DoCmd.RunCommand acCmdSaveRecord
    MsgBoxVN @@VN(Đã lưu khách hàng.)@@, vbInformation + vbOKOnly
    Exit Sub
ErrHandler:
    MsgBoxVN Err.Description, vbExclamation + vbOKOnly
End Sub

Private Sub btnCapNhat_Click()
    CapNhatTatCaKhachHang
    Me.Requery
    MsgBoxVN @@VN(Đã cập nhật dữ liệu mua hàng.)@@, vbInformation + vbOKOnly
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    If Not gCheDoThietKe Then
        If Not CurrentProject.AllForms("frmThemDonHang").IsLoaded And _
           Not CurrentProject.AllForms("frmQuanLyTonKho").IsLoaded And _
           Not CurrentProject.AllForms("frmTimKiemDon").IsLoaded Then
            gCheDoThietKe = True
            Application.Quit acQuitSaveNone
        End If
    End If
End Sub
''' + nav_vba_block("frmKhachHang")
    close_form(acc, tmp, "frmKhachHang", vba_kh)

    acc.DoCmd.OpenModule("modSimple")
    acc.DoCmd.RunCommand(125)
    acc.DoCmd.Close(AC_MODULE, "modSimple", 1)


# ==============================================================================
# 6. EXACT 1 REPORT: rptTongHopDoanhThu (White + Blue)
# ==============================================================================
def build_report(acc):
    rsrc = (
        'SELECT DateValue(NgayLap) AS Ngay, Count(MaDonHang) AS SoDonHang, CCur(Sum(TongTien)) AS DoanhThu '
        'FROM DonHang WHERE TrangThai = "Hoàn thành" '
        'GROUP BY DateValue(NgayLap) ORDER BY DateValue(NgayLap) DESC;'
    )
    rpt = acc.CreateReport()
    tmp = rpt.Name
    rpt.Caption = "Báo cáo tổng hợp doanh thu"
    rpt.RecordSource = rsrc
    rpt.Width = 10200
    acc.RunCommand(37)
    rpt.ReportHeader.Height = 980
    rpt.ReportHeader.BackColor = C_BLUE
    rpt.PageHeaderSection.Height = 440
    rpt.PageHeaderSection.BackColor = C_NAV_BG
    rpt.Detail.Height = 360
    rpt.ReportFooter.Height = 520
    rpt.ReportFooter.BackColor = C_BLUE_LIGHT
    rpt.PageFooterSection.Height = 340
    del rpt

    def rlbl(n, cap, l, t, w, h, sec, size=10, bold=False, col=C_TEXT, align=1):
        c = acc.CreateReportControl(tmp, AC_LABEL, sec, "", "", l, t, w, h)
        c.Name = n
        c.Caption = cap
        c.FontName = "Segoe UI"
        c.FontSize = size
        c.FontBold = bold
        c.ForeColor = col
        c.TextAlign = align
        c.BackStyle = 0
        c.BorderStyle = 0

    def rtxt(n, src, l, t, w, h, sec, size=10, bold=False, fmt="", col=C_TEXT, align=1):
        c = acc.CreateReportControl(tmp, AC_TEXTBOX, sec, "", src, l, t, w, h)
        c.Name = n
        c.FontName = "Segoe UI"
        c.FontSize = size
        c.FontBold = bold
        c.ForeColor = col
        c.TextAlign = align
        c.BackStyle = 0
        c.BorderStyle = 0
        if fmt:
            c.Format = fmt

    rlbl("rt", "BÁO CÁO TỔNG HỢP DOANH THU", 200, 220, 7200, 500, 1, 16, True, C_WHITE)
    rtxt("rd", '="Ngày: " & Format(Now(),"dd/mm/yyyy")', 7400, 320, 2500, 300, 1, 9, False, "", C_WHITE, 3)

    rlbl("h1", "Ngày", 200, 80, 3000, 280, 3, 10, True, C_BLUE, 1)
    rlbl("h2", "Số đơn hàng", 3400, 80, 2600, 280, 3, 10, True, C_BLUE, 2)
    rlbl("h3", "Doanh thu", 6200, 80, 3700, 280, 3, 10, True, C_BLUE, 3)

    rtxt("t1", "Ngay", 200, 40, 3000, 280, 0, 10, False, "dd/mm/yyyy", C_TEXT, 1)
    rtxt("t2", "SoDonHang", 3400, 40, 2600, 280, 0, 10, False, "#,##0", C_TEXT, 2)
    rtxt("t3", "DoanhThu", 6200, 40, 3700, 280, 0, 10, True, CURRENCY_FMT, C_TEXT, 3)

    rlbl("fs", "TỔNG CỘNG", 200, 100, 3000, 320, 2, 11, True, C_BLUE, 1)
    rtxt("f1", "=Sum([SoDonHang])", 3400, 100, 2600, 320, 2, 11, True, "#,##0", C_BLUE, 2)
    rtxt("f2", "=Sum([DoanhThu])", 6200, 100, 3700, 320, 2, 11, True, CURRENCY_FMT, C_BLUE, 3)

    rtxt("pg", '="Trang " & [Page] & " / " & [Pages]', 7400, 40, 2500, 260, 4, 9, False, "", C_TEXT_MUTED, 3)

    gc.collect()
    acc.DoCmd.Close(AC_REPORT, tmp, 1)
    acc.DoCmd.Rename("rptTongHopDoanhThu", AC_REPORT, tmp)


def build_macro(acc):
    mpath = os.path.join(OUT_DIR, "_AutoExec.txt")
    content = (
        'Version =196611\r\n'
        'ColumnsShown =8\r\n'
        'Begin\r\n'
        '    Action ="OpenForm"\r\n'
        '    Argument ="frmThemDonHang"\r\n'
        '    Argument ="0"\r\n'
        '    Argument =""\r\n'
        '    Argument =""\r\n'
        '    Argument ="-1"\r\n'
        '    Argument ="0"\r\n'
        'End\r\n'
    )
    with open(mpath, "w", encoding="utf-16") as f:
        f.write(content)
    acc.LoadFromText(AC_MACRO, "AutoExec", mpath)
    os.remove(mpath)


def set_startup(db):
    for pname, ptype, pval in [
        ("AppTitle", DB_TEXT, TOPBAR_TITLE),
        ("StartUpForm", DB_TEXT, "frmThemDonHang"),
        ("UseMDIMode", DB_BYTE, 1),
        ("AllowBypassKey", DB_BOOLEAN, True),
        ("AllowSpecialKeys", DB_BOOLEAN, True),
    ]:
        set_prop(db, pname, ptype, pval)


# ==============================================================================
# 7. DEMO DATA (16 Products, 10 Customers, 20 Orders incl. 8 in last 7 days)
# ==============================================================================
def seed_data(acc, db):
    rng = random.Random(20261231)
    now = datetime.now()

    products = [
        ("NB001", "Nhẫn bạc đá CZ tròn", 20, 350000, "Bạc 925", 2.40, "Nhẫn", "Ni 11", "Việt Nam"),
        ("NB002", "Nhẫn bạc trơn tối giản", 18, 280000, "Bạc 925", 2.10, "Nhẫn", "Ni 12", "Việt Nam"),
        ("NB003", "Nhẫn bạc nam bản vuông", 9, 690000, "Bạc 950", 5.80, "Nhẫn", "Ni 17", "Thái Lan"),
        ("NB004", "Nhẫn bạc vương miện", 14, 390000, "Bạc 925", 2.35, "Nhẫn", "Ni 10", "Trung Quốc"),
        ("DC001", "Dây chuyền mắt xích", 15, 550000, "Bạc 925", 4.20, "Dây chuyền", "45 cm", "Việt Nam"),
        ("DC002", "Dây chuyền bạc Ý xoắn", 12, 650000, "Bạc 925", 5.10, "Dây chuyền", "45 cm", "Thái Lan"),
        ("DC003", "Dây chuyền nam đốt trúc", 6, 1490000, "Bạc 999", 12.50, "Dây chuyền", "52 cm", "Việt Nam"),
        ("MD001", "Mặt dây trái tim CZ", 16, 310000, "Bạc 925", 1.85, "Mặt dây chuyền", "1.2 cm", "Trung Quốc"),
        ("MD002", "Mặt dây cỏ bốn lá", 22, 290000, "Bạc 925", 1.70, "Mặt dây chuyền", "1.4 cm", "Việt Nam"),
        ("LT001", "Lắc tay cỏ bốn lá", 11, 490000, "Bạc 925", 3.90, "Lắc tay", "16 cm", "Thái Lan"),
        ("LT002", "Lắc tay charm trái tim", 4, 560000, "Bạc 925", 4.30, "Lắc tay", "17 cm", "Trung Quốc"),
        ("VT001", "Vòng tay kiềng trơn", 7, 1650000, "Bạc 999", 14.50, "Vòng tay", "Freesize", "Việt Nam"),
        ("BT001", "Bông tai ngọc trai", 19, 270000, "Bạc 925", 1.90, "Bông tai", "0.8 cm", "Trung Quốc"),
        ("BT002", "Bông tai nụ đá CZ", 25, 230000, "Bạc 925", 1.20, "Bông tai", "0.4 cm", "Thái Lan"),
        ("LC001", "Lắc chân chuông nhỏ", 10, 410000, "Bạc 925", 3.20, "Lắc chân", "23 cm", "Việt Nam"),
        ("BO001", "Bộ trang sức hoa tuyết", 5, 1180000, "Bạc 950", 8.80, "Bộ trang sức", "Combo 3", "Thái Lan"),
    ]
    rs = db.OpenRecordset("SanPham", DB_OPEN_DYNASET)
    for row in products:
        rs.AddNew()
        for col, val in zip(["MaSanPham", "TenSanPham", "SoLuong", "GiaBan", "LoaiBac", "KhoiLuong", "LoaiTrangSuc", "Size", "XuatXu"], row):
            rs.Fields(col).Value = val
        rs.Update()
    rs.Close()

    customers = [
        ("Nguyễn Minh Anh", "0902000001", "12 Lê Lợi, Q.1, TP.HCM"),
        ("Trần Hoàng Nam", "0902000002", "45 Hai Bà Trưng, Q.3, TP.HCM"),
        ("Lê Thu Thảo", "0902000003", "88 Nguyễn Trãi, Q.5, TP.HCM"),
        ("Phạm Gia Huy", "0902000004", "102 Võ Văn Tần, Q.3, TP.HCM"),
        ("Võ Ngọc Hân", "0902000005", "27 Phan Xích Long, Phú Nhuận"),
        ("Đặng Quốc Bảo", "0902000006", "19 Cách Mạng Tháng 8, Q.10"),
        ("Bùi Thanh Trúc", "0902000007", "64 Trần Hưng Đạo, Q.1, TP.HCM"),
        ("Hoàng Anh Tuấn", "0902000008", "33 Nguyễn Văn Cừ, Q.5, TP.HCM"),
        ("Huỳnh Bảo Ngọc", "0902000009", "71 Điện Biên Phủ, Bình Thạnh"),
    ]
    walk_id = acc.Eval("GetWalkInId()")
    kh_ids = [walk_id]
    rs = db.OpenRecordset("KhachHang", DB_OPEN_DYNASET)
    for cname, phone, addr in customers:
        rs.AddNew()
        rs.Fields("TenKhachHang").Value = cname
        rs.Fields("SoDienThoai").Value = phone
        rs.Fields("DiaChi").Value = addr
        rs.Fields("TongHoaDonDaMua").Value = 0
        rs.Fields("NgayDangKy").Value = (now - timedelta(days=rng.randint(5, 60))).replace(hour=0, minute=0, second=0, microsecond=0)
        rs.Update()
        rs.Bookmark = rs.LastModified
        kh_ids.append(rs.Fields("MaKhachHang").Value)
    rs.Close()

    # 20 Orders: 8 within last 7 days, 12 older (8..40 days)
    rs_dh = db.OpenRecordset("DonHang", DB_OPEN_DYNASET)
    rs_ct = db.OpenRecordset("ChiTietDonHang", DB_OPEN_DYNASET)
    for i in range(20):
        if i < 8:
            dt = now - timedelta(days=rng.randint(0, 6), hours=rng.randint(0, 8))
        else:
            dt = now - timedelta(days=rng.randint(8, 40), hours=rng.randint(0, 8))

        status = "Hoàn thành" if i < 15 else ("Chờ thanh toán" if i < 18 else "Đã hủy")
        kh_id = walk_id if i % 5 == 0 else rng.choice(kh_ids[1:])
        chosen = rng.sample(products, rng.randint(2, 3))

        rs_dh.AddNew()
        rs_dh.Fields("MaKhachHang").Value = kh_id
        rs_dh.Fields("NgayLap").Value = dt
        rs_dh.Fields("GiamGia").Value = 0
        rs_dh.Fields("TongTien").Value = 0
        rs_dh.Fields("TrangThai").Value = status
        rs_dh.Update()
        rs_dh.Bookmark = rs_dh.LastModified
        dh_id = rs_dh.Fields("MaDonHang").Value

        sub = 0
        for p in chosen:
            qty = rng.randint(1, 2)
            ldisc = 20000 if qty == 2 else 0
            rs_ct.AddNew()
            rs_ct.Fields("MaDonHang").Value = dh_id
            rs_ct.Fields("MaSanPham").Value = p[0]
            rs_ct.Fields("SoLuong").Value = qty
            rs_ct.Fields("DonGia").Value = p[3]
            rs_ct.Fields("GiamGia").Value = ldisc
            rs_ct.Update()
            sub += qty * p[3] - ldisc

        inv_disc = 50000 if sub >= 1000000 else 0
        rs_dh.Edit()
        rs_dh.Fields("GiamGia").Value = inv_disc
        rs_dh.Fields("TongTien").Value = (sub - inv_disc) if status == "Hoàn thành" else 0
        rs_dh.Update()
    rs_ct.Close()
    rs_dh.Close()

    acc.Eval("CapNhatTatCaKhachHang()")


def close_all(acc):
    for ot, coll in [(AC_FORM, acc.Forms), (AC_REPORT, acc.Reports)]:
        try:
            for n in [coll(i).Name for i in range(coll.Count)]:
                acc.DoCmd.Close(ot, n, 2)
        except Exception:
            pass


def build_db(path: str, with_demo: bool):
    if os.path.exists(path):
        os.remove(path)
    acc = win32com.client.Dispatch("Access.Application")
    acc.Visible = False
    try:
        acc.NewCurrentDatabase(path)
        db = acc.CurrentDb()
        build_schema(db)
        build_queries(db)
        build_vba(acc)
        build_forms(acc)
        build_report(acc)
        build_macro(acc)
        set_startup(db)
        if with_demo:
            seed_data(acc, db)
            if os.path.exists(PDF_OUT):
                os.remove(PDF_OUT)
            acc.DoCmd.OutputTo(AC_REPORT, "rptTongHopDoanhThu", "PDF Format (*.pdf)", PDF_OUT, False)
            assert os.path.exists(PDF_OUT) and os.path.getsize(PDF_OUT) > 1000
            print(f"Exported PDF: {PDF_OUT} ({os.path.getsize(PDF_OUT)} bytes)")
        print(f"Built OK: {path}")
    finally:
        close_all(acc)
        try:
            acc.CloseCurrentDatabase()
        except Exception:
            pass
        try:
            acc.Quit(2)
        except Exception:
            pass


def scalar(db, sql: str):
    rs = db.OpenRecordset(sql)
    val = rs.Fields(0).Value
    rs.Close()
    return val


def run_tests():
    if os.path.exists(TMP_TEST_DB):
        os.remove(TMP_TEST_DB)
    acc = win32com.client.Dispatch("Access.Application")
    acc.Visible = False
    try:
        acc.NewCurrentDatabase(TMP_TEST_DB)
        db = acc.CurrentDb()
        build_schema(db)
        build_queries(db)
        build_vba(acc)

        tbls = sorted([t.Name for t in db.TableDefs if not t.Name.startswith("MSys") and not t.Name.startswith("~")])
        assert tbls == ["ChiTietDonHang", "DonHang", "KhachHang", "SanPham"], tbls
        rels = [r.Name for r in db.Relations if not r.Table.startswith("MSys")]
        assert len(rels) == 3, rels

        # Checkout + Customer update + Cancel + Double-cancel test
        db.Execute("INSERT INTO SanPham (MaSanPham, TenSanPham, SoLuong, GiaBan, LoaiBac, KhoiLuong, LoaiTrangSuc, Size, XuatXu) VALUES ('SP1', 'Nhẫn test', 10, 300000, 'Bạc 925', 2.0, 'Nhẫn', 'Ni 11', 'Việt Nam')", 128)
        db.Execute("INSERT INTO KhachHang (TenKhachHang, SoDienThoai) VALUES ('Khách Test', '0908888777')", 128)
        kh_id = scalar(db, "SELECT MaKhachHang FROM KhachHang WHERE SoDienThoai='0908888777'")
        db.Execute(f"INSERT INTO DonHang (MaKhachHang, GiamGia, TongTien, TrangThai) VALUES ({kh_id}, 50000, 0, 'Chờ thanh toán')", 128)
        dh_id = scalar(db, "SELECT Max(MaDonHang) FROM DonHang")
        db.Execute(f"INSERT INTO ChiTietDonHang (MaDonHang, MaSanPham, SoLuong, DonGia, GiamGia) VALUES ({dh_id}, 'SP1', 2, 300000, 0)", 128)

        assert bool(acc.Eval(f"ThanhToanDonHang({dh_id})"))
        assert scalar(db, "SELECT SoLuong FROM SanPham WHERE MaSanPham='SP1'") == 8
        assert scalar(db, f"SELECT TongTien FROM DonHang WHERE MaDonHang={dh_id}") == 550000
        assert scalar(db, f"SELECT TongHoaDonDaMua FROM KhachHang WHERE MaKhachHang={kh_id}") == 1
        assert scalar(db, f"SELECT SanPhamDaMua FROM KhachHang WHERE MaKhachHang={kh_id}") == "Nhẫn test"

        assert not bool(acc.Eval(f"ThanhToanDonHang({dh_id})"))
        assert bool(acc.Eval(f"HuyDonHang({dh_id})"))
        assert scalar(db, "SELECT SoLuong FROM SanPham WHERE MaSanPham='SP1'") == 10
        assert scalar(db, f"SELECT TongHoaDonDaMua FROM KhachHang WHERE MaKhachHang={kh_id}") == 0
        assert not bool(acc.Eval(f"HuyDonHang({dh_id})"))
        assert scalar(db, "SELECT SoLuong FROM SanPham WHERE MaSanPham='SP1'") == 10
        print("ALL AUTOMATED CHECKS PASSED!")
    finally:
        close_all(acc)
        try:
            acc.CloseCurrentDatabase()
        except Exception:
            pass
        try:
            acc.Quit(2)
        except Exception:
            pass
        if os.path.exists(TMP_TEST_DB):
            try:
                os.remove(TMP_TEST_DB)
            except Exception:
                pass


def main():
    pythoncom.CoInitialize()
    build_db(EMPTY_DB, with_demo=False)
    build_db(DEMO_DB, with_demo=True)
    run_tests()


if __name__ == "__main__":
    main()
