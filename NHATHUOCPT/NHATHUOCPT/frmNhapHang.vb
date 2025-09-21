Imports System.Data.SqlClient
Imports System.Data
Imports System.Drawing.Printing
Imports System.Windows.Forms

Public Class frmNhapHang

    ' Biến để lưu dữ liệu chi tiết nhập hàng
    Private dtChiTietNhapHang As DataTable
    ' Biến để lưu mã thuốc vừa được chọn từ form tìm kiếm
    Private maThuocVuaChon As Integer
    ' Biến để lưu mã nhập hàng vừa được tạo để in hóa đơn
    Private currentMaNhapHangToPrint As Integer

    ' Biến toàn cục để lưu dữ liệu in
    Private dtPrintHeaderNhapHang As DataTable
    Private dtPrintDetailsNhapHang As DataTable

    ' Biến để lưu tên người dùng
    Private _userName As String

    ' Thêm constructor để nhận tên người dùng từ frmMain
    Public Sub New(ByVal user As String)
        InitializeComponent()
        Me._userName = user
    End Sub

    ' Hàm khởi tạo và tải dữ liệu ban đầu
    Private Sub frmNhapHang_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' 1. Khởi tạo DataTable cho dgvChiTietNhapHang
        dtChiTietNhapHang = New DataTable()
        dtChiTietNhapHang.Columns.Add("MaThuoc", GetType(Integer))
        dtChiTietNhapHang.Columns.Add("TenThuoc", GetType(String))
        dtChiTietNhapHang.Columns.Add("SoLuongNhap", GetType(Integer))
        dtChiTietNhapHang.Columns.Add("DonGiaNhapTaiThoiDiem", GetType(Decimal))
        dtChiTietNhapHang.Columns.Add("ThanhTien", GetType(Decimal))

        ' Gán DataTable làm nguồn dữ liệu cho DataGridView
        dgvChiTietNhapHang.DataSource = dtChiTietNhapHang

        ' 2. Tải danh sách nhà cung cấp vào ComboBox
        LoadNhaCungCap()

        ' Vô hiệu hóa nút In Hóa Đơn ban đầu
        btnInHoaDon.Enabled = False

        ' Cập nhật tổng tiền ban đầu (sẽ là 0)
        CapNhatTongTien()
    End Sub

    ' Tải danh sách nhà cung cấp từ cơ sở dữ liệu và điền vào ComboBox.
    Private Sub LoadNhaCungCap()
        Dim ConString As String = "Data Source=DESKTOP-RK96TBH\SQLEXPRESS;Initial Catalog=QuanLyNhaThuoc;Integrated Security=True"
        Using con As New SqlConnection(ConString)
            Dim query As String = "SELECT MaNhaCungCap, TenNhaCungCap FROM NhaCungCap"
            Using adapter As New SqlDataAdapter(query, con)
                Dim dt As New DataTable()
                adapter.Fill(dt)

                cboNhaCungCap.DataSource = dt
                cboNhaCungCap.DisplayMember = "TenNhaCungCap"
                cboNhaCungCap.ValueMember = "MaNhaCungCap"
            End Using
        End Using
    End Sub

    ' Xử lý sự kiện nhấn nút tìm kiếm để mở form tìm thuốc.
    Private Sub btnTimKiem_Click(sender As Object, e As EventArgs) Handles btnTimKiem.Click
        Dim frm As New frmTimThuocNhap()
        ' Lắng nghe sự kiện khi một thuốc được chọn từ form tìm kiếm.
        AddHandler frm.DrugSelected, AddressOf frmTimThuocNhap_DrugSelected
        frm.ShowDialog()
    End Sub

    ' Xử lý sự kiện khi một thuốc được chọn từ form tìm kiếm.
    Private Sub frmTimThuocNhap_DrugSelected(ByVal maThuoc As Integer, ByVal tenThuoc As String, ByVal donGia As Decimal)
        ' Gán giá trị donGia cho txtDonGiaNhap
        txtDonGiaNhap.Text = donGia.ToString()

        ' Kiểm tra xem thuốc đã tồn tại trong danh sách nhập chưa.
        Dim existingRow As DataRow = dtChiTietNhapHang.AsEnumerable().FirstOrDefault(Function(row) row.Field(Of Integer)("MaThuoc") = maThuoc)

        If existingRow Is Nothing Then
            ' Nếu chưa, thêm một hàng mới vào DataTable.
            Dim newRow As DataRow = dtChiTietNhapHang.NewRow()
            newRow("MaThuoc") = maThuoc
            newRow("TenThuoc") = tenThuoc
            newRow("SoLuongNhap") = 1 ' Số lượng mặc định là 1
            newRow("DonGiaNhapTaiThoiDiem") = donGia ' Lấy đơn giá từ thuốc đã chọn
            newRow("ThanhTien") = 1 * donGia ' Tính thành tiền
            dtChiTietNhapHang.Rows.Add(newRow)

            ' Lưu lại mã thuốc vừa chọn để cập nhật số lượng sau này
            maThuocVuaChon = maThuoc

            ' Tự động đưa con trỏ chuột đến ô txtSoLuongNhap
            txtSoLuongNhap.Focus()

            CapNhatTongTien()
        Else
            ' Nếu đã tồn tại, thông báo cho người dùng.
            MessageBox.Show("Thuốc này đã có trong danh sách nhập hàng. Vui lòng cập nhật trực tiếp số lượng và đơn giá.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information)
        End If
    End Sub

    ' Xử lý sự kiện nhấn phím trên txtSoLuongNhap
    Private Sub txtSoLuongNhap_KeyDown(sender As Object, e As KeyEventArgs) Handles txtSoLuongNhap.KeyDown
        ' Nếu người dùng nhấn phím Enter
        If e.KeyCode = Keys.Enter Then
            ' Ngăn không cho tiếng "bíp" xuất hiện
            e.SuppressKeyPress = True

            ' Kiểm tra nếu đã có thuốc được chọn và nhập số lượng
            If maThuocVuaChon <> 0 AndAlso Not String.IsNullOrWhiteSpace(txtSoLuongNhap.Text) Then
                Dim soLuong As Integer = 0
                ' Thử chuyển đổi giá trị trong TextBox sang số nguyên
                If Integer.TryParse(txtSoLuongNhap.Text, soLuong) Then
                    If soLuong > 0 Then
                        ' Tìm hàng trong DataTable tương ứng với thuốc vừa chọn
                        Dim rowToUpdate As DataRow = dtChiTietNhapHang.AsEnumerable().FirstOrDefault(Function(row) row.Field(Of Integer)("MaThuoc") = maThuocVuaChon)

                        If rowToUpdate IsNot Nothing Then
                            ' Cập nhật số lượng nhập mới
                            rowToUpdate("SoLuongNhap") = soLuong

                            ' Tính lại thành tiền
                            Dim donGia As Decimal = CDec(rowToUpdate("DonGiaNhapTaiThoiDiem"))
                            rowToUpdate("ThanhTien") = soLuong * donGia

                            ' Cập nhật tổng tiền
                            CapNhatTongTien()
                        End If
                    Else
                        MessageBox.Show("Số lượng phải lớn hơn 0.", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    End If
                Else
                    MessageBox.Show("Số lượng không hợp lệ. Vui lòng nhập một số nguyên.", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error)
                End If
            Else
                MessageBox.Show("Vui lòng nhập số lượng.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            End If

            ' Xóa giá trị trong TextBox sau khi cập nhật thành công
            txtSoLuongNhap.Text = ""
            maThuocVuaChon = 0
        End If
    End Sub

    ' Xử lý sự kiện CellValueChanged để tự động tính lại "ThanhTien".
    Private Sub dgvChiTietNhapHang_CellValueChanged(sender As Object, e As DataGridViewCellEventArgs) Handles dgvChiTietNhapHang.CellValueChanged
        If e.RowIndex >= 0 Then
            Dim row As DataGridViewRow = dgvChiTietNhapHang.Rows(e.RowIndex)

            ' Chỉ cập nhật nếu cột "SoLuongNhap" hoặc "DonGiaNhapTaiThoiDiem" thay đổi.
            If e.ColumnIndex = dgvChiTietNhapHang.Columns("SoLuongNhap").Index OrElse e.ColumnIndex = dgvChiTietNhapHang.Columns("DonGiaNhapTaiThoiDiem").Index Then
                Dim soLuong As Integer = 0
                Dim donGia As Decimal = 0

                If Not String.IsNullOrWhiteSpace(row.Cells("SoLuongNhap").Value?.ToString()) Then
                    Integer.TryParse(row.Cells("SoLuongNhap").Value.ToString(), soLuong)
                End If
                If Not String.IsNullOrWhiteSpace(row.Cells("DonGiaNhapTaiThoiDiem").Value?.ToString()) Then
                    Decimal.TryParse(row.Cells("DonGiaNhapTaiThoiDiem").Value.ToString(), donGia)
                End If

                row.Cells("ThanhTien").Value = soLuong * donGia
                CapNhatTongTien()
            End If
        End If
    End Sub

    ' Tính toán và cập nhật tổng tiền của danh sách nhập hàng.
    Private Sub CapNhatTongTien()
        Dim tongTien As Decimal = 0
        For Each row As DataRow In dtChiTietNhapHang.Rows
            tongTien += CDec(row("ThanhTien"))
        Next

        ' Cập nhật hiển thị tổng tiền lên Label
        ' (Bạn cần có một Label trên form tên là lblTongTien)
        lblTongTien.Text = tongTien.ToString("N0") & " VNĐ"
    End Sub

    ' Xử lý sự kiện nhấn nút Lưu/Nhập hàng.
    Private Sub btnLuu_Click(sender As Object, e As EventArgs) Handles btnLuu.Click
        If dtChiTietNhapHang.Rows.Count = 0 Then
            MessageBox.Show("Vui lòng thêm sản phẩm vào danh sách nhập hàng trước khi lưu.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim ConString As String = "Data Source=DESKTOP-RK96TBH\SQLEXPRESS;Initial Catalog=QuanLyNhaThuoc;Integrated Security=True"
        Using con As New SqlConnection(ConString)
            con.Open()
            ' Sử dụng transaction để đảm bảo tất cả các thao tác thành công hoặc thất bại cùng nhau.
            Dim transaction As SqlTransaction = con.BeginTransaction()

            Try
                ' 1. Chèn vào bảng NhapHang.
                Dim maNhaCungCap As Integer = CInt(cboNhaCungCap.SelectedValue)
                Dim tongTien As Decimal = 0
                For Each row As DataRow In dtChiTietNhapHang.Rows
                    tongTien += CDec(row("ThanhTien"))
                Next

                Dim insertNhapHangQuery As String = "INSERT INTO NhapHang (MaNhaCungCap, NgayNhap, TongTien) VALUES (@MaNhaCungCap, GETDATE(), @TongTien); SELECT SCOPE_IDENTITY();"
                Dim cmdNhapHang As New SqlCommand(insertNhapHangQuery, con, transaction)
                cmdNhapHang.Parameters.AddWithValue("@MaNhaCungCap", maNhaCungCap)
                cmdNhapHang.Parameters.AddWithValue("@TongTien", tongTien)

                currentMaNhapHangToPrint = CInt(cmdNhapHang.ExecuteScalar())

                ' 2. Chèn vào ChiTietNhapHang và cập nhật tồn kho.
                Dim insertChiTietQuery As String = "INSERT INTO ChiTietNhapHang (MaNhapHang, MaThuoc, SoLuongNhap, DonGiaNhapTaiThoiDiem) VALUES (@MaNhapHang, @MaThuoc, @SoLuongNhap, @DonGiaNhap)"
                Dim updateThuocQuery As String = "UPDATE Thuoc SET SoLuongTonKho = SoLuongTonKho + @SoLuongNhap WHERE MaThuoc = @MaThuoc"

                For Each row As DataRow In dtChiTietNhapHang.Rows
                    ' Chèn vào ChiTietNhapHang.
                    Dim cmdChiTiet As New SqlCommand(insertChiTietQuery, con, transaction)
                    cmdChiTiet.Parameters.AddWithValue("@MaNhapHang", currentMaNhapHangToPrint)
                    cmdChiTiet.Parameters.AddWithValue("@MaThuoc", CInt(row("MaThuoc")))
                    cmdChiTiet.Parameters.AddWithValue("@SoLuongNhap", CInt(row("SoLuongNhap")))
                    cmdChiTiet.Parameters.AddWithValue("@DonGiaNhap", CDec(row("DonGiaNhapTaiThoiDiem")))
                    cmdChiTiet.ExecuteNonQuery()

                    ' Cập nhật tồn kho.
                    Dim cmdUpdateThuoc As New SqlCommand(updateThuocQuery, con, transaction)
                    cmdUpdateThuoc.Parameters.AddWithValue("@SoLuongNhap", CInt(row("SoLuongNhap")))
                    cmdUpdateThuoc.Parameters.AddWithValue("@MaThuoc", CInt(row("MaThuoc")))
                    cmdUpdateThuoc.ExecuteNonQuery()
                Next

                ' Commit transaction nếu tất cả các thao tác thành công.
                transaction.Commit()
                MessageBox.Show("Nhập hàng thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information)

                ' Kích hoạt nút In Hóa Đơn sau khi lưu thành công
                btnInHoaDon.Enabled = True

            Catch ex As Exception
                ' Rollback transaction nếu có lỗi xảy ra.
                transaction.Rollback()
                MessageBox.Show($"Đã xảy ra lỗi khi lưu phiếu nhập: {ex.Message}", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Using
    End Sub

    ' Xóa các mặt hàng đã chọn khỏi DataGridView.
    Private Sub btnXoa_Click(sender As Object, e As EventArgs) Handles btnXoa.Click
        If dgvChiTietNhapHang.SelectedRows.Count > 0 Then
            Dim confirmResult As DialogResult = MessageBox.Show("Bạn có chắc chắn muốn xóa các mặt hàng đã chọn?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Warning)
            If confirmResult = DialogResult.Yes Then
                For Each row As DataGridViewRow In dgvChiTietNhapHang.SelectedRows
                    ' Xóa hàng từ DataTable, không phải trực tiếp từ DataGridView.
                    dtChiTietNhapHang.Rows.RemoveAt(row.Index)
                Next
                CapNhatTongTien()
                MessageBox.Show("Đã xóa các mặt hàng đã chọn.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information)
            End If
        Else
            MessageBox.Show("Vui lòng chọn ít nhất một mặt hàng để xóa.", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End If
    End Sub

    ' Đặt lại form bằng cách xóa tất cả dữ liệu.
    Private Sub btnReset_Click(sender As Object, e As EventArgs) Handles btnReset.Click
        Dim confirmResult As DialogResult = MessageBox.Show("Bạn có chắc chắn muốn tạo phiếu nhập mới?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Warning)
        If confirmResult = DialogResult.Yes Then
            dtChiTietNhapHang.Clear()
            CapNhatTongTien()
            ' Vô hiệu hóa lại nút In Hóa Đơn khi reset
            btnInHoaDon.Enabled = False
            MessageBox.Show("Hóa đơn đã được lưu. Bạn có thể tạo phiếu nhập mới.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information)
        End If
    End Sub

    ' Hàm tải dữ liệu hóa đơn nhập hàng để in
    Private Function LoadImportInvoiceData(maNhapHang As Integer) As Boolean
        Dim ConString As String = "Data Source=DESKTOP-RK96TBH\SQLEXPRESS;Initial Catalog=QuanLyNhaThuoc;Integrated Security=True"

        dtPrintHeaderNhapHang = New DataTable()
        dtPrintDetailsNhapHang = New DataTable()

        Using con As New SqlConnection(ConString)
            Try
                con.Open()

                Dim queryHeader As String = "SELECT NH.MaNhapHang, NH.NgayNhap, NH.TongTien, NCC.TenNhaCungCap " &
                                             "FROM NhapHang NH JOIN NhaCungCap NCC ON NH.MaNhaCungCap = NCC.MaNhaCungCap " &
                                             "WHERE NH.MaNhapHang = @MaNhapHang"
                Using cmdHeader As New SqlCommand(queryHeader, con)
                    cmdHeader.Parameters.AddWithValue("@MaNhapHang", maNhapHang)
                    Dim adapterHeader As New SqlDataAdapter(cmdHeader)
                    adapterHeader.Fill(dtPrintHeaderNhapHang)
                End Using

                Dim queryDetails As String = "SELECT T.TenThuoc, CTNH.SoLuongNhap, CTNH.DonGiaNhapTaiThoiDiem, " &
                                             "(CTNH.SoLuongNhap * CTNH.DonGiaNhapTaiThoiDiem) AS ThanhTien " &
                                             "FROM ChiTietNhapHang CTNH JOIN Thuoc T ON CTNH.MaThuoc = T.MaThuoc " &
                                             "WHERE CTNH.MaNhapHang = @MaNhapHang"
                Using cmdDetails As New SqlCommand(queryDetails, con)
                    cmdDetails.Parameters.AddWithValue("@MaNhapHang", maNhapHang)
                    Dim adapterDetails As New SqlDataAdapter(cmdDetails)
                    adapterDetails.Fill(dtPrintDetailsNhapHang)
                End Using

                Return dtPrintHeaderNhapHang.Rows.Count > 0
            Catch ex As Exception
                MessageBox.Show("Lỗi khi tải dữ liệu hóa đơn nhập hàng để in: " & ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return False
            End Try
        End Using
    End Function

    ' Xử lý sự kiện vẽ trang in cho hóa đơn nhập hàng
    Private Sub PrintDocumentNhapHang_PrintPage(sender As Object, e As PrintPageEventArgs)
        Dim g As Graphics = e.Graphics
        Dim yPos As Single = 100
        Dim leftMargin As Single = e.MarginBounds.Left
        Dim rightMargin As Single = e.MarginBounds.Right

        Dim fontTitle As New Font("Arial", 16, FontStyle.Bold)
        Dim fontHeader As New Font("Arial", 12, FontStyle.Bold)
        Dim fontNormal As New Font("Arial", 10, FontStyle.Regular)
        Dim fontBold As New Font("Arial", 10, FontStyle.Bold)

        g.DrawString("NHÀ THUỐC PT", fontTitle, Brushes.Black, leftMargin, yPos)
        yPos += fontTitle.GetHeight(g) + 5
        g.DrawString("Địa chỉ: 505 Minh Khai,phường Vĩnh Tuy,quận Hai Bà Trưng,thành phố Hà Nội", fontNormal, Brushes.Black, leftMargin, yPos)
        yPos += fontNormal.GetHeight(g) + 5
        g.DrawString("Điện thoại: 0987.654.321", fontNormal, Brushes.Black, leftMargin, yPos)
        yPos += fontNormal.GetHeight(g) + 30

        Dim titleString As String = "HÓA ĐƠN NHẬP HÀNG"
        Dim titleSize As SizeF = g.MeasureString(titleString, fontTitle)
        g.DrawString(titleString, fontTitle, Brushes.Black, (e.PageBounds.Width / 2) - (titleSize.Width / 2), yPos)
        yPos += fontTitle.GetHeight(g) + 20

        If dtPrintHeaderNhapHang.Rows.Count > 0 Then
            Dim headerRow As DataRow = dtPrintHeaderNhapHang.Rows(0)
            g.DrawString($"Mã HĐ: {headerRow("MaNhapHang")}", fontHeader, Brushes.Black, leftMargin, yPos)
            yPos += fontHeader.GetHeight(g) + 5
            g.DrawString($"Ngày nhập: {CType(headerRow("NgayNhap"), DateTime).ToString("dd/MM/yyyy HH:mm")}", fontHeader, Brushes.Black, leftMargin, yPos)
            yPos += fontHeader.GetHeight(g) + 5
            Dim tenNhaCungCap As String = If(Not IsDBNull(headerRow("TenNhaCungCap")), headerRow("TenNhaCungCap").ToString(), "Chưa xác định")
            g.DrawString($"Nhà cung cấp: {tenNhaCungCap}", fontHeader, Brushes.Black, leftMargin, yPos)
            yPos += fontHeader.GetHeight(g) + 20
        End If

        Dim colTenThuocX As Single = leftMargin
        Dim colSoLuongX As Single = colTenThuocX + 250
        Dim colDonGiaX As Single = colSoLuongX + 100
        Dim colThanhTienX As Single = colDonGiaX + 100

        g.DrawString("Tên thuốc", fontBold, Brushes.Black, colTenThuocX, yPos)
        g.DrawString("SL", fontBold, Brushes.Black, colSoLuongX, yPos)
        g.DrawString("Đơn giá", fontBold, Brushes.Black, colDonGiaX, yPos)
        g.DrawString("Thành tiền", fontBold, Brushes.Black, colThanhTienX, yPos)
        yPos += fontBold.GetHeight(g) + 5
        g.DrawLine(Pens.Black, leftMargin, yPos, rightMargin, yPos)
        yPos += 5

        For Each row As DataRow In dtPrintDetailsNhapHang.Rows
            g.DrawString(row("TenThuoc").ToString(), fontNormal, Brushes.Black, colTenThuocX, yPos)
            g.DrawString(row("SoLuongNhap").ToString(), fontNormal, Brushes.Black, colSoLuongX, yPos)
            g.DrawString(CDec(row("DonGiaNhapTaiThoiDiem")).ToString("N0"), fontNormal, Brushes.Black, colDonGiaX, yPos)
            g.DrawString(CDec(row("ThanhTien")).ToString("N0"), fontNormal, Brushes.Black, colThanhTienX, yPos)
            yPos += fontNormal.GetHeight(g) + 5
        Next

        yPos += 10
        g.DrawLine(Pens.Black, leftMargin, yPos, rightMargin, yPos)
        yPos += 5

        If dtPrintHeaderNhapHang.Rows.Count > 0 Then
            Dim tongTien As Decimal = CDec(dtPrintHeaderNhapHang.Rows(0)("TongTien"))
            Dim tongTienString As String = $"TỔNG TIỀN: {tongTien:N0} VNĐ"
            Dim tongTienSize As SizeF = g.MeasureString(tongTienString, fontHeader)
            g.DrawString(tongTienString, fontHeader, Brushes.Black, rightMargin - tongTienSize.Width, yPos)
            yPos += fontHeader.GetHeight(g) + 30
        End If

        g.DrawString("Người lập phiếu", fontNormal, Brushes.Black, leftMargin, yPos)
        g.DrawString("Người nhận hàng", fontNormal, Brushes.Black, rightMargin - g.MeasureString("Người nhận hàng", fontNormal).Width, yPos)
        yPos += fontNormal.GetHeight(g) + 50
        g.DrawString("(Ký, ghi rõ họ tên)", fontNormal, Brushes.Black, leftMargin, yPos)
        g.DrawString("(Ký, ghi rõ họ tên)", fontNormal, Brushes.Black, rightMargin - g.MeasureString("(Ký, ghi rõ họ tên)", fontNormal).Width, yPos)

        e.HasMorePages = False
    End Sub

    ' Chức năng in hóa đơn nhập hàng.
    Private Sub btnInHoaDon_Click(sender As Object, e As EventArgs) Handles btnInHoaDon.Click
        ' Chỉ thực hiện in nếu có dữ liệu đã được lưu
        If currentMaNhapHangToPrint = 0 Then
            MessageBox.Show("Không có hóa đơn nhập hàng nào để in. Vui lòng hoàn tất một đơn nhập hàng trước.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If

        ' Tải dữ liệu hóa đơn nhập hàng
        If Not LoadImportInvoiceData(currentMaNhapHangToPrint) Then
            MessageBox.Show("Không thể tải dữ liệu hóa đơn nhập hàng để in. Vui lòng kiểm tra lại.", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return
        End If

        Dim pd As New PrintDocument()
        AddHandler pd.PrintPage, AddressOf Me.PrintDocumentNhapHang_PrintPage

        Dim pdi As New PrintPreviewDialog()
        pdi.Document = pd

        Try
            pdi.ShowDialog()
        Catch ex As Exception
            MessageBox.Show("Lỗi khi hiển thị bản xem trước hoặc khi in hóa đơn nhập hàng: " & ex.Message, "Lỗi In", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

        ' Reset lại form sau khi người dùng đóng cửa sổ xem trước
        Me.btnReset_Click(sender, e)
    End Sub

    Private Sub btnThoat_Click(sender As Object, e As EventArgs) Handles btnThoat.Click
        Me.Close()
        Dim mainForm As New frmMain(_userName) ' Truyền tên người dùng vào đây
        mainForm.Show()
    End Sub
End Class
