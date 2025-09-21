<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class frmTimThuocNhap
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()> _
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> _
    Private Sub InitializeComponent()
        Me.dgvTimKiemThuoc = New System.Windows.Forms.DataGridView()
        CType(Me.dgvTimKiemThuoc, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'dgvTimKiemThuoc
        '
        Me.dgvTimKiemThuoc.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize
        Me.dgvTimKiemThuoc.Location = New System.Drawing.Point(0, 0)
        Me.dgvTimKiemThuoc.Name = "dgvTimKiemThuoc"
        Me.dgvTimKiemThuoc.RowTemplate.Height = 27
        Me.dgvTimKiemThuoc.Size = New System.Drawing.Size(510, 254)
        Me.dgvTimKiemThuoc.TabIndex = 0
        '
        'frmTimThuocNhap
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(8.0!, 15.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(501, 253)
        Me.Controls.Add(Me.dgvTimKiemThuoc)
        Me.Name = "frmTimThuocNhap"
        Me.Text = "frmTimThuocNhap"
        CType(Me.dgvTimKiemThuoc, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub

    Friend WithEvents dgvTimKiemThuoc As DataGridView
End Class
