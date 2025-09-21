<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Class frmTimThuoc
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()>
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
    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Me.dgvTimKiemThuoc = New System.Windows.Forms.DataGridView()
        CType(Me.dgvTimKiemThuoc, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'dgvTimKiemThuoc
        '
        Me.dgvTimKiemThuoc.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize
        Me.dgvTimKiemThuoc.Location = New System.Drawing.Point(-1, 12)
        Me.dgvTimKiemThuoc.Name = "dgvTimKiemThuoc"
        Me.dgvTimKiemThuoc.RowTemplate.Height = 27
        Me.dgvTimKiemThuoc.Size = New System.Drawing.Size(656, 210)
        Me.dgvTimKiemThuoc.TabIndex = 0
        '
        'frmTimThuoc
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(8.0!, 15.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(653, 234)
        Me.Controls.Add(Me.dgvTimKiemThuoc)
        Me.Name = "frmTimThuoc"
        Me.Text = "frmTimThuoc"
        CType(Me.dgvTimKiemThuoc, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub

    Friend WithEvents dgvTimKiemThuoc As DataGridView
End Class
