Imports System.Data
Imports System.IO
Imports System.Drawing
Imports System.Windows.Forms

Public Class Form1
    ' Komponen UI
    Private WithEvents dgvData As New DataGridView()
    Private txtKode As New TextBox()
    Private txtNama As New TextBox()
    Private txtKategori As New ComboBox()
    Private txtStok As New TextBox()
    Private txtHarga As New TextBox()
    Private WithEvents txtCari As New TextBox()

    Private WithEvents btnSimpan As New Button()
    Private WithEvents btnUpdate As New Button()
    Private WithEvents btnHapus As New Button()
    Private WithEvents btnBatal As New Button()

    ' Penyimpanan Data Lokal (Pengganti Database)
    Private dtBarang As New DataTable("TabelBarang")
    Private fileDatabase As String = Path.Combine(Application.StartupPath, "database_lokal.xml")

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        SetupUI()
        InisialisasiDatabaseLokal()
    End Sub

    ' 1. Membangun Tampilan Aplikasi Secara Programatik
    Private Sub SetupUI()
        Me.Text = "Sistem Inventaris Barang (Local Storage Engine)"
        Me.Size = New Size(850, 520)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = Color.FromArgb(245, 247, 250)
        Me.Font = New Font("Segoe UI", 9.5F)

        ' Panel Input Kiri
        Dim pnlInput As New Panel With {
            .Location = New Point(15, 15),
            .Size = New Size(280, 450),
            .BackColor = Color.White,
            .BorderStyle = BorderStyle.FixedSingle
        }
        Me.Controls.Add(pnlInput)

        Dim lblJudul As New Label With {
            .Text = "FORM DATA BARANG",
            .Font = New Font("Segoe UI", 11.0F, FontStyle.Bold),
            .ForeColor = Color.FromArgb(30, 58, 138),
            .Location = New Point(15, 15),
            .AutoSize = True
        }
        pnlInput.Controls.Add(lblJudul)

        ' Helper untuk membuat Label & Input
        TambahField(pnlInput, "Kode Barang:", txtKode, 55)
        TambahField(pnlInput, "Nama Barang:", txtNama, 110)

        Dim lblKat As New Label With {.Text = "Kategori:", .Location = New Point(15, 165), .AutoSize = True}
        txtKategori.Location = New Point(15, 185)
        txtKategori.Size = New Size(245, 25)
        txtKategori.DropDownStyle = ComboBoxStyle.DropDownList
        txtKategori.Items.AddRange(New String() {"Elektronik", "Aksesoris", "Komponen", "Perangkat Keras", "Lainnya"})
        txtKategori.SelectedIndex = 0
        pnlInput.Controls.Add(lblKat)
        pnlInput.Controls.Add(txtKategori)

        TambahField(pnlInput, "Stok:", txtStok, 220)
        TambahField(pnlInput, "Harga Satuan (Rp):", txtHarga, 275)

        ' Tombol CRUD
        btnSimpan.Text = "Simpan"
        btnSimpan.Location = New Point(15, 340)
        btnSimpan.Size = New Size(118, 35)
        btnSimpan.BackColor = Color.FromArgb(22, 163, 74)
        btnSimpan.ForeColor = Color.White
        btnSimpan.FlatStyle = FlatStyle.Flat
        pnlInput.Controls.Add(btnSimpan)

        btnUpdate.Text = "Update"
        btnUpdate.Location = New Point(142, 340)
        btnUpdate.Size = New Size(118, 35)
        btnUpdate.BackColor = Color.FromArgb(37, 99, 235)
        btnUpdate.ForeColor = Color.White
        btnUpdate.FlatStyle = FlatStyle.Flat
        btnUpdate.Enabled = False
        pnlInput.Controls.Add(btnUpdate)

        btnHapus.Text = "Hapus"
        btnHapus.Location = New Point(15, 385)
        btnHapus.Size = New Size(118, 35)
        btnHapus.BackColor = Color.FromArgb(220, 38, 38)
        btnHapus.ForeColor = Color.White
        btnHapus.FlatStyle = FlatStyle.Flat
        btnHapus.Enabled = False
        pnlInput.Controls.Add(btnHapus)

        btnBatal.Text = "Bersihkan"
        btnBatal.Location = New Point(142, 385)
        btnBatal.Size = New Size(118, 35)
        btnBatal.BackColor = Color.FromArgb(100, 116, 139)
        btnBatal.ForeColor = Color.White
        btnBatal.FlatStyle = FlatStyle.Flat
        pnlInput.Controls.Add(btnBatal)

        ' Bagian Kanan (Pencarian & Tabel DataGridView)
        Dim lblCari As New Label With {
            .Text = "Cari Nama / Kode:",
            .Location = New Point(310, 20),
            .AutoSize = True,
            .Font = New Font("Segoe UI", 9.5F, FontStyle.Bold)
        }
        Me.Controls.Add(lblCari)

        txtCari.Location = New Point(440, 17)
        txtCari.Size = New Size(375, 25)
        Me.Controls.Add(txtCari)

        dgvData.Location = New Point(310, 55)
        dgvData.Size = New Size(505, 410)
        dgvData.BackgroundColor = Color.White
        dgvData.BorderStyle = BorderStyle.FixedSingle
        dgvData.AllowUserToAddRows = False
        dgvData.ReadOnly = True
        dgvData.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgvData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        dgvData.RowHeadersVisible = False
        Me.Controls.Add(dgvData)
    End Sub

    Private Sub TambahField(parent As Panel, labelText As String, txtBox As TextBox, topPos As Integer)
        Dim lbl As New Label With {.Text = labelText, .Location = New Point(15, topPos), .AutoSize = True}
        txtBox.Location = New Point(15, topPos + 20)
        txtBox.Size = New Size(245, 25)
        parent.Controls.Add(lbl)
        parent.Controls.Add(txtBox)
    End Sub

    ' 2. Inisialisasi Struktur Tabel & Memuat Data dari File XML
    Private Sub InisialisasiDatabaseLokal()
        dtBarang.Columns.Add("Kode", GetType(String))
        dtBarang.Columns.Add("NamaBarang", GetType(String))
        dtBarang.Columns.Add("Kategori", GetType(String))
        dtBarang.Columns.Add("Stok", GetType(Integer))
        dtBarang.Columns.Add("Harga", GetType(Decimal))

        ' Jadikan Kode sebagai Primary Key seperti di MySQL
        dtBarang.PrimaryKey = New DataColumn() {dtBarang.Columns("Kode")}

        If File.Exists(fileDatabase) Then
            dtBarang.ReadXml(fileDatabase)
        Else
            ' Isi data awal (Dummy Data) agar langsung terlihat seperti database aktif
            dtBarang.Rows.Add("BRG-001", "Monitor Gaming 24 Inch", "Elektronik", 12, 2150000)
            dtBarang.Rows.Add("BRG-002", "Mechanical Keyboard RGB", "Aksesoris", 25, 650000)
            dtBarang.Rows.Add("BRG-003", "SSD NVMe 1TB Gen4", "Komponen", 18, 1350000)
            SimpanKeFile()
        End If

        dgvData.DataSource = dtBarang
        FormatTabel()
    End Sub

    Private Sub FormatTabel()
        If dgvData.Columns.Count > 0 Then
            dgvData.Columns("NamaBarang").HeaderText = "Nama Barang"
            dgvData.Columns("Harga").DefaultCellStyle.Format = "N0"
            dgvData.Columns("Harga").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
            dgvData.Columns("Stok").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
        End If
    End Sub

    ' Menyimpan perubahan memori langsung ke file fisik XML
    Private Sub SimpanKeFile()
        dtBarang.WriteXml(fileDatabase, XmlWriteMode.WriteSchema)
    End Sub

    ' 3. Operasi CRUD (Create, Read, Update, Delete)
    Private Sub btnSimpan_Click(sender As Object, e As EventArgs) Handles btnSimpan.Click
        If String.IsNullOrWhiteSpace(txtKode.Text) OrElse String.IsNullOrWhiteSpace(txtNama.Text) Then
            MessageBox.Show("Kode dan Nama Barang wajib diisi!", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim stok As Integer
        Dim harga As Decimal
        If Not Integer.TryParse(txtStok.Text, stok) OrElse Not Decimal.TryParse(txtHarga.Text, harga) Then
            MessageBox.Show("Stok dan Harga harus berupa angka yang valid!", "Error Input", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return
        End If

        ' Cek Duplikasi Primary Key
        If dtBarang.Rows.Find(txtKode.Text.Trim()) IsNot Nothing Then
            MessageBox.Show("Kode Barang sudah terdaftar! Gunakan kode lain.", "Duplikat Primary Key", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        dtBarang.Rows.Add(txtKode.Text.Trim(), txtNama.Text.Trim(), txtKategori.Text, stok, harga)
        SimpanKeFile()
        BersihkanForm()
        MessageBox.Show("Data berhasil disimpan ke penyimpanan lokal.", "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
    End Sub

    Private Sub btnUpdate_Click(sender As Object, e As EventArgs) Handles btnUpdate.Click
        Dim row As DataRow = dtBarang.Rows.Find(txtKode.Text.Trim())
        If row IsNot Nothing Then
            Dim stok As Integer
            Dim harga As Decimal
            If Not Integer.TryParse(txtStok.Text, stok) OrElse Not Decimal.TryParse(txtHarga.Text, harga) Then
                MessageBox.Show("Stok dan Harga harus berupa angka!", "Error Input", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End If

            row("NamaBarang") = txtNama.Text.Trim()
            row("Kategori") = txtKategori.Text
            row("Stok") = stok
            row("Harga") = harga

            SimpanKeFile()
            BersihkanForm()
            MessageBox.Show("Data berhasil diperbarui.", "Update Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
        End If
    End Sub

    Private Sub btnHapus_Click(sender As Object, e As EventArgs) Handles btnHapus.Click
        Dim row As DataRow = dtBarang.Rows.Find(txtKode.Text.Trim())
        If row IsNot Nothing Then
            Dim konfirmasi = MessageBox.Show("Yakin ingin menghapus barang '" & row("NamaBarang").ToString() & "'?", "Konfirmasi Hapus", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
            If konfirmasi = DialogResult.Yes Then
                dtBarang.Rows.Remove(row)
                SimpanKeFile()
                BersihkanForm()
            End If
        End If
    End Sub

    Private Sub btnBatal_Click(sender As Object, e As EventArgs) Handles btnBatal.Click
        BersihkanForm()
    End Sub

    ' 4. Pencarian Real-Time (Layaknya Query SQL LIKE '%...%')
    Private Sub txtCari_TextChanged(sender As Object, e As EventArgs) Handles txtCari.TextChanged
        Dim keyword As String = txtCari.Text.Replace("'", "''")
        dtBarang.DefaultView.RowFilter = String.Format("Kode LIKE '%{0}%' OR NamaBarang LIKE '%{0}%' OR Kategori LIKE '%{0}%'", keyword)
    End Sub

    ' 5. Klik Baris Tabel untuk Edit/Hapus
    Private Sub dgvData_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvData.CellClick
        If e.RowIndex >= 0 Then
            Dim row As DataGridViewRow = dgvData.Rows(e.RowIndex)
            txtKode.Text = row.Cells("Kode").Value.ToString()
            txtNama.Text = row.Cells("NamaBarang").Value.ToString()
            txtKategori.Text = row.Cells("Kategori").Value.ToString()
            txtStok.Text = row.Cells("Stok").Value.ToString()
            txtHarga.Text = Convert.ToDecimal(row.Cells("Harga").Value).ToString("0")

            txtKode.Enabled = False ' Primary key dikunci saat mode edit
            btnSimpan.Enabled = False
            btnUpdate.Enabled = True
            btnHapus.Enabled = True
        End If
    End Sub

    Private Sub BersihkanForm()
        txtKode.Clear()
        txtNama.Clear()
        txtKategori.SelectedIndex = 0
        txtStok.Clear()
        txtHarga.Clear()

        txtKode.Enabled = True
        btnSimpan.Enabled = True
        btnUpdate.Enabled = False
        btnHapus.Enabled = False
        dgvData.ClearSelection()
    End Sub
End Class