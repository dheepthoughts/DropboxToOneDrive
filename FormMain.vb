Imports System.Data
Imports System.Drawing
Imports System.IO
Imports System.Text.RegularExpressions
Imports System.Windows.Forms

Public Class MainForm
    Inherits Form

    Private ReadOnly btnPickDropbox As New Button()
    Private ReadOnly btnPickOneDrive As New Button()
    Private ReadOnly btnScan As New Button()
    Private ReadOnly btnExportDropboxTsv As New Button()

    Private ReadOnly txtDropbox As New TextBox()
    Private ReadOnly txtOneDrive As New TextBox()
    Private ReadOnly dgv As New DataGridView()
    Private ReadOnly lblStatus As New Label()
    Private ReadOnly fbd As New FolderBrowserDialog()

    Private ReadOnly table As New DataTable("Images")

    ' EXIF tag IDs
    Private Const EXIF_DateTime As Integer = &H132            ' 306
    Private Const EXIF_DateTimeOriginal As Integer = &H9003   ' 36867
    Private Const EXIF_DateTimeDigitized As Integer = &H9004  ' 36868
    Private Const EXIF_SubSecTimeOriginal As Integer = &H9291 ' 37521
    Private Const EXIF_SubSecTimeDigitized As Integer = &H9292 ' 37522
    ' EXIF 2.31+ Offset tags (strings like +09:00, -05:00)
    Private Const EXIF_OffsetTime As Integer = &H9010
    Private Const EXIF_OffsetTimeOriginal As Integer = &H9011
    Private Const EXIF_OffsetTimeDigitized As Integer = &H9012

    ' Image extensions to consider
    Private Shared ReadOnly ImageExtensions As String() =
        {".jpg", ".jpeg", ".tif", ".tiff", ".png"}

    ' Index from OneDrive normalized key -> list of file paths
    Private oneDriveIndex As Dictionary(Of String, List(Of String))

    ' Live counters
    Private oneDriveScanned As Integer = 0
    Private dropboxScanned As Integer = 0

    Public Sub New()
        Me.Text = "Camera Uploads EXIF Matcher"
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.Width = 1250
        Me.Height = 760

        btnPickDropbox.Text = "Pick Dropbox Camera Uploads"
        btnPickDropbox.Location = New Point(12, 12)
        btnPickDropbox.Size = New Size(220, 32)
        AddHandler btnPickDropbox.Click, Sub() PickFolder(txtDropbox)

        txtDropbox.Location = New Point(btnPickDropbox.Right + 8, 16)
        txtDropbox.Width = 900
        txtDropbox.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        ' Editable by request (not ReadOnly)

        btnPickOneDrive.Text = "Pick OneDrive Camera Uploads"
        btnPickOneDrive.Location = New Point(12, 52)
        btnPickOneDrive.Size = New Size(220, 32)
        AddHandler btnPickOneDrive.Click, Sub() PickFolder(txtOneDrive)

        txtOneDrive.Location = New Point(btnPickOneDrive.Right + 8, 56)
        txtOneDrive.Width = 900
        txtOneDrive.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        ' Editable by request (not ReadOnly)

        btnScan.Text = "Scan & Match"
        btnScan.Location = New Point(12, 92)
        btnScan.Size = New Size(220, 34)
        AddHandler btnScan.Click, AddressOf OnScanClicked

        btnExportDropboxTsv.Text = "Export Dropbox TSV"
        btnExportDropboxTsv.Location = New Point(btnScan.Right + 12, 92)
        btnExportDropboxTsv.Size = New Size(180, 34)
        AddHandler btnExportDropboxTsv.Click, AddressOf OnExportDropboxTsvClicked

        dgv.Location = New Point(12, btnScan.Bottom + 10)
        dgv.Size = New Size(Me.ClientSize.Width - 24, Me.ClientSize.Height - dgv.Top - 50)
        dgv.Anchor = AnchorStyles.Top Or AnchorStyles.Bottom Or AnchorStyles.Left Or AnchorStyles.Right
        dgv.ReadOnly = True
        dgv.AllowUserToAddRows = False
        dgv.AllowUserToDeleteRows = False
        dgv.RowHeadersVisible = False
        dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.DisplayedCells
        dgv.AutoGenerateColumns = True

        lblStatus.Location = New Point(12, Me.ClientSize.Height - 30)
        lblStatus.Size = New Size(Me.ClientSize.Width - 24, 20)
        lblStatus.Anchor = AnchorStyles.Left Or AnchorStyles.Right Or AnchorStyles.Bottom
        lblStatus.Text = "Ready."

        Me.Controls.Add(btnPickDropbox)
        Me.Controls.Add(txtDropbox)
        Me.Controls.Add(btnPickOneDrive)
        Me.Controls.Add(txtOneDrive)
        Me.Controls.Add(btnScan)
        Me.Controls.Add(btnExportDropboxTsv)
        Me.Controls.Add(dgv)
        Me.Controls.Add(lblStatus)

        AddHandler Me.Resize, Sub()
                                  txtDropbox.Width = Me.ClientSize.Width - txtDropbox.Left - 12
                                  txtOneDrive.Width = Me.ClientSize.Width - txtOneDrive.Left - 12
                                  dgv.Size = New Size(Me.ClientSize.Width - 24, Me.ClientSize.Height - dgv.Top - 50)
                                  lblStatus.Top = Me.ClientSize.Height - 30
                                  lblStatus.Width = Me.ClientSize.Width - 24
                              End Sub

        ' DataTable schema
        table.Columns.Add("Filename", GetType(String))
        table.Columns.Add("Size", GetType(Long))
        table.Columns.Add("DateCreated", GetType(DateTime))
        table.Columns.Add("DateTimeShot", GetType(DateTime)) : table.Columns("DateTimeShot").AllowDBNull = True
        table.Columns.Add("OffsetTime", GetType(String)) ' NEW
        table.Columns.Add("ProposedName", GetType(String))
        table.Columns.Add("AlsoInOneDrive", GetType(Boolean))
        table.Columns.Add("OneDriveMatchPath", GetType(String))

        dgv.DataSource = table

        ' Formatting
        If dgv.Columns("Size") IsNot Nothing Then dgv.Columns("Size").DefaultCellStyle.Format = "N0"
        If dgv.Columns("DateCreated") IsNot Nothing Then dgv.Columns("DateCreated").DefaultCellStyle.Format = "yyyy-MM-dd HH:mm:ss"
        If dgv.Columns("DateTimeShot") IsNot Nothing Then dgv.Columns("DateTimeShot").DefaultCellStyle.Format = "yyyy-MM-dd HH:mm:ss.fff"
        If dgv.Columns("AlsoInOneDrive") IsNot Nothing Then dgv.Columns("AlsoInOneDrive").DefaultCellStyle.NullValue = False
    End Sub

    Private Sub PickFolder(target As TextBox)
        If fbd.ShowDialog(Me) = DialogResult.OK Then
            target.Text = fbd.SelectedPath
        End If
    End Sub

    ' =================== Scan / Match ===================

    Private Async Sub OnScanClicked(sender As Object, e As EventArgs)
        Dim dropboxRoot As String = txtDropbox.Text.Trim()
        Dim oneDriveRoot As String = txtOneDrive.Text.Trim()

        If String.IsNullOrWhiteSpace(dropboxRoot) Then
            MessageBox.Show(Me, "Please select your Dropbox Camera Uploads folder first.", "Missing Folder", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If
        If Not Directory.Exists(dropboxRoot) Then
            MessageBox.Show(Me, "Dropbox folder does not exist.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return
        End If
        If Not String.IsNullOrWhiteSpace(oneDriveRoot) AndAlso Not Directory.Exists(oneDriveRoot) Then
            MessageBox.Show(Me, "OneDrive folder does not exist.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return
        End If

        btnScan.Enabled = False
        btnPickDropbox.Enabled = False
        btnPickOneDrive.Enabled = False
        btnExportDropboxTsv.Enabled = False

        table.Rows.Clear()
        dgv.Refresh()

        oneDriveScanned = 0
        dropboxScanned = 0
        UpdateStatus("Building OneDrive index...")

        Try
            oneDriveIndex = New Dictionary(Of String, List(Of String))(StringComparer.OrdinalIgnoreCase)

            If Not String.IsNullOrWhiteSpace(oneDriveRoot) Then
                Await System.Threading.Tasks.Task.Run(Sub() IndexOneDrive(oneDriveRoot))
            End If

            UpdateStatus("Scanning Dropbox and matching...")
            Await System.Threading.Tasks.Task.Run(Sub() ScanDropboxAndMatch(dropboxRoot))

            UpdateStatus($"Done. OneDrive scanned: {oneDriveScanned} | Dropbox scanned: {dropboxScanned} | Listed: {table.Rows.Count}")
        Catch ex As Exception
            UpdateStatus("Error.")
            MessageBox.Show(Me, ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            btnScan.Enabled = True
            btnPickDropbox.Enabled = True
            btnPickOneDrive.Enabled = True
            btnExportDropboxTsv.Enabled = True
        End Try
    End Sub

    Private Sub UpdateStatus(prefix As String)
        Me.BeginInvoke(Sub()
                           lblStatus.Text = $"{prefix}   (OneDrive scanned: {oneDriveScanned} | Dropbox scanned: {dropboxScanned})"
                       End Sub)
    End Sub

    ' =================== Export Dropbox TSV ===================

    Private Async Sub OnExportDropboxTsvClicked(sender As Object, e As EventArgs)
        Dim dropboxRoot As String = txtDropbox.Text.Trim()
        If String.IsNullOrWhiteSpace(dropboxRoot) OrElse Not Directory.Exists(dropboxRoot) Then
            MessageBox.Show(Me, "Please select a valid Dropbox folder first.", "Missing Folder", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If

        Dim sfd As New SaveFileDialog() With {
            .Title = "Save Dropbox EXIF TSV",
            .Filter = "TSV files (*.tsv)|*.tsv|Text files (*.txt)|*.txt|All files (*.*)|*.*",
            .FileName = "dropbox_exif.tsv"
        }
        If sfd.ShowDialog(Me) <> DialogResult.OK Then Return

        btnExportDropboxTsv.Enabled = False
        btnPickDropbox.Enabled = False
        btnPickOneDrive.Enabled = False
        btnScan.Enabled = False

        UpdateStatus("Exporting Dropbox TSV...")

        Try
            Await System.Threading.Tasks.Task.Run(Sub() ExportDropboxTsv(dropboxRoot, sfd.FileName))
            UpdateStatus("Export complete.")
            MessageBox.Show(Me, "Export complete.", "Done", MessageBoxButtons.OK, MessageBoxIcon.Information)
        Catch ex As Exception
            UpdateStatus("Export failed.")
            MessageBox.Show(Me, ex.Message, "Export failed", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            btnExportDropboxTsv.Enabled = True
            btnPickDropbox.Enabled = True
            btnPickOneDrive.Enabled = True
            btnScan.Enabled = True
        End Try
    End Sub

    Private Sub ExportDropboxTsv(root As String, outPath As String)
        Dim files As IEnumerable(Of String)
        Try
            files = Directory.EnumerateFiles(root, "*.*", SearchOption.TopDirectoryOnly)
        Catch
            files = Array.Empty(Of String)()
        End Try

        Dim count As Integer = 0

        Using sw As New StreamWriter(outPath, append:=False, System.Text.Encoding.UTF8)
            ' header (added exif_offset)
            sw.WriteLine("filename" & vbTab & "size" & vbTab & "exif_timestamp" & vbTab & "exif_offset")

            For Each filePath In files
                Try
                    Dim ext As String = System.IO.Path.GetExtension(filePath).ToLowerInvariant()
                    If Not ImageExtensions.Contains(ext) Then Continue For

                    Dim fi As New FileInfo(filePath)
                    Dim info As ExifInfo = GetExifShotInfo(filePath)

                    Dim timeField As String = ""
                    Dim offsetField As String = ""
                    If info.HasValue Then
                        timeField = info.Shot.ToString("yyyy-MM-dd HH:mm:ss.fff")
                        offsetField = If(info.OffsetTime, "")
                    End If

                    sw.WriteLine(fi.Name & vbTab & fi.Length.ToString() & vbTab & timeField & vbTab & offsetField)

                    count += 1
                    If (count Mod 200) = 0 Then UpdateStatus($"Exporting Dropbox TSV... wrote {count} rows")
                Catch
                    ' skip file on error
                End Try
            Next
        End Using
    End Sub

    ' =================== Core logic ===================

    Private Structure ExifInfo
        Public HasValue As Boolean
        Public Shot As DateTime
        Public Subsec3 As String         ' 3-digit fractional seconds string
        Public OffsetTime As String      ' e.g., "+09:00", "-05:00" (may be Nothing/empty)
    End Structure

    Private Sub IndexOneDrive(root As String)
        Dim files As IEnumerable(Of String)
        Try
            files = Directory.EnumerateFiles(root, "*.*", SearchOption.AllDirectories)
        Catch
            files = Array.Empty(Of String)()
        End Try

        Dim tick As Integer = 0

        For Each filePath In files
            Try
                Dim ext As String = System.IO.Path.GetExtension(filePath).ToLowerInvariant()
                If Not ImageExtensions.Contains(ext) Then Continue For

                oneDriveScanned += 1
                tick += 1
                If (tick Mod 200) = 0 Then UpdateStatus("Building OneDrive index...")

                Dim info As ExifInfo = GetExifShotInfo(filePath)
                If Not info.HasValue Then Continue For

                Dim key As String = MakeNormalizedKey(info.Shot, info.Subsec3, ext)
                If key Is Nothing Then Continue For

                If Not oneDriveIndex.ContainsKey(key) Then
                    oneDriveIndex(key) = New List(Of String)()
                End If
                oneDriveIndex(key).Add(filePath)
            Catch
                ' ignore per-file errors
            End Try
        Next
    End Sub

    Private Sub ScanDropboxAndMatch(root As String)
        Dim files As IEnumerable(Of String)
        Try
            files = Directory.EnumerateFiles(root, "*.*", SearchOption.TopDirectoryOnly)
        Catch
            files = Array.Empty(Of String)()
        End Try

        Dim tick As Integer = 0

        For Each filePath In files
            Dim fi As FileInfo = Nothing
            Try
                Dim ext As String = System.IO.Path.GetExtension(filePath).ToLowerInvariant()
                If Not ImageExtensions.Contains(ext) Then Continue For

                dropboxScanned += 1
                tick += 1
                If (tick Mod 200) = 0 Then UpdateStatus("Scanning Dropbox and matching...")

                fi = New FileInfo(filePath)
                Dim info As ExifInfo = GetExifShotInfo(filePath)

                Dim proposed As String = ""
                Dim key As String = Nothing
                Dim shotOk As Boolean = info.HasValue

                If shotOk Then
                    proposed = BuildProposedDropboxName(info.Shot, info.Subsec3, ext)
                    key = MakeNormalizedKey(info.Shot, info.Subsec3, ext)
                Else
                    ' derive from Dropbox filename if no EXIF
                    Dim parsedDt As DateTime
                    If TryParseFromDropboxName(System.IO.Path.GetFileNameWithoutExtension(fi.Name), parsedDt) Then
                        Dim fff As String = "000"
                        proposed = BuildProposedDropboxName(parsedDt, fff, ext)
                        key = MakeNormalizedKey(parsedDt, fff, ext)
                    Else
                        proposed = "" ' cannot derive
                    End If
                End If

                Dim alsoIn As Boolean = False
                Dim matchPath As String = ""

                If key IsNot Nothing AndAlso oneDriveIndex IsNot Nothing AndAlso oneDriveIndex.ContainsKey(key) Then
                    alsoIn = True
                    matchPath = String.Join(" | ", oneDriveIndex(key).ToArray())
                End If

                Dim created As Date = fi.CreationTime

                Me.Invoke(Sub()
                              Dim row = table.NewRow()
                              row("Filename") = fi.Name
                              row("Size") = fi.Length
                              row("DateCreated") = created
                              If shotOk Then
                                  row("DateTimeShot") = info.Shot
                                  row("OffsetTime") = If(info.OffsetTime, "")
                              Else
                                  row("DateTimeShot") = DBNull.Value
                                  row("OffsetTime") = ""
                              End If
                              row("ProposedName") = proposed
                              row("AlsoInOneDrive") = alsoIn
                              row("OneDriveMatchPath") = matchPath
                              table.Rows.Add(row)
                          End Sub)

            Catch
                ' skip problematic file
            End Try
        Next
    End Sub

    ' Key format: yyyymmdd_hhmmssfff|ext (lowercase ext incl dot)
    Private Function MakeNormalizedKey(dt As DateTime, subsec3 As String, ext As String) As String
        Try
            Dim basePart As String = String.Format("{0:D4}{1:D2}{2:D2}_{3:D2}{4:D2}{5:D2}{6}",
                                                   dt.Year, dt.Month, dt.Day,
                                                   dt.Hour, dt.Minute, dt.Second, subsec3)
            Return basePart & "|" & ext.ToLowerInvariant()
        Catch
            Return Nothing
        End Try
    End Function

    ' Dropbox-style proposed name: .\yyyy\yyyymmdd_hhmmssfff_iOS.[ext]
    Private Function BuildProposedDropboxName(dt As DateTime, subsec3 As String, ext As String) As String
        Dim folderYear As String = dt.Year.ToString("D4")
        Dim basePart As String = String.Format("{0:D4}{1:D2}{2:D2}_{3:D2}{4:D2}{5:D2}{6}",
                                               dt.Year, dt.Month, dt.Day,
                                               dt.Hour, dt.Minute, dt.Second, subsec3)
        Return ".\" & folderYear & "\" & basePart & "_iOS" & ext.ToLowerInvariant()
    End Function

    ' =================== EXIF parsing ===================

    Private Function GetExifShotInfo(imagePath As String) As ExifInfo
        Dim result As New ExifInfo With {.HasValue = False, .Shot = Date.MinValue, .Subsec3 = "000", .OffsetTime = Nothing}
        Try
            Using fs As New FileStream(imagePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
                Using img As Image = Image.FromStream(fs, useEmbeddedColorManagement:=False, validateImageData:=False)
                    Dim props As Drawing.Imaging.PropertyItem() = SafePropertyItems(img)

                    Dim dtOriginalStr As String = GetAsciiProperty(props, EXIF_DateTimeOriginal)
                    Dim subSecOriginal As String = GetAsciiProperty(props, EXIF_SubSecTimeOriginal)

                    Dim parsed As Boolean = False
                    Dim shot As DateTime = Date.MinValue
                    Dim s3 As String = "000"

                    If TryParseExifDateTimeWithSubSec(dtOriginalStr, subSecOriginal, shot, s3) Then
                        parsed = True
                    Else
                        Dim dtDigitizedStr As String = GetAsciiProperty(props, EXIF_DateTimeDigitized)
                        Dim subSecDigitized As String = GetAsciiProperty(props, EXIF_SubSecTimeDigitized)
                        If TryParseExifDateTimeWithSubSec(dtDigitizedStr, subSecDigitized, shot, s3) Then
                            parsed = True
                        Else
                            Dim dtExifStr As String = GetAsciiProperty(props, EXIF_DateTime)
                            If TryParseExifDateTimeWithSubSec(dtExifStr, Nothing, shot, s3) Then
                                parsed = True
                            End If
                        End If
                    End If

                    ' Pick the best available offset tag (string like "+01:00")
                    Dim off As String = Coalesce(
                        GetAsciiProperty(props, EXIF_OffsetTimeOriginal),
                        GetAsciiProperty(props, EXIF_OffsetTimeDigitized),
                        GetAsciiProperty(props, EXIF_OffsetTime)
                    )

                    If parsed Then
                        result.HasValue = True
                        result.Shot = shot
                        result.Subsec3 = s3
                        result.OffsetTime = off
                    Else
                        ' If not parsed, still record offset if it exists (rare but harmless)
                        result.OffsetTime = off
                    End If
                End Using
            End Using
        Catch
            ' ignore
        End Try
        Return result
    End Function

    Private Function SafePropertyItems(img As Image) As Drawing.Imaging.PropertyItem()
        Try
            Return img.PropertyItems
        Catch
            Return Array.Empty(Of Drawing.Imaging.PropertyItem)()
        End Try
    End Function

    Private Function GetAsciiProperty(props As Drawing.Imaging.PropertyItem(), id As Integer) As String
        Dim found As Drawing.Imaging.PropertyItem = Nothing
        For Each p In props
            If p.Id = id Then
                found = p
                Exit For
            End If
        Next
        If found Is Nothing OrElse found.Value Is Nothing OrElse found.Len <= 0 Then Return Nothing
        Dim s As String = System.Text.Encoding.ASCII.GetString(found.Value)
        s = s.Trim(ChrW(0)).Trim()
        If s.Length = 0 Then Return Nothing
        Return s
    End Function

    ' Parses EXIF "YYYY:MM:DD HH:MM:SS" and optional SubSec to DateTime + 3-digit subsec
    Private Function TryParseExifDateTimeWithSubSec(dateStr As String, subsec As String, ByRef outDt As DateTime, ByRef subsec3 As String) As Boolean
        outDt = Date.MinValue
        subsec3 = "000"
        If String.IsNullOrWhiteSpace(dateStr) Then Return False
        If dateStr.Length < 19 Then Return False

        Try
            Dim yyyy As String = Mid(dateStr, 1, 4)
            Dim mm As String = Mid(dateStr, 6, 2)
            Dim dd As String = Mid(dateStr, 9, 2)
            Dim hh As String = Mid(dateStr, 12, 2)
            Dim mi As String = Mid(dateStr, 15, 2)
            Dim ss As String = Mid(dateStr, 18, 2)

            Dim baseStr As String = yyyy & "-" & mm & "-" & dd & " " & hh & ":" & mi & ":" & ss
            Dim dt As DateTime
            If Not DateTime.TryParse(baseStr, dt) Then Return False

            Dim raw As String = ""
            If Not String.IsNullOrWhiteSpace(subsec) Then
                For Each ch As Char In subsec
                    If Char.IsDigit(ch) Then raw &= ch
                Next
            End If

            If raw.Length = 0 Then
                subsec3 = "000"
            ElseIf raw.Length >= 3 Then
                subsec3 = raw.Substring(0, 3)
            Else
                subsec3 = raw.PadRight(3, "0"c)
            End If

            Dim ms As Integer = 0
            Integer.TryParse(subsec3, ms)
            outDt = New DateTime(dt.Year, dt.Month, dt.Day, dt.Hour, dt.Minute, dt.Second, ms, DateTimeKind.Local)
            Return True
        Catch
            Return False
        End Try
    End Function

    Private Function Coalesce(ParamArray s() As String) As String
        For Each x In s
            If Not String.IsNullOrWhiteSpace(x) Then Return x
        Next
        Return Nothing
    End Function

    ' =================== Filename-derived timestamp (Dropbox no-EXIF) ===================

    ' Supports: "yyyy-MM-dd HH.mm.ss"  (e.g., 2009-10-02 21.11.32)
    '        or "yyyyMMdd_HHmmss"      (e.g., 20091002_211132)
    Private Function TryParseFromDropboxName(nameWithoutExt As String, ByRef dt As DateTime) As Boolean
        dt = Date.MinValue

        ' Pattern 1: 2009-10-02 21.11.32 (space OR underscore)
        Dim m1 As Match = Regex.Match(nameWithoutExt, "^(?<y>\d{4})-(?<m>\d{2})-(?<d>\d{2})[ _](?<hh>\d{2})\.(?<mm>\d{2})\.(?<ss>\d{2})$")
        If m1.Success Then
            Try
                dt = New DateTime(
                    CInt(m1.Groups("y").Value),
                    CInt(m1.Groups("m").Value),
                    CInt(m1.Groups("d").Value),
                    CInt(m1.Groups("hh").Value),
                    CInt(m1.Groups("mm").Value),
                    CInt(m1.Groups("ss").Value),
                    DateTimeKind.Local)
                Return True
            Catch
                Return False
            End Try
        End If

        ' Pattern 2: 20091002_211132
        Dim m2 As Match = Regex.Match(nameWithoutExt, "^(?<y>\d{4})(?<m>\d{2})(?<d>\d{2})_(?<hh>\d{2})(?<mm>\d{2})(?<ss>\d{2})$")
        If m2.Success Then
            Try
                dt = New DateTime(
                    CInt(m2.Groups("y").Value),
                    CInt(m2.Groups("m").Value),
                    CInt(m2.Groups("d").Value),
                    CInt(m2.Groups("hh").Value),
                    CInt(m2.Groups("mm").Value),
                    CInt(m2.Groups("ss").Value),
                    DateTimeKind.Local)
                Return True
            Catch
                Return False
            End Try
        End If

        Return False
    End Function

    <STAThread>
    Public Shared Sub Main()
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)
        Application.Run(New MainForm())
    End Sub
End Class
