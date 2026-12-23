Option Strict On
Option Explicit On

Imports System
Imports System.Drawing
Imports System.IO
Imports System.Text
Imports System.Windows.Forms
Imports HagakiAtenaMissTenkenKoubou.Core

Namespace UI

    ''' <summary>
    ''' はがき宛名ミス点検工房 (無料版) のメイン画面。
    ''' 住所録CSVを1ファイル指定し、敬称・連名・喪中・重複・郵便番号を点検して日本語で表示する。印刷機能はない。
    ''' </summary>
    Public Class MainForm
        Inherits Form

        Private ReadOnly txtFile As New TextBox()
        Private ReadOnly btnBrowse As New Button()
        Private ReadOnly btnInspect As New Button()
        Private ReadOnly btnExportText As New Button()
        Private ReadOnly btnExportCsv As New Button()
        Private ReadOnly grid As New DataGridView()
        Private ReadOnly txtReport As New TextBox()
        Private ReadOnly lblSummary As New Label()
        Private _lastResult As InspectionResult = Nothing
        Private _lastSource As String = ""

        Public Sub New()
            Text = "はがき宛名ミス点検工房 (無料版)"
            StartPosition = FormStartPosition.CenterScreen
            Size = New Size(920, 660)
            MinimumSize = New Size(760, 520)
            Font = New Font("Yu Gothic UI", 9.0F)

            Dim lblFile As New Label With {.Text = "点検する住所録CSV (氏名, 連名, 会社名, 敬称, 郵便番号, 住所, 喪中フラグ, 送付対象など):", .Location = New Point(12, 14), .AutoSize = True}
            txtFile.Location = New Point(12, 38)
            txtFile.Size = New Size(620, 26)
            txtFile.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right

            btnBrowse.Text = "参照..."
            btnBrowse.Location = New Point(640, 37)
            btnBrowse.Size = New Size(90, 28)
            btnBrowse.Anchor = AnchorStyles.Top Or AnchorStyles.Right
            AddHandler btnBrowse.Click, AddressOf OnBrowse

            btnInspect.Text = "点検する"
            btnInspect.Location = New Point(738, 37)
            btnInspect.Size = New Size(110, 28)
            btnInspect.Anchor = AnchorStyles.Top Or AnchorStyles.Right
            AddHandler btnInspect.Click, AddressOf OnInspect

            lblSummary.Location = New Point(12, 74)
            lblSummary.Size = New Size(896, 40)
            lblSummary.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
            lblSummary.Text = "CSVを選んで「点検する」を押してください。無料版は50件まで、敬称・連名・重複・郵便番号の基本点検と、喪中フラグ列がある場合の基本チェックを行います。印刷はしません。"

            grid.Location = New Point(12, 118)
            grid.Size = New Size(896, 240)
            grid.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
            grid.ReadOnly = True
            grid.AllowUserToAddRows = False
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            grid.Columns.Add("Row", "行")
            grid.Columns.Add("Name", "宛先")
            grid.Columns.Add("Category", "分類")
            grid.Columns.Add("Detail", "理由")
            grid.Columns(0).FillWeight = 8
            grid.Columns(1).FillWeight = 20
            grid.Columns(2).FillWeight = 12
            grid.Columns(3).FillWeight = 60

            txtReport.Location = New Point(12, 366)
            txtReport.Size = New Size(896, 190)
            txtReport.Anchor = AnchorStyles.Top Or AnchorStyles.Bottom Or AnchorStyles.Left Or AnchorStyles.Right
            txtReport.Multiline = True
            txtReport.ScrollBars = ScrollBars.Both
            txtReport.WordWrap = False
            txtReport.ReadOnly = True
            txtReport.Font = New Font("Consolas", 9.0F)

            btnExportText.Text = "レポートをテキストで保存"
            btnExportText.Location = New Point(12, 566)
            btnExportText.Size = New Size(200, 30)
            btnExportText.Anchor = AnchorStyles.Bottom Or AnchorStyles.Left
            AddHandler btnExportText.Click, AddressOf OnExportText

            btnExportCsv.Text = "指摘一覧をCSVで保存"
            btnExportCsv.Location = New Point(222, 566)
            btnExportCsv.Size = New Size(200, 30)
            btnExportCsv.Anchor = AnchorStyles.Bottom Or AnchorStyles.Left
            AddHandler btnExportCsv.Click, AddressOf OnExportCsv

            Controls.Add(lblFile)
            Controls.Add(txtFile)
            Controls.Add(btnBrowse)
            Controls.Add(btnInspect)
            Controls.Add(lblSummary)
            Controls.Add(grid)
            Controls.Add(txtReport)
            Controls.Add(btnExportText)
            Controls.Add(btnExportCsv)
        End Sub

        Private Sub OnBrowse(sender As Object, e As EventArgs)
            Using dlg As New OpenFileDialog()
                dlg.Filter = "CSVファイル (*.csv)|*.csv|すべてのファイル (*.*)|*.*"
                dlg.Title = "住所録CSVを選んでください"
                If dlg.ShowDialog(Me) = DialogResult.OK Then txtFile.Text = dlg.FileName
            End Using
        End Sub

        Private Sub OnInspect(sender As Object, e As EventArgs)
            Dim filePath As String = txtFile.Text.Trim()
            If filePath.Length = 0 Then
                MessageBox.Show("CSVファイルを指定してください。", "はがき宛名ミス点検工房", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If
            Try
                btnInspect.Enabled = False
                Dim records = CsvAddressLoader.LoadFile(filePath)
                _lastResult = AddressInspector.Inspect(records)
                _lastSource = Path.GetFileName(filePath)
                grid.Rows.Clear()
                For Each f In _lastResult.Findings
                    grid.Rows.Add(f.RowNumber.ToString(), f.DisplayName, f.Category, f.Detail)
                Next
                txtReport.Text = AddressInspector.BuildReport(_lastResult, _lastSource)
                lblSummary.Text = "点検結果: " & _lastResult.Records.Count.ToString() & " 件を点検し、指摘は " & _lastResult.Findings.Count.ToString() & " 件です。" &
                    If(_lastResult.SkippedOverLimit > 0, " 無料版の上限を超えた " & _lastResult.SkippedOverLimit.ToString() & " 件は点検していません (有料版の範囲)。", "")
            Catch ex As Exception
                MessageBox.Show("点検中にエラーが発生しました。" & Environment.NewLine & Environment.NewLine & ex.Message,
                                "はがき宛名ミス点検工房", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Finally
                btnInspect.Enabled = True
            End Try
        End Sub

        Private Sub OnExportText(sender As Object, e As EventArgs)
            If _lastResult Is Nothing Then
                MessageBox.Show("先に点検してください。", "はがき宛名ミス点検工房", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If
            Try
                Using dlg As New SaveFileDialog()
                    dlg.Filter = "テキストファイル (*.txt)|*.txt"
                    dlg.FileName = "宛名点検レポート.txt"
                    If dlg.ShowDialog(Me) = DialogResult.OK Then
                        File.WriteAllText(dlg.FileName, AddressInspector.BuildReport(_lastResult, _lastSource), New UTF8Encoding(True))
                    End If
                End Using
            Catch ex As Exception
                MessageBox.Show("保存中にエラーが発生しました。" & Environment.NewLine & Environment.NewLine & ex.Message,
                                "はがき宛名ミス点検工房", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub

        Private Sub OnExportCsv(sender As Object, e As EventArgs)
            If _lastResult Is Nothing Then
                MessageBox.Show("先に点検してください。", "はがき宛名ミス点検工房", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If
            Try
                Using dlg As New SaveFileDialog()
                    dlg.Filter = "CSVファイル (*.csv)|*.csv"
                    dlg.FileName = "宛名点検-指摘一覧.csv"
                    If dlg.ShowDialog(Me) = DialogResult.OK Then
                        File.WriteAllText(dlg.FileName, AddressInspector.BuildFindingsCsv(_lastResult), New UTF8Encoding(True))
                    End If
                End Using
            Catch ex As Exception
                MessageBox.Show("保存中にエラーが発生しました。" & Environment.NewLine & Environment.NewLine & ex.Message,
                                "はがき宛名ミス点検工房", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub

    End Class

End Namespace
