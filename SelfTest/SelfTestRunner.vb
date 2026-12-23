Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Text
Imports HagakiAtenaMissTenkenKoubou.Core

Namespace SelfTest

    ''' <summary>
    ''' 自己テスト。--selftest で起動すると、診断ロジックを具体例で検証し、
    ''' 結果を selftest-report.txt に書いて終了コード (0=全通過 / 1=失敗あり) を返す。
    ''' </summary>
    Public Module SelfTestRunner

        Private _passed As Integer = 0
        Private _failed As Integer = 0
        Private ReadOnly _log As New StringBuilder()

        Public Function Run(outputFolder As String) As Integer
            _passed = 0
            _failed = 0
            _log.Clear()
            _log.AppendLine("はがき宛名ミス点検工房 自己テスト")
            _log.AppendLine("実行日時: " & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"))
            _log.AppendLine("")

            TestHonorific()
            TestJoint()
            TestMourning()
            TestPostal()
            TestDuplicatesAndClean()
            TestCsvEndToEnd(outputFolder)
            TestFreeLimit()

            _log.AppendLine("")
            _log.AppendLine("結果: " & _passed.ToString() & " / " & (_passed + _failed).ToString() & " 通過")
            Try
                Directory.CreateDirectory(outputFolder)
                File.WriteAllText(Path.Combine(outputFolder, "selftest-report.txt"), _log.ToString(), New UTF8Encoding(True))
            Catch ex As Exception
            End Try
            Return If(_failed = 0, 0, 1)
        End Function

        Private Sub Check(name As String, condition As Boolean, detail As String)
            If condition Then
                _passed += 1
                _log.AppendLine("[PASS] " & name & " - " & detail)
            Else
                _failed += 1
                _log.AppendLine("[FAIL] " & name & " - " & detail)
            End If
        End Sub

        Private Function HasCategory(result As InspectionResult, category As String) As Boolean
            For Each f In result.Findings
                If f.Category = category Then Return True
            Next
            Return False
        End Function

        Private Function InspectOne(rec As AddressRecord) As InspectionResult
            Return AddressInspector.Inspect(New List(Of AddressRecord) From {rec})
        End Function

        Private Sub TestHonorific()
            Dim r1 = InspectOne(New AddressRecord With {.RowNumber = 2, .Name = "山田太郎", .Honorific = "御中", .PostalCode = "100-0001", .Prefecture = "東京都", .Address = "東京都千代田区千代田1-1"})
            Check("敬称: 個人宛に御中はNG", HasCategory(r1, "敬称"), "個人宛+御中は敬称指摘が出るはず、指摘数 " & r1.Findings.Count.ToString())

            Dim r2 = InspectOne(New AddressRecord With {.RowNumber = 2, .CompanyName = "サンプル株式会社", .Category = "会社", .Honorific = "様", .PostalCode = "530-0001", .Prefecture = "大阪府", .Address = "大阪府大阪市北区梅田1-1"})
            Check("敬称: 会社宛に様はNG", HasCategory(r2, "敬称"), "会社宛+様は敬称指摘が出るはず、指摘数 " & r2.Findings.Count.ToString())

            Dim r3 = InspectOne(New AddressRecord With {.RowNumber = 2, .Name = "山田太郎", .Honorific = "", .Address = "東京都千代田区千代田1-1"})
            Check("敬称: 個人宛の敬称なしはNG", HasCategory(r3, "敬称"), "個人宛+敬称なしは指摘が出るはず")

            Dim r4 = InspectOne(New AddressRecord With {.RowNumber = 2, .CompanyName = "サンプル株式会社", .Category = "会社", .Honorific = "御中", .Address = "大阪府大阪市北区梅田1-1"})
            Check("敬称: 会社宛に御中は正常", r4.Findings.Count = 0, "会社宛+御中は指摘なしのはず、実際 " & r4.Findings.Count.ToString())
        End Sub

        Private Sub TestJoint()
            Dim r1 = InspectOne(New AddressRecord With {.RowNumber = 2, .Name = "山田太郎", .Honorific = "様", .JointName = "山田花子", .JointHonorific = ""})
            Check("連名: 敬称の付け忘れはNG", HasCategory(r1, "連名敬称"), "連名+敬称なしは連名敬称の指摘が出るはず")

            Dim r2 = InspectOne(New AddressRecord With {.RowNumber = 2, .Name = "山田太郎", .Honorific = "様", .JointName = "山田花子", .JointHonorific = "様様"})
            Check("連名: 敬称の付け重ねはNG", HasCategory(r2, "連名敬称"), "連名+様様は連名敬称の指摘が出るはず")

            Dim r3 = InspectOne(New AddressRecord With {.RowNumber = 2, .Name = "山田太郎", .Honorific = "様", .JointName = "山田花子", .JointHonorific = "様"})
            Check("連名: 正常な連名敬称は指摘なし", r3.Findings.Count = 0, "連名+様は指摘なしのはず、実際 " & r3.Findings.Count.ToString())
        End Sub

        Private Sub TestMourning()
            Dim r1 = InspectOne(New AddressRecord With {.RowNumber = 2, .Name = "佐藤一郎", .Honorific = "様", .MourningText = "喪中", .SendTargetText = "年賀状"})
            Check("喪中: 年賀状対象に入っている場合はNG", HasCategory(r1, "喪中"), "喪中+年賀状対象は喪中指摘が出るはず")

            Dim r2 = InspectOne(New AddressRecord With {.RowNumber = 2, .Name = "佐藤一郎", .Honorific = "様", .MourningText = "喪中", .SendTargetText = "寒中見舞い"})
            Check("喪中: 寒中見舞いは指摘なし", Not HasCategory(r2, "喪中"), "喪中+寒中見舞いは喪中指摘なしのはず")

            Check("喪中判定: 値の解釈", AddressInspector.IsMourning("はい") AndAlso AddressInspector.IsMourning("1") AndAlso Not AddressInspector.IsMourning("") AndAlso Not AddressInspector.IsMourning("なし"),
                  "はい/1は喪中、空/なしは喪中でないはず")
        End Sub

        Private Sub TestPostal()
            Dim r1 = InspectOne(New AddressRecord With {.RowNumber = 2, .Name = "鈴木次郎", .Honorific = "様", .PostalCode = "100-0001", .Prefecture = "大阪府", .Address = "大阪府大阪市北区梅田1-1"})
            Check("郵便番号: 東京都の番号に大阪府はNG", HasCategory(r1, "郵便番号"), "100-0001+大阪府は郵便番号指摘が出るはず")

            Dim r2 = InspectOne(New AddressRecord With {.RowNumber = 2, .Name = "鈴木次郎", .Honorific = "様", .PostalCode = "530-0001", .Prefecture = "大阪府", .Address = "大阪府大阪市北区梅田1-1"})
            Check("郵便番号: 一致する場合は指摘なし", r2.Findings.Count = 0, "530-0001+大阪府は指摘なしのはず、実際 " & r2.Findings.Count.ToString())

            Check("郵便番号: 表にない番号は判定しない", AddressInspector.PrefectureFromPostal("999-9999") Is Nothing,
                  "999は照合表にないため Nothing のはず")
            Check("郵便番号: 主要番号の照合", AddressInspector.PrefectureFromPostal("060-0001") = "北海道" AndAlso AddressInspector.PrefectureFromPostal("900-0001") = "沖縄県" AndAlso AddressInspector.PrefectureFromPostal("460-0001") = "愛知県",
                  "060=北海道、900=沖縄県、460=愛知県のはず")
        End Sub

        Private Sub TestDuplicatesAndClean()
            Dim list As New List(Of AddressRecord) From {
                New AddressRecord With {.RowNumber = 2, .Name = "高橋健", .Honorific = "様", .PostalCode = "100-0001", .Prefecture = "東京都", .Address = "東京都千代田区千代田1-1"},
                New AddressRecord With {.RowNumber = 3, .Name = "高橋健", .Honorific = "様", .PostalCode = "100-0001", .Prefecture = "東京都", .Address = "東京都千代田区千代田1-1"}}
            Dim rd = AddressInspector.Inspect(list)
            Check("重複: 同一氏名・同一住所はNG", HasCategory(rd, "重複"), "重複2件は重複指摘が出るはず、指摘数 " & rd.Findings.Count.ToString())

            Dim clean = InspectOne(New AddressRecord With {.RowNumber = 2, .Name = "山田太郎", .Honorific = "様", .PostalCode = "100-0001", .Prefecture = "東京都", .Address = "東京都千代田区千代田1-1", .MourningText = "", .SendTargetText = "年賀状"})
            Check("正常データ: 誤検出なし", clean.Findings.Count = 0, "正常な個人宛は指摘0件のはず、実際 " & clean.Findings.Count.ToString())
        End Sub

        Private Sub TestCsvEndToEnd(outputFolder As String)
            Try
                Dim work As String = Path.Combine(outputFolder, "work")
                Directory.CreateDirectory(work)
                Dim csvPath As String = Path.Combine(work, "sample-addresses.csv")
                Dim csv As New StringBuilder()
                csv.AppendLine("氏名,連名,連名敬称,会社名,区分,敬称,郵便番号,都道府県,住所,喪中フラグ,送付対象")
                csv.AppendLine("山田太郎,,,,個人,御中,100-0001,東京都,東京都千代田区千代田1-1,,年賀状")
                csv.AppendLine("佐藤一郎,,,,個人,様,530-0001,大阪府,大阪府大阪市北区梅田1-1,喪中,年賀状")
                csv.AppendLine("鈴木次郎,,,,個人,様,530-0001,大阪府,大阪府大阪市北区梅田1-1,,年賀状")
                File.WriteAllText(csvPath, csv.ToString(), New UTF8Encoding(True))
                Dim records = CsvAddressLoader.LoadFile(csvPath)
                Check("CSV: 読み込み件数", records.Count = 3, "3件読めるはず、実際 " & records.Count.ToString())
                Dim result = AddressInspector.Inspect(records)
                Check("CSV: 通しで御中ミスと喪中を検出", HasCategory(result, "敬称") AndAlso HasCategory(result, "喪中"),
                      "敬称と喪中の両方が出るはず、指摘数 " & result.Findings.Count.ToString())
                Dim report As String = AddressInspector.BuildReport(result, "sample-addresses.csv")
                Check("レポート: 日本語の理由を含む", report.Contains("御中") AndAlso report.Contains("喪中"), "レポートに理由が含まれるはず")
                Dim findingsCsv As String = AddressInspector.BuildFindingsCsv(result)
                Check("CSV出力: ヘッダーと行がある", findingsCsv.Contains("行番号,宛先,分類,理由") AndAlso result.Findings.Count >= 2, "指摘CSVが作れるはず")
            Catch ex As Exception
                Check("CSV: 通しテストで例外なし", False, ex.Message)
            End Try
        End Sub

        Private Sub TestFreeLimit()
            Dim list As New List(Of AddressRecord)()
            For i As Integer = 1 To 55
                list.Add(New AddressRecord With {.RowNumber = i + 1, .Name = "テスト" & i.ToString(), .Honorific = "様", .Address = "東京都千代田区千代田1-" & i.ToString()})
            Next
            Dim result = AddressInspector.Inspect(list)
            Check("無料版上限: 50件まで点検し超過を数える", result.Records.Count = 50 AndAlso result.SkippedOverLimit = 5,
                  "50件点検・5件超過のはず、実際 点検 " & result.Records.Count.ToString() & " / 超過 " & result.SkippedOverLimit.ToString())
        End Sub

    End Module

End Namespace
