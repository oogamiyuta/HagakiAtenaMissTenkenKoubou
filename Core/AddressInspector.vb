Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Text.RegularExpressions

Namespace Core

    ''' <summary>
    ''' 宛名ミスの診断ロジック。
    ''' (1) 敬称ミス (個人宛に御中 / 会社・団体宛に様 / 敬称なし / 様と御中の重ね)
    ''' (2) 連名への敬称の付け重ね・付け忘れ
    ''' (3) 喪中フラグがある相手が年賀状送付対象に入っている
    ''' (4) 同一住所・同一氏名の重複登録
    ''' (5) 郵便番号と住所の都道府県の食い違い (照合表にある郵便番号だけを判定し、不明なものは判定しない)
    ''' </summary>
    Public Module AddressInspector

        Public Const FreeLimit As Integer = 50

        Private ReadOnly PrefectureNames As String() = {
            "北海道", "青森県", "岩手県", "宮城県", "秋田県", "山形県", "福島県",
            "茨城県", "栃木県", "群馬県", "埼玉県", "千葉県", "東京都", "神奈川県",
            "新潟県", "富山県", "石川県", "福井県", "山梨県", "長野県", "岐阜県",
            "静岡県", "愛知県", "三重県", "滋賀県", "京都府", "大阪府", "兵庫県",
            "奈良県", "和歌山県", "鳥取県", "島根県", "岡山県", "広島県", "山口県",
            "徳島県", "香川県", "愛媛県", "高知県", "福岡県", "佐賀県", "長崎県",
            "熊本県", "大分県", "宮崎県", "鹿児島県", "沖縄県"}

        ''' <summary>全レコードを診断する。無料版は先頭 FreeLimit 件まで (超過分は Notes に明記)。</summary>
        Public Function Inspect(records As List(Of AddressRecord)) As InspectionResult
            Dim result As New InspectionResult()
            Dim target As New List(Of AddressRecord)()
            For Each rec In records
                If target.Count < FreeLimit Then
                    target.Add(rec)
                Else
                    result.SkippedOverLimit += 1
                End If
            Next
            result.Records = target
            If result.SkippedOverLimit > 0 Then
                result.Notes.Add("無料版は先頭 " & FreeLimit.ToString() & " 件まで点検しました。残り " & result.SkippedOverLimit.ToString() & " 件は有料版 (Pro) の範囲です。")
            End If

            For Each rec In target
                InspectHonorific(rec, result.Findings)
                InspectJoint(rec, result.Findings)
                InspectMourning(rec, result.Findings)
                InspectPostal(rec, result.Findings)
            Next
            InspectDuplicates(target, result.Findings)
            result.Findings.Sort(Function(a, b) If(a.RowNumber <> b.RowNumber, a.RowNumber.CompareTo(b.RowNumber), String.Compare(a.Category, b.Category, StringComparison.Ordinal)))
            Return result
        End Function

        Private Sub Add(findings As List(Of Finding), rec As AddressRecord, category As String, detail As String)
            findings.Add(New Finding With {.RowNumber = rec.RowNumber, .DisplayName = rec.DisplayName, .Category = category, .Detail = detail})
        End Sub

        Private Sub InspectHonorific(rec As AddressRecord, findings As List(Of Finding))
            Dim h As String = If(rec.Honorific, "").Trim()
            Dim hasSama As Boolean = h.Contains("様")
            Dim hasOnchu As Boolean = h.Contains("御中")
            If hasSama AndAlso hasOnchu Then
                Add(findings, rec, "敬称", "敬称に「様」と「御中」の両方が付いています (敬称: " & h & ")。どちらか一方にしてください。個人宛は「様」、会社・団体宛は「御中」が目安です。")
                Return
            End If
            If h.Contains("様様") Then
                Add(findings, rec, "敬称", "敬称が「様様」と重なっています。1つにしてください。")
                Return
            End If
            If rec.IsCompany Then
                If hasSama Then
                    Add(findings, rec, "敬称", "会社・団体宛なのに敬称が「様」になっています (宛先: " & rec.DisplayName & ")。会社・団体宛は「御中」が目安です。担当者個人宛の場合は担当者氏名に「様」を付けてください。")
                ElseIf Not hasOnchu Then
                    If h = "" Then
                        Add(findings, rec, "敬称", "会社・団体宛なのに敬称が付いていません (宛先: " & rec.DisplayName & ")。「御中」を付けるのが目安です。")
                    Else
                        Add(findings, rec, "敬称", "会社・団体宛の敬称が「" & h & "」になっています。「御中」が目安です。")
                    End If
                End If
            Else
                If hasOnchu Then
                    Add(findings, rec, "敬称", "個人宛なのに敬称が「御中」になっています (宛先: " & rec.DisplayName & ")。個人宛は「様」が目安です。")
                ElseIf Not hasSama Then
                    If h = "" Then
                        Add(findings, rec, "敬称", "個人宛なのに敬称が付いていません (宛先: " & rec.DisplayName & ")。「様」を付けるのが目安です。")
                    Else
                        Add(findings, rec, "敬称", "個人宛の敬称が「" & h & "」になっています。「様」が目安です。")
                    End If
                End If
            End If
        End Sub

        Private Sub InspectJoint(rec As AddressRecord, findings As List(Of Finding))
            If String.IsNullOrWhiteSpace(rec.JointName) Then Return
            Dim jh As String = If(rec.JointHonorific, "").Trim()
            If jh = "" Then
                Add(findings, rec, "連名敬称", "連名 (" & rec.JointName & ") に敬称が付いていません。連名の方にも「様」を付けるのが目安です。")
                Return
            End If
            If jh.Contains("様様") OrElse (jh.Contains("様") AndAlso jh.Contains("御中")) Then
                Add(findings, rec, "連名敬称", "連名 (" & rec.JointName & ") の敬称が「" & jh & "」と重なっています。1つ (通常は「様」) にしてください。")
            ElseIf jh.Contains("御中") Then
                Add(findings, rec, "連名敬称", "連名 (" & rec.JointName & ") は個人なので敬称は「様」が目安です (現在: " & jh & ")。")
            ElseIf Not jh.Contains("様") Then
                Add(findings, rec, "連名敬称", "連名 (" & rec.JointName & ") の敬称が「" & jh & "」になっています。「様」が目安です。")
            End If
        End Sub

        ''' <summary>喪中として解釈できる値かどうか。</summary>
        Public Function IsMourning(text As String) As Boolean
            If String.IsNullOrWhiteSpace(text) Then Return False
            Dim s As String = text.Trim()
            Return s = "1" OrElse s = "○" OrElse s = "●" OrElse s = "有" OrElse s = "あり" OrElse s = "はい" OrElse
                   s = "喪中" OrElse String.Equals(s, "TRUE", StringComparison.OrdinalIgnoreCase) OrElse
                   String.Equals(s, "Y", StringComparison.OrdinalIgnoreCase) OrElse String.Equals(s, "YES", StringComparison.OrdinalIgnoreCase)
        End Function

        ''' <summary>年賀状送付対象として解釈できる値かどうか。</summary>
        Public Function IsNengajoTarget(text As String) As Boolean
            If String.IsNullOrWhiteSpace(text) Then Return False
            Dim s As String = text.Trim()
            Return s.Contains("年賀状") OrElse s = "対象" OrElse s = "送付する" OrElse s = "送付" OrElse s = "はい" OrElse
                   s = "1" OrElse s = "○" OrElse String.Equals(s, "TRUE", StringComparison.OrdinalIgnoreCase) OrElse
                   String.Equals(s, "YES", StringComparison.OrdinalIgnoreCase)
        End Function

        Private Sub InspectMourning(rec As AddressRecord, findings As List(Of Finding))
            If IsMourning(rec.MourningText) AndAlso IsNengajoTarget(rec.SendTargetText) Then
                Add(findings, rec, "喪中", "喪中フラグがあるのに年賀状送付対象に入っています (宛先: " & rec.DisplayName & ")。年賀状ではなく寒中見舞いにするか、送付対象から外してください。")
            End If
        End Sub

        Private Sub InspectDuplicates(records As List(Of AddressRecord), findings As List(Of Finding))
            Dim groups As New Dictionary(Of String, List(Of AddressRecord))(StringComparer.Ordinal)
            For Each rec In records
                Dim key As String = Normalize(rec.DisplayName) & "|" & Normalize(rec.Address) & "|" & Normalize(rec.PostalCode)
                If Normalize(rec.DisplayName) = "" AndAlso Normalize(rec.Address) = "" Then Continue For
                Dim list As List(Of AddressRecord) = Nothing
                If Not groups.TryGetValue(key, list) Then
                    list = New List(Of AddressRecord)()
                    groups(key) = list
                End If
                list.Add(rec)
            Next
            For Each pair In groups
                If pair.Value.Count >= 2 Then
                    Dim rows As String = ""
                    For Each r In pair.Value
                        If rows <> "" Then rows &= ", "
                        rows &= r.RowNumber.ToString()
                    Next
                    For Each r In pair.Value
                        Add(findings, r, "重複", "同一氏名・同一住所の登録が " & pair.Value.Count.ToString() & " 件あります (行: " & rows & ")。二重に送らないよう、1件にまとめてください。")
                    Next
                End If
            Next
        End Sub

        Private Function Normalize(text As String) As String
            If text Is Nothing Then Return ""
            Return text.Replace(" ", "").Replace("　", "").Replace("-", "").Replace("ー", "").Trim().ToLowerInvariant()
        End Function

        ''' <summary>住所文字列または都道府県列から都道府県名を取り出す。見つからなければ空文字。</summary>
        Public Function DetectPrefecture(rec As AddressRecord) As String
            If Not String.IsNullOrWhiteSpace(rec.Prefecture) Then
                For Each p In PrefectureNames
                    If rec.Prefecture.Trim().StartsWith(p, StringComparison.Ordinal) Then Return p
                Next
            End If
            If Not String.IsNullOrWhiteSpace(rec.Address) Then
                For Each p In PrefectureNames
                    If rec.Address.Trim().StartsWith(p, StringComparison.Ordinal) Then Return p
                Next
            End If
            Return ""
        End Function

        ''' <summary>
        ''' 郵便番号 (上3桁) から都道府県を引く。確実に判定できる範囲だけを収録し、
        ''' 表にない郵便番号は Nothing を返して判定しない (誤判定防止)。
        ''' </summary>
        Public Function PrefectureFromPostal(postalCode As String) As String
            If String.IsNullOrWhiteSpace(postalCode) Then Return Nothing
            Dim digits As String = Regex.Replace(postalCode, "[^0-9]", "")
            If digits.Length < 3 Then Return Nothing
            Dim p3 As Integer
            If Not Integer.TryParse(digits.Substring(0, 3), p3) Then Return Nothing
            Select Case p3
                Case 1 To 7, 40 To 99 : Return "北海道"
                Case 100 To 199 : Return "東京都"
                Case 210 To 219 : Return "神奈川県"
                Case 220 To 259 : Return "神奈川県"
                Case 260 To 299 : Return "千葉県"
                Case 330 To 369 : Return "埼玉県"
                Case 400 To 409 : Return "山梨県"
                Case 460 To 489 : Return "愛知県"
                Case 500 To 509 : Return "岐阜県"
                Case 520 To 529 : Return "滋賀県"
                Case 530 To 599 : Return "大阪府"
                Case 600 To 629 : Return "京都府"
                Case 650 To 679 : Return "兵庫県"
                Case 700 To 719 : Return "岡山県"
                Case 730 To 739 : Return "広島県"
                Case 760 To 769 : Return "香川県"
                Case 780 To 789 : Return "高知県"
                Case 790 To 799 : Return "愛媛県"
                Case 800 To 839 : Return "福岡県"
                Case 840 To 849 : Return "佐賀県"
                Case 850 To 859 : Return "長崎県"
                Case 860 To 869 : Return "熊本県"
                Case 870 To 879 : Return "大分県"
                Case 880 To 889 : Return "宮崎県"
                Case 890 To 899 : Return "鹿児島県"
                Case 900 To 909 : Return "沖縄県"
                Case 980 To 989 : Return "宮城県"
                Case Else : Return Nothing
            End Select
        End Function

        Private Sub InspectPostal(rec As AddressRecord, findings As List(Of Finding))
            Dim expected As String = PrefectureFromPostal(rec.PostalCode)
            If expected Is Nothing Then Return
            Dim actual As String = DetectPrefecture(rec)
            If actual = "" Then Return
            If actual <> expected Then
                Add(findings, rec, "郵便番号", "郵便番号 " & rec.PostalCode.Trim() & " は " & expected & " の番号帯ですが、住所の都道府県は " & actual & " になっています。郵便番号か住所のどちらかが間違っている可能性があります。")
            End If
        End Sub

        ''' <summary>レポートテキストを作る。</summary>
        Public Function BuildReport(result As InspectionResult, sourceName As String) As String
            Dim sb As New System.Text.StringBuilder()
            sb.AppendLine("はがき宛名ミス点検工房 (無料版) 点検レポート")
            sb.AppendLine("対象ファイル: " & sourceName)
            sb.AppendLine("点検件数: " & result.Records.Count.ToString() & " 件 / 指摘: " & result.Findings.Count.ToString() & " 件")
            sb.AppendLine("")
            If result.Findings.Count = 0 Then
                sb.AppendLine("指摘はありませんでした。")
            Else
                For Each f In result.Findings
                    sb.AppendLine("行 " & f.RowNumber.ToString() & " / " & f.DisplayName & " / [" & f.Category & "] " & f.Detail)
                Next
            End If
            For Each n In result.Notes
                sb.AppendLine("")
                sb.AppendLine("メモ: " & n)
            Next
            Return sb.ToString()
        End Function

        ''' <summary>指摘一覧をCSVテキストにする。</summary>
        Public Function BuildFindingsCsv(result As InspectionResult) As String
            Dim sb As New System.Text.StringBuilder()
            sb.AppendLine("行番号,宛先,分類,理由")
            For Each f In result.Findings
                sb.AppendLine(f.RowNumber.ToString() & "," & CsvEscape(f.DisplayName) & "," & CsvEscape(f.Category) & "," & CsvEscape(f.Detail))
            Next
            Return sb.ToString()
        End Function

        Private Function CsvEscape(text As String) As String
            If text Is Nothing Then Return ""
            If text.Contains(",") OrElse text.Contains("""") OrElse text.Contains(vbLf) Then
                Return """" & text.Replace("""", """""") & """"
            End If
            Return text
        End Function

    End Module

End Namespace
