Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Text

Namespace Core

    ''' <summary>
    ''' 住所録CSVの読み込み。UTF-8 (BOM付き/なし) を優先し、読めなければ Shift_JIS (CP932) で読み直す。
    ''' ヘッダー行が必須で、日本語名と英語名の両方に対応する。
    ''' 想定列: 氏名, 連名, 連名敬称, 会社名, 区分, 敬称, 郵便番号, 都道府県, 住所, 喪中フラグ, 送付対象
    ''' </summary>
    Public Module CsvAddressLoader

        Private ReadOnly HeaderAliases As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
            {"氏名", "Name"}, {"名前", "Name"}, {"宛名", "Name"}, {"宛先氏名", "Name"}, {"Name", "Name"},
            {"連名", "JointName"}, {"連名氏名", "JointName"}, {"JointName", "JointName"},
            {"連名敬称", "JointHonorific"}, {"JointHonorific", "JointHonorific"},
            {"会社名", "CompanyName"}, {"団体名", "CompanyName"}, {"組織名", "CompanyName"}, {"会社・団体名", "CompanyName"}, {"CompanyName", "CompanyName"},
            {"区分", "Category"}, {"宛先区分", "Category"}, {"種別", "Category"}, {"Category", "Category"},
            {"敬称", "Honorific"}, {"Honorific", "Honorific"},
            {"郵便番号", "PostalCode"}, {"PostalCode", "PostalCode"}, {"Zip", "PostalCode"},
            {"都道府県", "Prefecture"}, {"Prefecture", "Prefecture"},
            {"住所", "Address"}, {"Address", "Address"},
            {"喪中フラグ", "Mourning"}, {"喪中", "Mourning"}, {"Mourning", "Mourning"},
            {"送付対象", "SendTarget"}, {"送付区分", "SendTarget"}, {"年賀状対象", "SendTarget"}, {"用途", "SendTarget"}, {"SendTarget", "SendTarget"}
        }

        ''' <summary>CSVファイルを読み、住所録の一覧を返す。読めない場合は例外を投げる。</summary>
        Public Function LoadFile(path As String) As List(Of AddressRecord)
            Dim text As String = ReadTextAuto(path)
            Dim rows As List(Of List(Of String)) = ParseCsv(text)
            Dim result As New List(Of AddressRecord)()
            If rows.Count = 0 Then Return result

            Dim header As List(Of String) = rows(0)
            Dim colIndex As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            For i As Integer = 0 To header.Count - 1
                Dim key As String = Nothing
                If HeaderAliases.TryGetValue(header(i).Trim(), key) Then
                    If Not colIndex.ContainsKey(key) Then colIndex(key) = i
                End If
            Next
            If Not colIndex.ContainsKey("Name") AndAlso Not colIndex.ContainsKey("CompanyName") Then
                Throw New InvalidDataException("ヘッダー行に想定列 (氏名/会社名) が見つかりません。想定列: 氏名, 連名, 連名敬称, 会社名, 区分, 敬称, 郵便番号, 都道府県, 住所, 喪中フラグ, 送付対象")
            End If

            For r As Integer = 1 To rows.Count - 1
                Dim row As List(Of String) = rows(r)
                Dim allEmpty As Boolean = True
                For Each c In row
                    If Not String.IsNullOrWhiteSpace(c) Then allEmpty = False
                Next
                If allEmpty Then Continue For

                Dim rec As New AddressRecord With {.RowNumber = r + 1}
                rec.Name = GetCell(row, colIndex, "Name")
                rec.JointName = GetCell(row, colIndex, "JointName")
                rec.JointHonorific = GetCell(row, colIndex, "JointHonorific")
                rec.CompanyName = GetCell(row, colIndex, "CompanyName")
                rec.Category = GetCell(row, colIndex, "Category")
                rec.Honorific = GetCell(row, colIndex, "Honorific")
                rec.PostalCode = GetCell(row, colIndex, "PostalCode")
                rec.Prefecture = GetCell(row, colIndex, "Prefecture")
                rec.Address = GetCell(row, colIndex, "Address")
                rec.MourningText = GetCell(row, colIndex, "Mourning")
                rec.SendTargetText = GetCell(row, colIndex, "SendTarget")
                result.Add(rec)
            Next
            Return result
        End Function

        Private Function GetCell(row As List(Of String), colIndex As Dictionary(Of String, Integer), key As String) As String
            Dim idx As Integer
            If Not colIndex.TryGetValue(key, idx) Then Return ""
            If idx < 0 OrElse idx >= row.Count Then Return ""
            Return row(idx).Trim()
        End Function

        ''' <summary>UTF-8として厳密に読めればUTF-8、読めなければ Shift_JIS として読む。</summary>
        Public Function ReadTextAuto(path As String) As String
            Dim bytes As Byte() = File.ReadAllBytes(path)
            Dim strict As New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False, throwOnInvalidBytes:=True)
            Try
                Return strict.GetString(bytes).TrimStart(ChrW(&HFEFF))
            Catch ex As DecoderFallbackException
                Try
                    Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)
                    Return Encoding.GetEncoding(932).GetString(bytes).TrimStart(ChrW(&HFEFF))
                Catch ex2 As Exception
                    Dim loose As New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False, throwOnInvalidBytes:=False)
                    Return loose.GetString(bytes).TrimStart(ChrW(&HFEFF))
                End Try
            End Try
        End Function

        ''' <summary>CSVテキストをパースする (引用符・カンマ・改行・""エスケープ対応)。</summary>
        Public Function ParseCsv(text As String) As List(Of List(Of String))
            Dim rows As New List(Of List(Of String))()
            Dim current As New List(Of String)()
            Dim field As New StringBuilder()
            Dim inQuotes As Boolean = False
            Dim i As Integer = 0
            Dim normalized As String = text.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)
            While i < normalized.Length
                Dim ch As Char = normalized(i)
                If inQuotes Then
                    If ch = """"c Then
                        If i + 1 < normalized.Length AndAlso normalized(i + 1) = """"c Then
                            field.Append(""""c)
                            i += 1
                        Else
                            inQuotes = False
                        End If
                    Else
                        field.Append(ch)
                    End If
                Else
                    If ch = """"c AndAlso field.Length = 0 Then
                        inQuotes = True
                    ElseIf ch = ","c Then
                        current.Add(field.ToString())
                        field.Clear()
                    ElseIf ch = vbLf Then
                        current.Add(field.ToString())
                        field.Clear()
                        rows.Add(current)
                        current = New List(Of String)()
                    Else
                        field.Append(ch)
                    End If
                End If
                i += 1
            End While
            If field.Length > 0 OrElse current.Count > 0 Then
                current.Add(field.ToString())
                rows.Add(current)
            End If
            Return rows
        End Function

    End Module

End Namespace
