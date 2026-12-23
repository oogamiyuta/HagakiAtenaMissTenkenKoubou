Option Strict On
Option Explicit On

Imports System.Collections.Generic

Namespace Core

    ''' <summary>住所録CSVの1行分。</summary>
    Public Class AddressRecord
        Public Property RowNumber As Integer
        Public Property Name As String = ""
        Public Property JointName As String = ""
        Public Property JointHonorific As String = ""
        Public Property CompanyName As String = ""
        Public Property Category As String = ""
        Public Property Honorific As String = ""
        Public Property PostalCode As String = ""
        Public Property Prefecture As String = ""
        Public Property Address As String = ""
        Public Property MourningText As String = ""
        Public Property SendTargetText As String = ""

        ''' <summary>会社・団体宛かどうか。会社名列がある、または区分が会社/団体/法人/組織の場合に True。</summary>
        Public ReadOnly Property IsCompany As Boolean
            Get
                If Not String.IsNullOrWhiteSpace(CompanyName) Then Return True
                If Category IsNot Nothing AndAlso (Category.Contains("会社") OrElse Category.Contains("団体") OrElse
                   Category.Contains("法人") OrElse Category.Contains("組織") OrElse Category.Contains("店舗")) Then Return True
                Return False
            End Get
        End Property

        Public ReadOnly Property DisplayName As String
            Get
                If Not String.IsNullOrWhiteSpace(CompanyName) Then Return CompanyName
                Return Name
            End Get
        End Property
    End Class

    ''' <summary>診断結果の1件 (理由付き)。</summary>
    Public Class Finding
        Public Property RowNumber As Integer
        Public Property DisplayName As String = ""
        Public Property Category As String = ""
        Public Property Detail As String = ""
    End Class

    ''' <summary>点検全体の結果。</summary>
    Public Class InspectionResult
        Public Property Records As New List(Of AddressRecord)()
        Public Property Findings As New List(Of Finding)()
        Public Property SkippedOverLimit As Integer = 0
        Public Property Notes As New List(Of String)()
    End Class

End Namespace
