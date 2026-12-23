Option Strict On
Option Explicit On

Imports System
Imports System.IO
Imports System.Windows.Forms

' RootNamespace (HagakiAtenaMissTenkenKoubou) が自動で付くため、ここでは名前空間を宣言しない。
' StartupObject は HagakiAtenaMissTenkenKoubou.Program。

''' <summary>
''' アプリケーションのエントリポイント。
''' 通常起動では MainForm を表示し、--selftest 指定時は自己テストだけを実行する。
''' </summary>
Public Module Program

    <STAThread>
    Public Sub Main(args As String())
        Try
            If args IsNot Nothing AndAlso args.Length >= 1 AndAlso
               String.Equals(args(0), "--selftest", StringComparison.OrdinalIgnoreCase) Then

                Dim outputFolder As String
                If args.Length >= 2 AndAlso Not String.IsNullOrWhiteSpace(args(1)) Then
                    outputFolder = args(1)
                Else
                    outputFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "selftest-output")
                End If

                Dim exitCode As Integer = SelfTest.SelfTestRunner.Run(outputFolder)
                Environment.ExitCode = exitCode
                Return
            End If

            Application.EnableVisualStyles()
            Application.SetCompatibleTextRenderingDefault(False)
            Application.Run(New UI.MainForm())

        Catch ex As Exception
            MessageBox.Show(
                "起動中にエラーが発生しました。" & Environment.NewLine & Environment.NewLine & ex.Message,
                "はがき宛名ミス点検工房",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error)
            Environment.ExitCode = 1
        End Try
    End Sub

End Module
