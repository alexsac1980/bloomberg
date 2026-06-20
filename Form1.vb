Imports System.IO
Imports System.Text
Imports System.Net
Imports System.Data.SqlClient
Imports Excel = Microsoft.Office.Interop.Excel

Public Class Form1
    'ReadOnly APP As New Excel.Application
    Dim worksheet As Excel.Worksheet
    Dim workbook As Excel.Workbook
    Dim Tail As String = Format(Now, "yyyyMMdd") + ".xlsx"
    Dim xlsApp As Excel.Application
    Dim PathName As String = "P:\BloombergETF\Bloomberg\bin\Debug\data\"
    Dim FileName As String = ""
    Dim MyConnection As System.Data.OleDb.OleDbConnection
    Dim DtSet As System.Data.DataSet
    Dim MyCommand As System.Data.OleDb.OleDbDataAdapter
    Dim connetionString As String = "data source=praedicta-sql ;Integrated Security =True;initial catalog=dbMutualFund"
    Dim connection As New SqlConnection(connetionString)
    Dim adpter As New SqlDataAdapter
    Dim DellAdpter As New SqlDataAdapter
    Dim sql As String
    Dim fBrowse As New OpenFileDialog
    Dim ReportDate As String
    Dim first_rank_date As String
    Dim last_rank_change_date As String
    Dim mas() As String
    Dim OKFLAG As Boolean
    Dim dt As DataTable = New DataTable
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click

        Try
            OKFLAG = True
            sql = "EXEC [dbMutualFund].[dbo].[SelectData_ForBlumbergReport] @Fund_id=" + TextBox1.Text
            ExecuteQuery(sql, connetionString)
            dt = GetDataTable(sql, connetionString)
            Dim tempName As String = "P:\BloombergETF\Bloomberg\" & "blumberg_temp.xlsx"
            If dt.Rows.Count <> 0 Then
                FileName = PathName & "EWFUNDETF_" & TextBox1.Text & "_" & Tail  'Format(CalcDate, "yyyy-MM-dd") + ".xlsx"
                xlsApp = CType(CreateObject("Excel.Application"), Excel.Application)
                xlsApp.Workbooks.Open(tempName)
                worksheet = CType(xlsApp.Workbooks(1).Worksheets(1), Excel.Worksheet)
                worksheet.Name = "ETF Data "
                worksheet.Select()

                For c = 0 To 5
                    worksheet.Cells(c + 8, 9).value = dt.Columns.Item(c).Table.Rows.Item(0).ItemArray(c)
                Next c

                For c = 6 To 14
                    worksheet.Cells((c + 2) + 8, 9).value = dt.Columns.Item(c).Table.Rows.Item(0).ItemArray(c)
                Next c
                worksheet.Cells(27, 9).value = dt.Columns.Item(15).Table.Rows.Item(0).ItemArray(15)
                worksheet.Cells(34, 9).value = dt.Columns.Item(16).Table.Rows.Item(0).ItemArray(16)
                worksheet.Cells(35, 9).value = dt.Columns.Item(17).Table.Rows.Item(0).ItemArray(17)
                worksheet.Cells(36, 9).value = dt.Columns.Item(18).Table.Rows.Item(0).ItemArray(18)
                worksheet.Cells(39, 9).value = dt.Columns.Item(19).Table.Rows.Item(0).ItemArray(19)

                worksheet.Cells(42, 9).value = dt.Columns.Item(20).Table.Rows.Item(0).ItemArray(20)
                worksheet.Cells(43, 9).value = dt.Columns.Item(21).Table.Rows.Item(0).ItemArray(21)
                worksheet.Cells(46, 9).value = dt.Columns.Item(22).Table.Rows.Item(0).ItemArray(22)
                worksheet.Cells(47, 9).value = dt.Columns.Item(23).Table.Rows.Item(0).ItemArray(23)
                worksheet.Cells(48, 9).value = dt.Columns.Item(24).Table.Rows.Item(0).ItemArray(24)
                worksheet.Cells(49, 9).value = dt.Columns.Item(25).Table.Rows.Item(0).ItemArray(25)

                worksheet.Cells(52, 9).value = dt.Columns.Item(26).Table.Rows.Item(0).ItemArray(26)
                worksheet.Cells(53, 9).value = dt.Columns.Item(27).Table.Rows.Item(0).ItemArray(27)
                worksheet.Cells(54, 9).value = dt.Columns.Item(28).Table.Rows.Item(0).ItemArray(28)
                worksheet.Cells(55, 9).value = dt.Columns.Item(29).Table.Rows.Item(0).ItemArray(29)
                worksheet.Cells(56, 9).value = dt.Columns.Item(30).Table.Rows.Item(0).ItemArray(30)
                worksheet.Cells(57, 9).value = dt.Columns.Item(31).Table.Rows.Item(0).ItemArray(31)
                worksheet.Cells(58, 9).value = dt.Columns.Item(32).Table.Rows.Item(0).ItemArray(32)
                worksheet.Cells(59, 9).value = dt.Columns.Item(33).Table.Rows.Item(0).ItemArray(33)
                worksheet.Cells(60, 9).value = dt.Columns.Item(34).Table.Rows.Item(0).ItemArray(34)

                worksheet.Cells(63, 9).value = dt.Columns.Item(35).Table.Rows.Item(0).ItemArray(35)
                worksheet.Cells(64, 9).value = dt.Columns.Item(36).Table.Rows.Item(0).ItemArray(36)

                worksheet.Cells(67, 9).value = dt.Columns.Item(37).Table.Rows.Item(0).ItemArray(37)
                worksheet.Cells(68, 9).value = dt.Columns.Item(38).Table.Rows.Item(0).ItemArray(38)

                worksheet.Cells(71, 9).value = dt.Columns.Item(39).Table.Rows.Item(0).ItemArray(39)
                worksheet.Cells(72, 9).value = dt.Columns.Item(40).Table.Rows.Item(0).ItemArray(40)
                worksheet.Cells(73, 9).value = dt.Columns.Item(41).Table.Rows.Item(0).ItemArray(41)
                worksheet.Cells(74, 9).value = dt.Columns.Item(42).Table.Rows.Item(0).ItemArray(42)
                worksheet.Cells(75, 9).value = dt.Columns.Item(43).Table.Rows.Item(0).ItemArray(43)
                worksheet.Cells(76, 9).value = dt.Columns.Item(44).Table.Rows.Item(0).ItemArray(44)
                worksheet.Cells(77, 9).value = dt.Columns.Item(45).Table.Rows.Item(0).ItemArray(45)
                worksheet.Cells(78, 9).value = dt.Columns.Item(46).Table.Rows.Item(0).ItemArray(46)
                worksheet.Cells(79, 9).value = dt.Columns.Item(47).Table.Rows.Item(0).ItemArray(47)
                worksheet.Cells(80, 9).value = dt.Columns.Item(48).Table.Rows.Item(0).ItemArray(48)
                worksheet.Cells(81, 9).value = dt.Columns.Item(49).Table.Rows.Item(0).ItemArray(49)
                worksheet.Cells(82, 9).value = dt.Columns.Item(50).Table.Rows.Item(0).ItemArray(50)
                worksheet.Cells(83, 9).value = dt.Columns.Item(51).Table.Rows.Item(0).ItemArray(51)
                worksheet.Cells(84, 9).value = dt.Columns.Item(52).Table.Rows.Item(0).ItemArray(52)


                worksheet.Cells(87, 9).value = dt.Columns.Item(53).Table.Rows.Item(0).ItemArray(53)
                worksheet.Cells(88, 9).value = dt.Columns.Item(54).Table.Rows.Item(0).ItemArray(54)
                worksheet.Cells(89, 9).value = dt.Columns.Item(55).Table.Rows.Item(0).ItemArray(55)
                worksheet.Cells(90, 9).value = dt.Columns.Item(56).Table.Rows.Item(0).ItemArray(56)
                worksheet.Cells(91, 9).value = dt.Columns.Item(57).Table.Rows.Item(0).ItemArray(57)
                worksheet.Cells(92, 9).value = dt.Columns.Item(58).Table.Rows.Item(0).ItemArray(58)
                worksheet.Cells(93, 9).value = dt.Columns.Item(59).Table.Rows.Item(0).ItemArray(59)

                worksheet.Cells(96, 9).value = dt.Columns.Item(60).Table.Rows.Item(0).ItemArray(60)
                worksheet.Cells(97, 9).value = dt.Columns.Item(61).Table.Rows.Item(0).ItemArray(61)


                worksheet.Cells(100, 9).value = dt.Columns.Item(62).Table.Rows.Item(0).ItemArray(62)
                worksheet.Cells(101, 9).value = dt.Columns.Item(63).Table.Rows.Item(0).ItemArray(63)

                worksheet.Cells(104, 9).value = dt.Columns.Item(64).Table.Rows.Item(0).ItemArray(64)

                worksheet.Cells(107, 9).value = dt.Columns.Item(65).Table.Rows.Item(0).ItemArray(65)
                worksheet.Cells(108, 9).value = dt.Columns.Item(66).Table.Rows.Item(0).ItemArray(66)
                worksheet.Cells(109, 9).value = dt.Columns.Item(67).Table.Rows.Item(0).ItemArray(67)
                worksheet.Cells(110, 9).value = dt.Columns.Item(68).Table.Rows.Item(0).ItemArray(68)
                worksheet.Cells(111, 9).value = dt.Columns.Item(69).Table.Rows.Item(0).ItemArray(69)
                worksheet.Cells(112, 9).value = dt.Columns.Item(70).Table.Rows.Item(0).ItemArray(70)

                worksheet.Cells(121, 9).value = dt.Columns.Item(71).Table.Rows.Item(0).ItemArray(71)
                worksheet.Cells(122, 9).value = dt.Columns.Item(72).Table.Rows.Item(0).ItemArray(72)

                worksheet.Cells(128, 9).value = dt.Columns.Item(73).Table.Rows.Item(0).ItemArray(73)
                worksheet.Cells(129, 9).value = dt.Columns.Item(74).Table.Rows.Item(0).ItemArray(74)















                worksheet.Cells.WrapText = True
                xlsApp.DisplayAlerts = False
                If File.Exists(FileName) Then File.Delete(FileName)
                Application.DoEvents()
                xlsApp.Workbooks(1).SaveAs(FileName)
                Application.DoEvents()
                xlsApp.Quit()
                xlsApp = Nothing
                worksheet = Nothing
                Application.DoEvents()

                'workbook.Close()
            End If
        Catch ex As Exception
            MsgBox(ex.Message)
            OKFLAG = False
        End Try
        If OKFLAG = True Then
            MsgBox("הדוח נוצר בהצלח")
        End If
    End Sub
    Public Function GetDataTable(ByVal cmdStr As String, ByVal SQLConnection As String) As DataTable
        Dim conn As SqlConnection = New SqlConnection(SQLConnection)
        Dim sqlCmd As SqlCommand = New SqlCommand(cmdStr, conn)
        sqlCmd.CommandTimeout = 720000
        Dim da As SqlDataAdapter = New SqlDataAdapter
        conn.Open()
        da.SelectCommand = sqlCmd
        Dim dt As DataTable = New DataTable
        da.Fill(dt)
        conn.Close()
        Return dt
    End Function
    Public Sub ExecuteQuery(ByVal cmdStr As String, ByVal conStr As String)
        Dim conn As New SqlConnection(conStr)
        Dim SQLCmd As SqlCommand
        Try
            conn.Open()
            SQLCmd = New SqlCommand(cmdStr, conn)
            SQLCmd.CommandText = cmdStr
            SQLCmd.CommandTimeout = 720000
            SQLCmd.ExecuteNonQuery()
        Catch ex As Exception
            MsgBox("PROBLER IS:" + ex.Message)
            OKFLAG = False
        End Try

        conn.Close()
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        End
    End Sub



    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        TextBox1.ResetText()
    End Sub


End Class
