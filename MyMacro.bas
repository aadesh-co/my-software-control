Attribute VB_Name = "Module1"
Sub Cross_Sheet()
Attribute Cross_Sheet.VB_ProcData.VB_Invoke_Func = "x\n14"

    Dim ws1 As Worksheet, ws2 As Worksheet
    Dim route1 As String, route2 As String, lockRoute As String
    Dim normals1() As String, reverses1() As String
    Dim normals2() As String, reverses2() As String
    Dim i As Long, j As Long, x As Long, y As Long
    Dim normal1Str As String, reverse1Str As String
    Dim normal2Str As String, reverse2Str As String
    Dim matchCount As Integer
    Dim n1 As Variant, r1 As Variant, n2 As Variant, r2 As Variant
    Dim isLocked As Boolean
    Dim lockRoutes() As String
    Dim lr As Variant
    Set ws1 = ThisWorkbook.Sheets("Sheet1")
    Set ws2 = ThisWorkbook.Sheets("Sheet2")
    For i = 2 To ws2.Cells(ws2.Rows.Count, 1).End(xlUp).Row
        route1 = ws2.Cells(i, 1).Value
        normal1Str = ""
        reverse1Str = ""
        lockRoute = ""
        For x = 2 To ws1.Cells(ws1.Rows.Count, 1).End(xlUp).Row
            If ws1.Cells(x, 1).Value = route1 Then
                normal1Str = ws1.Cells(x, 2).Value
                reverse1Str = ws1.Cells(x, 3).Value
                lockRoute = ws1.Cells(x, 4).Value
                Exit For
            End If
        Next x
        normals1 = Split(Replace(normal1Str, " ", ""), ",")
        reverses1 = Split(Replace(reverse1Str, " ", ""), ",")
        For j = 2 To ws2.Cells(1, ws2.Columns.Count).End(xlToLeft).Column
            route2 = ws2.Cells(1, j).Value
            If route1 <> route2 Then
                normal2Str = ""
                reverse2Str = ""
                For y = 2 To ws1.Cells(ws1.Rows.Count, 1).End(xlUp).Row
                    If ws1.Cells(y, 1).Value = route2 Then
                        normal2Str = ws1.Cells(y, 2).Value
                        reverse2Str = ws1.Cells(y, 3).Value
                        Exit For
                    End If
                Next y
                normals2 = Split(Replace(normal2Str, " ", ""), ",")
                reverses2 = Split(Replace(reverse2Str, " ", ""), ",")
                matchCount = 0
                For Each n1 In normals1
                    For Each r2 In reverses2
                        If n1 <> "" And r2 <> "" Then
                            If n1 = r2 Then matchCount = matchCount + 1
                        End If
                    Next r2
                Next n1
                For Each r1 In reverses1
                    For Each n2 In normals2
                        If r1 <> "" And n2 <> "" Then
                            If r1 = n2 Then matchCount = matchCount + 1
                        End If
                    Next n2
                Next r1
                isLocked = False
                If lockRoute <> "" Then
                    lockRoutes = Split(Replace(lockRoute, " ", ""), ",")
                    For Each lr In lockRoutes
                        If lr = route2 Then
                            isLocked = True
                            Exit For
                        End If
                    Next lr
                End If
                If isLocked Then
                        ws2.Cells(i, j).Value = "a"
                Else
                    If matchCount > 0 Then
                        ws2.Cells(i, j).Value = matchCount - 1
                    Else
                        ws2.Cells(i, j).Value = ""
                    End If
                End If
            Else
                ws2.Cells(i, j).Value = ""
            End If
        Next j
    Next i
    Dim lastRow As Long, lastCol As Long
    Dim header As String
    lastRow = ws2.Cells(ws2.Rows.Count, 1).End(xlUp).Row
    lastCol = ws2.Cells(1, ws2.Columns.Count).End(xlToLeft).Column
    For i = 2 To lastRow
        route1 = ws2.Cells(i, 1).Value
        If route1 <> "" Then
            For j = 2 To lastCol
                header = ws2.Cells(1, j).Value
                If header = route1 Then
                    ws2.Cells(i, j).Value = 0
                    Exit For
                End If
            Next j
        End If
    Next i
    MsgBox "Aadesh, conflict matrix processed successfully!", vbInformation

End Sub


