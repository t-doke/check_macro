Attribute VB_Name = "Module4"
Option Explicit

Public Sub フィルターオフ()
Attribute フィルターオフ.VB_ProcData.VB_Invoke_Func = "o\n14"
    
    Dim j As Integer
    Dim i As Long
    Dim LColumn As Integer
    Dim LRow As Long
    Dim IdColumn As Integer
    Dim CheckColumn As Integer
    Dim A As String
    Dim MarkRow As Long
    Dim FoundRed As Boolean

    '表がなければ終了
    If Application.WorksheetFunction.CountA(ActiveSheet.Cells) = 0 Then
        MsgBox "表をペーストしてください"
        Exit Sub
    End If

    If ActiveSheet.AutoFilterMode Then
        ActiveSheet.AutoFilterMode = False
    End If
    
    LColumn = Range("A1").End(xlToRight).Column
    
    For j = 1 To LColumn
        If Cells(1, j).Value = "会員ID" Then
            IdColumn = j
        ElseIf Cells(1, j).Value = "■除外FLG" Then
            CheckColumn = j
            Exit For
        End If
    Next j
    
    '会員IDの列がなければ終了
    A = ""
    If IdColumn = 0 Then A = A & "「会員ID列」"
    If CheckColumn = 0 Then A = A & "「除外FLG列」"
    
    If A <> "" Then
        MsgBox A & "が見つけられません。" & vbLf & "正しいシートですか？"
        Exit Sub
    End If
    
    LRow = Cells(1, IdColumn).End(xlDown).Row
    
    FoundRed = False
    
    For i = 2 To LRow
        If Cells(i, IdColumn).Interior.ColorIndex = 3 Then
            MarkRow = i
            FoundRed = True
            Exit For
        End If
    Next i
    
    If Not FoundRed Then
        MsgBox "目印がありません"
        Exit Sub
    Else
        Cells(2, CheckColumn).EntireColumn.Interior.ColorIndex = xlNone
        Cells(MarkRow, CheckColumn).Select
        Selection.Interior.ColorIndex = 3
    End If
    
    'オートフィルター
    Range(Cells(1, 1), Cells(1, LColumn)).AutoFilter
    
End Sub
