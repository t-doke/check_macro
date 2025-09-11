Attribute VB_Name = "Module2"
Option Explicit

Public Sub 同じ値の行を表示()
Attribute 同じ値の行を表示.VB_ProcData.VB_Invoke_Func = "i\n14"

    Dim LColumn As Integer
    Dim IdColumn As Integer
    Dim CheckColumn As Integer
    Dim ReasonColumn As Integer
    Dim CheckRng As Range
    Dim ReasonRng As Range
    Dim A As String
    Dim cell As Range
    Dim LRow As Long
    Dim VisibleRow As Long
    Dim SelKinds As String
    Dim j As Integer
    Dim i As Long

    '表がなければ終了
    If Application.WorksheetFunction.CountA(ActiveSheet.Cells) = 0 Then
        MsgBox "表をペーストしてください"
        Exit Sub
    End If
    
    '１行目を選択していたら終了
    If Selection.Row = 1 Then
        MsgBox "1行目は選択できません。"
        Exit Sub
    End If
    
    '最終列を定義
    LColumn = Range("A1").End(xlToRight).Column
    
    '会員IDの列とチェック列を定義
    For j = 1 To LColumn
        If Cells(1, j).Value = "会員ID" Then
            IdColumn = j
        ElseIf Cells(1, j).Value = "■除外FLG" Then
            CheckColumn = j
        ElseIf Cells(1, j).Value = "■除外理由" Then
            ReasonColumn = j
            Exit For
        End If
    Next j
    
    '会員IDの列がなければ終了
    A = ""
    If IdColumn = 0 Then A = A & "「会員ID列」"
    If CheckColumn = 0 Then A = A & "「除外FLG列」"
    If ReasonColumn = 0 Then A = A & "「除外理由列」"
    
    If A <> "" Then
        MsgBox A & "が見つけられません。" & vbLf & "正しいシートですか？"
        Exit Sub
    End If
     
    '最終行を定義
    LRow = Cells(1, IdColumn).End(xlDown).Row
    
    ' 選択セルを取得
    If Selection.Cells.Count > 1 Then
        MsgBox "セルは1つだけ選択してください"
        Exit Sub
    End If
    
    If Selection.Value = "" Then
        MsgBox "空白セルは対象外です"
        Exit Sub
    End If

    '目印をつける
    Range(Cells(2, CheckColumn), Cells(LRow, CheckColumn)).Interior.ColorIndex = xlNone
    Cells(Selection.Row, CheckColumn).Interior.ColorIndex = 3
    Range(Cells(2, IdColumn), Cells(LRow, IdColumn)).Interior.ColorIndex = xlNone
    Cells(Selection.Row, IdColumn).Interior.ColorIndex = 3
        
    ' 選択した値でフィルター
    ActiveCell.CurrentRegion.AutoFilter field:=Selection.Column, Criteria1:=Selection.Value
    
    'フィルターされた数が5以上あれば、除外列に値を入力
    If ActiveSheet.AutoFilterMode Then
        VisibleRow = ActiveSheet.AutoFilter.Range.Columns(1).SpecialCells(xlCellTypeVisible).Count - 1
    End If
    
    SelKinds = Cells(1, Selection.Column).Value
    Set CheckRng = Range(Cells(2, CheckColumn), Cells(LRow, CheckColumn))
    Set ReasonRng = Range(Cells(2, ReasonColumn), Cells(LRow, ReasonColumn))
    
    If VisibleRow >= 5 Then
        For Each cell In CheckRng.SpecialCells(xlCellTypeVisible)
            If cell.Value = "" Or cell.Value = "　" Then
                cell.Value = 9
            End If
        Next cell
        For Each cell In ReasonRng.SpecialCells(xlCellTypeVisible)
            If cell.Value = "" Or cell.Value = "　" Then
                cell.Value = "同じ" & SelKinds
            End If
        Next cell
    End If
        
End Sub
