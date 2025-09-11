Attribute VB_Name = "Module3"
Option Explicit

Public Sub 同じドメインの行を表示して色付け()
Attribute 同じドメインの行を表示して色付け.VB_ProcData.VB_Invoke_Func = " \n14"

    Dim LColumn As Integer
    Dim IdColumn As Integer
    Dim CheckColumn As Integer
    Dim ReasonColumn As Integer
    Dim MailColumn As Integer
    Dim KeitaiColumn As Integer
    Dim CheckRng As Range
    Dim ReasonRng As Range
    Dim A As String
    Dim cell As Range
    Dim LRow As Long
    Dim VisibleRow As Long
    Dim j As Integer
    Dim i As Long
    Dim c As Range
    Dim Domain As String
    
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
    
    '最終列を取得
    LColumn = Cells(1, Columns.Count).End(xlToLeft).Column
    
    '会員IDの列とチェック列を定義
    For j = 1 To LColumn
        If Cells(1, j).Value = "会員ID" Then
            IdColumn = j
        ElseIf Cells(1, j).Value = "メールアドレス" Then
            MailColumn = j
        ElseIf Cells(1, j).Value = "携帯端末アドレス" Then
            KeitaiColumn = j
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
    If MailColumn = 0 Then A = A & "「メールアドレス列」"
    If KeitaiColumn = 0 Then A = A & "「携帯端末アドレス列」"
    If CheckColumn = 0 Then A = A & "「除外FLG列」"
    If ReasonColumn = 0 Then A = A & "「除外理由列」"
    
    If A <> "" Then
        MsgBox A & "が見つけられません。" & vbLf & "正しいシートですか？"
        Exit Sub
    End If

    '文字の色を抜く
    ActiveSheet.Cells.Font.ColorIndex = xlAutomatic
     
    '最終行を定義
    LRow = Cells(1, IdColumn).End(xlDown).Row
    
    '選択セルチェック
    If Selection.Cells.Count > 1 Then
        MsgBox "セルは1つだけ選択してください"
        Exit Sub
    End If
    
    If Selection.Column <> MailColumn And Selection.Column <> KeitaiColumn Then
        MsgBox "メールアドレス列または携帯端末アドレス列のセルを選択してください"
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
    
    'ドメイン部分を取得
    Domain = Mid(Selection.Value, InStr(Selection.Value, "@"))
    If Domain = "" Then
        MsgBox "有効なメールアドレスを選択してください。"
    ElseIf Domain = "@yahoo.co.jp" Or Domain = "@icloud.com" Or Domain = "@gmail.com" Or Domain = "@ezweb.ne.jp" Or Domain = "@softbank.ne.jp" Or Domain = "@docomo.ne.jp" Then
        MsgBox "そのドメインは対象外です。"
        Exit Sub
    End If
    
    'ドメインでフィルター
    ActiveCell.CurrentRegion.AutoFilter field:=Selection.Column, Criteria1:="*" & Domain
        
    'フィルターされた数が5以上あれば、除外列に値を入力
    If ActiveSheet.AutoFilterMode Then
        VisibleRow = ActiveSheet.AutoFilter.Range.Columns(1).SpecialCells(xlCellTypeVisible).Count - 1
    End If
    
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
                cell.Value = "同じドメイン"
            End If
        Next cell
    End If
    
End Sub


Public Sub 別のアドレス列でフィルター()
    Dim LColumn As Integer
    Dim IdColumn As Integer
    Dim CheckColumn As Integer
    Dim ReasonColumn As Integer
    Dim MailColumn As Integer
    Dim KeitaiColumn As Integer
    Dim CheckRng As Range
    Dim ReasonRng As Range
    Dim A As String
    Dim cell As Range
    Dim LRow As Long
    Dim VisibleRow As Long
    Dim j As Integer
    Dim i As Long
    Dim c As Range
    Dim Domain As String
    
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
    
    '最終列を取得
    LColumn = Cells(1, Columns.Count).End(xlToLeft).Column
    
    '会員IDの列とチェック列を定義
    For j = 1 To LColumn
        If Cells(1, j).Value = "会員ID" Then
            IdColumn = j
        ElseIf Cells(1, j).Value = "メールアドレス" Then
            MailColumn = j
        ElseIf Cells(1, j).Value = "携帯端末アドレス" Then
            KeitaiColumn = j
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
    If MailColumn = 0 Then A = A & "「メールアドレス列」"
    If KeitaiColumn = 0 Then A = A & "「携帯端末アドレス列」"
    If CheckColumn = 0 Then A = A & "「除外FLG列」"
    If ReasonColumn = 0 Then A = A & "「除外理由列」"
    
    If A <> "" Then
        MsgBox A & "が見つけられません。" & vbLf & "正しいシートですか？"
        Exit Sub
    End If
    
    '選択セルチェック
    If Selection.Cells.Count > 1 Then
        MsgBox "セルは1つだけ選択してください"
        Exit Sub
    End If
    
    If Selection.Column <> MailColumn And Selection.Column <> KeitaiColumn Then
        MsgBox "メールアドレス列または携帯端末アドレス列のセルを選択してください"
        Exit Sub
    End If
    
    If Selection.Value = "" Then
        MsgBox "空白セルは対象外です"
        Exit Sub
    End If
    
    'ドメイン部分を取得
    Domain = Mid(Selection.Value, InStr(Selection.Value, "@"))
    If Domain = "" Then
        MsgBox "有効なメールアドレスを選択してください。"
    ElseIf Domain = "@yahoo.co.jp" Or Domain = "@icloud.com" Or Domain = "@gmail.com" Or Domain = "@ezweb.ne.jp" Or Domain = "@softbank.ne.jp" Or Domain = "@docomo.ne.jp" Then
        MsgBox "そのドメインは対象外です。"
        Exit Sub
    End If
    
    'ドメインでフィルター
    If ActiveSheet.AutoFilterMode Then
        ActiveSheet.AutoFilterMode = False
    End If
    
    If Selection.Column = MailColumn Then
        ActiveCell.CurrentRegion.AutoFilter field:=KeitaiColumn, Criteria1:="*" & Domain
    ElseIf Selection.Column = KeitaiColumn Then
        ActiveCell.CurrentRegion.AutoFilter field:=MailColumn, Criteria1:="*" & Domain
    End If
    
    '最終行を定義
    LRow = Cells(1, IdColumn).End(xlDown).Row
    
    'フィルターされた数が5以上あれば、除外列に値を入力
    If ActiveSheet.AutoFilterMode Then
        VisibleRow = ActiveSheet.AutoFilter.Range.Columns(1).SpecialCells(xlCellTypeVisible).Count - 1
    End If
    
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
                cell.Value = "同じドメイン"
            End If
        Next cell
    End If

End Sub
