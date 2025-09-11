Attribute VB_Name = "Module1"
Option Explicit

Sub 初期準備()
Attribute 初期準備.VB_ProcData.VB_Invoke_Func = " \n14"

    Dim wb As Workbook
    Dim LColumn As Integer
    Dim LRow As Long
    Dim IdColumn As Integer
    Dim NameColumn As Integer
    Dim KanameiColumn As Integer
    Dim JushoColumn As Integer
    Dim MailColumn As Integer
    Dim KeitaiColumn As Integer
    Dim PasswordColumn As Integer
    Dim CheckColumn As Integer
    Dim ReasonColumn As Integer
    Dim SRange As Range
    Dim TargetRange As Range
    Dim Dict As Object
    Dim ColCells As Collection
    Dim Key As Variant, c As Variant
    Dim Domain As String
    Dim A As String
    Dim j As Integer
    Dim i As Long
    
    '表がなければ終了
    If Application.WorksheetFunction.CountA(ActiveSheet.Cells) = 0 Then
        MsgBox "表をペーストしてください"
        Exit Sub
    End If
    
    '最終列を定義
    LColumn = ActiveSheet.Range("A1").End(xlToRight).Column
    
    '列を定義
    j = 1
    Do While j <= LColumn
        If Cells(1, j).Value = "会員ID" Then
            IdColumn = j
        ElseIf Cells(1, j).Value = "メールアドレス" Then
            MailColumn = j
        ElseIf Cells(1, j).Value = "携帯端末アドレス" Then
            KeitaiColumn = j
        ElseIf Cells(1, j).Value = "氏名" Then
            NameColumn = j
        ElseIf Cells(1, j).Value = "カナ名" Then
            KanameiColumn = j
        '非表示させたい列
        ElseIf Cells(1, j).Value = "住所" Then
            JushoColumn = j
        '除外フラグと除外理由の挿入
        ElseIf Cells(1, j).Value = "パスワード" Then
            PasswordColumn = j
            If Cells(1, j + 1).Value <> "■除外FLG" Then
                Columns(j + 1).Insert
                Cells(1, j + 1).Value = "■除外FLG"
                LColumn = LColumn + 1
            End If
        ElseIf Cells(1, j).Value = "■除外FLG" Then
            CheckColumn = j
            If Cells(1, j + 1).Value <> "■除外理由" Then
                Columns(j + 1).Insert
                Cells(1, j + 1).Value = "■除外理由"
                LColumn = LColumn + 1
            End If
        ElseIf Cells(1, j).Value = "■除外理由" Then
            ReasonColumn = j
            Exit Do
        End If
        j = j + 1
    Loop
    
    '会員IDの列がなければ終了
    A = ""
    If IdColumn = 0 Then A = A & "「会員ID列」"
    If NameColumn = 0 Then A = A & "「氏名ID列」"
    If KanameiColumn = 0 Then A = A & "「カナ名列」"
    If JushoColumn = 0 Then A = A & "「住所列」"
    If MailColumn = 0 Then A = A & "「メールアドレス列」"
    If KeitaiColumn = 0 Then A = A & "「携帯端末アドレス列」"
    If PasswordColumn = 0 Then A = A & "「パスワード列」"
    
    If A <> "" Then
        MsgBox A & "が見つけられません。" & vbLf & "正しいシートですか？"
        Exit Sub
    End If
        
    'ウィンドウ枠の固定
    Rows("2:2").Select
    ActiveWindow.FreezePanes = True
        
    '最終行を定義
    LRow = Cells(1, IdColumn).End(xlDown).Row
    
    'オートフィルター
    If ActiveSheet.AutoFilterMode = False Then
        Range(Cells(1, 1), Cells(1, LColumn)).AutoFilter
    End If
    
    '会員IDの列を降順で並べ替え
    Range("A1").Sort key1:=Cells(1, IdColumn), order1:=xlDescending, Header:=xlYes
    
    '値被りを色付け
    '氏名列
    For j = NameColumn To KanameiColumn
        Set SRange = Range(Cells(2, j), Cells(LRow, j))
        
        Set Dict = CreateObject("scripting.dictionary")
        For Each TargetRange In SRange
            If TargetRange.Value <> "" And TargetRange.Interior.ColorIndex = xlNone Then
                If Not Dict.exists(TargetRange.Value) Then
                    Set ColCells = New Collection
                    ColCells.Add TargetRange
                    Dict.Add TargetRange.Value, ColCells
                Else
                    Dict(TargetRange.Value).Add TargetRange
                End If
            End If
        Next TargetRange
    
        For Each Key In Dict.keys
            If Dict(Key).Count >= 3 Then
                For Each c In Dict(Key)
                    c.Interior.Color = RGB(255, 255, 153)
                Next c
            End If
        Next Key
    Next j
    
    'パスワード列
    Set SRange = Range(Cells(2, PasswordColumn), Cells(LRow, PasswordColumn))
    
    Set Dict = CreateObject("scripting.dictionary")
    For Each TargetRange In SRange
        If TargetRange.Value <> "" And TargetRange.Interior.ColorIndex = xlNone Then
            If Not Dict.exists(TargetRange.Value) Then
                Set ColCells = New Collection
                ColCells.Add TargetRange
                Dict.Add TargetRange.Value, ColCells
            Else
                Dict(TargetRange.Value).Add TargetRange
            End If
        End If
    Next TargetRange

    For Each Key In Dict.keys
        If Dict(Key).Count >= 3 Then
            For Each c In Dict(Key)
                c.Interior.Color = RGB(255, 255, 153)
            Next c
        End If
    Next Key
   
    'yahoo,icloud,gmailを色付け
    For i = 2 To LRow
        If InStr(Cells(i, MailColumn), "yahoo") > 0 Then
            Cells(i, MailColumn).Interior.Color = RGB(144, 238, 144)
        ElseIf InStr(Cells(i, MailColumn), "icloud") > 0 Then
            Cells(i, MailColumn).Interior.Color = RGB(173, 216, 230)
        ElseIf InStr(Cells(i, MailColumn), "gmail") > 0 Then
            Cells(i, MailColumn).Interior.Color = RGB(255, 182, 193)
        End If
        If InStr(Cells(i, KeitaiColumn), "softbank") > 0 Then
            Cells(i, KeitaiColumn).Interior.Color = RGB(144, 238, 144)
        ElseIf InStr(Cells(i, KeitaiColumn), "ezweb") > 0 Then
            Cells(i, KeitaiColumn).Interior.Color = RGB(173, 216, 230)
        ElseIf InStr(Cells(i, KeitaiColumn), "docomo") > 0 Then
            Cells(i, KeitaiColumn).Interior.Color = RGB(255, 182, 193)
        End If
    Next i
    
    'ドメイン被りを色付け
    Set Dict = CreateObject("scripting.dictionary")
    For j = MailColumn To KeitaiColumn
        Set SRange = Range(Cells(2, j), Cells(LRow, j))

        For Each TargetRange In SRange
            If TargetRange.Value <> "" And InStr(TargetRange.Value, "@") > 0 And TargetRange.Interior.ColorIndex = xlNone Then
                Domain = Mid(TargetRange.Value, InStr(TargetRange.Value, "@"))
                If Not Dict.exists(Domain) Then
                    Set ColCells = New Collection
                    ColCells.Add TargetRange
                    Dict.Add Domain, ColCells
                Else
                    Dict(Domain).Add TargetRange
                End If
            End If
        Next TargetRange
    
        For Each Key In Dict.keys
            If Dict(Key).Count >= 3 Then
                For Each c In Dict(Key)
                    c.Interior.Color = RGB(255, 255, 153)
                Next c
            End If
        Next Key
    Next j
       
    'ドロップダウンを挿入
    '除外フラグ
    With Range(Cells(2, CheckColumn), Cells(LRow, CheckColumn))
        .Validation.Delete
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                        Operator:=xlBetween, Formula1:="　,9,5"
        .Validation.InCellDropdown = True
        
        '別の文字の入力を許す
        .Validation.IgnoreBlank = True
        .Validation.ShowError = False
    End With
    '除外理由
    With Range(Cells(2, ReasonColumn), Cells(LRow, ReasonColumn))
        .Validation.Delete
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                        Operator:=xlBetween, Formula1:="　,同じ氏名,同じドメイン,同じパスワード,"
        .Validation.InCellDropdown = True
        
        '別の文字の入力を許す
        .Validation.IgnoreBlank = True
        .Validation.ShowError = False
    End With
    
    '列幅をそろえて、住所列を非表示にする
    ActiveSheet.UsedRange.Columns.AutoFit
    Cells(2, JushoColumn).EntireColumn.Hidden = True
    
    'チェック列に移動
    Cells(2, CheckColumn).Select

End Sub
