Attribute VB_Name = "Module5"
Option Explicit

Public Sub 初期状態に戻す()
Attribute 初期状態に戻す.VB_ProcData.VB_Invoke_Func = " \n14"

    Dim LColumn As Integer
    
    '表がなければ終了
    If Application.WorksheetFunction.CountA(ActiveSheet.Cells) = 0 Then
        MsgBox "表をペーストしてください"
        Exit Sub
    End If

    'セルの色を抜く
    Cells.Interior.ColorIndex = xlNone
    
    '列幅を戻す
    ActiveSheet.Cells.EntireColumn.ColumnWidth = ActiveSheet.StandardWidth

    'ウィンドウ枠の固定をキャンセル
    Rows("1:1").Select
        ActiveWindow.FreezePanes = False
        
    'オートフィルターをキャンセル
    LColumn = Range("A1").End(xlToRight).Column
    
    If ActiveSheet.AutoFilterMode Then
        Range(Cells(1, 1), Cells(1, LColumn)).AutoFilter
    End If
    
    'ドロップダウンを消去
    Cells.Validation.Delete
    
    Range("A1").Select

End Sub
