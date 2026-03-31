Attribute VB_Name = "Module2"
Sub 入力規則を設定する()
'外部ファイルの内容を入力規則としてリスト化

    Dim wbMaster As Workbook
    Dim wsMaster As Worksheet
    Dim wsTarget As Worksheet
    Dim listRange As Range
    Dim values As String
    Dim lastRow As Long
    Dim cell As Range
    Dim masterPath As String
    
    On Error GoTo ExitHandler
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    masterPath = ThisWorkbook.Path & "\Base.xlsx"
    
    ' マスタブックを非表示で開く
    Set wbMaster = Workbooks.Open(masterPath)
    wbMaster.Windows(1).Visible = False
    Set wsMaster = wbMaster.Sheets("Masterシート")
  
    
    ' リスト取得
    lastRow = wsMaster.Cells(wsMaster.Rows.Count, "A").End(xlUp).Row
    Set listRange = wsMaster.Range("N2:N" & lastRow)
    For Each cell In listRange
        If cell.Value <> "" Then values = values & cell.Value & ","
    Next cell
    values = Left(values, Len(values) - 1)
    
    
    
    ' 入力規則を設定
    Set wsTarget = ThisWorkbook.Sheets("Input") 'Inputシート
    With wsTarget.Range("C4:C1000").Validation '　Inputさせたい範囲
        .Delete
        .Add Type:=xlValidateList, Formula1:=values
        .IgnoreBlank = True
    .InCellDropdown = True
    .ShowError = False
    End With
    
          
    
    
     ' 入力規則を設定　こちらの方が速いため
    Set wsTarget = ThisWorkbook.Sheets("Input") 'Inputシート
    With wsTarget.Range("AB4:AF1000").Validation '担当者名
        .Delete
        .Add Type:=xlValidateList, Formula1:=values
        .IgnoreBlank = True
    .InCellDropdown = True
    .ShowError = False
    End With
      
        
    
ExitHandler:
    ' マスタを閉じる
    On Error Resume Next
    If Not wbMaster Is Nothing Then wbMaster.Close SaveChanges:=False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    
End Sub

