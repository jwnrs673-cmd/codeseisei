Attribute VB_Name = "Mod_Y加工手順2"
Option Explicit

'====================================================================
' 前期Y1~Y5シートを加工し、Y1-5まとめ・用途中・最終集計まで作成する。
'
' 旧コード2(Y加工手順2)はY5~Y1それぞれへの列追加処理、
' Y5~Y1それぞれの不要行削除処理、今期/前期1~5の用途中挿入処理を
' 5~10回そのまま書き並べていたため冗長で肥大化していた。
' (この時点ではまだ「プロシージャが大きすぎます」エラーは
'  出ていなかったが、コード1と統合すると発生しうるため、
'  同じ考え方で共通化しておく)
'
' 処理内容は全シートで完全に同一(シート名だけが違う)ため、
' 共通処理をPrivate Subにまとめ、シート名を渡して繰り返し呼び出す
' 形に変更した。実行結果・作業内容は元のコードと完全に同じになる。
'====================================================================

Sub Y加工手順2()

    Application.DisplayAlerts = False

    Sheets("前期Y5").Select
    ActiveSheet.Name = "Y5"
    Sheets("前期Y4").Select
    ActiveSheet.Name = "Y4"
    Sheets("前期Y3").Select
    ActiveSheet.Name = "Y3"
    Sheets("前期Y2").Select
    ActiveSheet.Name = "Y2"
    Sheets("前期Y1").Select
    ActiveSheet.Name = "Y1"

    Call Y加工_用途中列追加("Y5")
    Call Y加工_用途中列追加("Y4")
    Call Y加工_用途中列追加("Y3")
    Call Y加工_用途中列追加("Y2")
    Call Y加工_用途中列追加("Y1")

' Y複製
    Sheets(Array("Y5", "Y4", "Y3", "Y2", "Y1")).Select
    Sheets("Y1").Activate
    Sheets(Array("Y5", "Y4", "Y3", "Y2", "Y1")).Copy Before:=Sheets(1)

    Call Y加工_削除処理("Y5")
    Call Y加工_削除処理("Y4", "Y5 (2)")
    Call Y加工_削除処理("Y3", "Y5 (2)")
    Call Y加工_削除処理("Y2", "Y5 (2)")
    Call Y加工_削除処理("Y1", "Y5 (2)")

    Sheets("Y5 (2)").Select
    ActiveSheet.Name = "Y1-5まとめ"

'ピボ前(用途中の一覧を作るための中間ピボット)
    Sheets("Y1-5まとめ").Select
    Sheets("Y1-5まとめ").Copy Before:=Sheets(1)

    Sheets("Y1-5まとめ (2)").Select
    Rows("1:4").Select
    Range("A4").Activate
    Selection.Delete Shift:=xlUp
    Range("A1").Select

    Sheets("Y1-5まとめ").Select
    ActiveWindow.SelectedSheets.Delete
    Sheets("Y1-5まとめ (2)").Select

'元データの指定
    Dim 元データピボ前 As Range
    Set 元データピボ前 = Sheets("Y1-5まとめ (2)").Range("A1").CurrentRegion

    'ピボットテーブルを作る場所を指定
    Dim ピボット作るシートピボ前 As Worksheet
    Set ピボット作るシートピボ前 = Sheets.Add

    'ピボットキャッシュを作成する
    Dim ピボットキャッシュピボ前 As PivotCache
    Set ピボットキャッシュピボ前 = ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=元データピボ前)

    'ピボットテーブルを作成する
    Dim ピボットテーブルピボ前 As PivotTable
    Set ピボットテーブルピボ前 = ピボットキャッシュピボ前.CreatePivotTable(ピボット作るシートピボ前.Range("A4"))

    'ピボットテーブルのフィールドにセットする
    With ピボットテーブルピボ前

        .PivotFields("用途中").Orientation = xlRowField
        .PivotFields("用途中分類コード：用途中分類名称").Orientation = xlRowField
        .PivotFields("K番").Orientation = xlRowField

    End With


    '従来のピボットレイアウトにする


    Dim pvtピボ前 As PivotTable
    Set pvtピボ前 = ActiveSheet.PivotTables(1)
    With pvtピボ前
        .InGridDropZones = True 'グリッド内でフィールドのドラッグを可能にするプロパティ
        .RowAxisLayout xlTabularRow  '表形式にするメソッド
    End With



    '小計を削除する


    Dim pivfldピボ前 As PivotField
    On Error Resume Next
    For Each pivfldピボ前 In ActiveSheet.PivotTables(1).PivotFields
        pivfldピボ前.Subtotals(1) = True
        pivfldピボ前.Subtotals(1) = False
    Next
    On Error GoTo 0

'用途中シートの作成
    ActiveSheet.Name = "用途中"

    Cells.Select
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Range("A7").Select
    Selection.End(xlDown).Select
    Application.CutCopyMode = False
    Selection.ClearContents
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    ActiveWindow.SmallScroll Down:=-4
    Columns("A:B").Select
    Selection.Copy
    Selection.Insert Shift:=xlToRight

    Call Y加工_用途中挿入(1, 20) '今期1
    Call Y加工_用途中挿入(1, 21) '前期1
    Call Y加工_用途中挿入(2, 20) '今期2
    Call Y加工_用途中挿入(2, 21) '前期2
    Call Y加工_用途中挿入(3, 20) '今期3
    Call Y加工_用途中挿入(3, 21) '前期3
    Call Y加工_用途中挿入(4, 20) '今期4
    Call Y加工_用途中挿入(4, 21) '前期4
    Call Y加工_用途中挿入(5, 20) '今期5
    Call Y加工_用途中挿入(5, 21) '前期5

'最後のピボ(週・年・用途中・K番などで最終集計)
    Sheets("Y1-5まとめ (2)").Select

'元データの指定
    Dim 元データ最終 As Range
    Set 元データ最終 = Sheets("Y1-5まとめ (2)").Range("A1").CurrentRegion

    'ピボットテーブルを作る場所を指定
    Dim ピボット作るシート最終 As Worksheet
    Set ピボット作るシート最終 = Sheets.Add

    'ピボットキャッシュを作成する
    Dim ピボットキャッシュ最終 As PivotCache
    Set ピボットキャッシュ最終 = ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=元データ最終)

    'ピボットテーブルを作成する
    Dim ピボットテーブル最終 As PivotTable
    Set ピボットテーブル最終 = ピボットキャッシュ最終.CreatePivotTable(ピボット作るシート最終.Range("A4"))

    'ピボットテーブルのフィールドにセットする
    With ピボットテーブル最終

        .PivotFields("週").Orientation = xlRowField
        .PivotFields("年").Orientation = xlRowField
        .PivotFields("用途中").Orientation = xlRowField
        .PivotFields("K番").Orientation = xlRowField
        .PivotFields("用途中分類コード：用途中分類名称").Orientation = xlRowField
        .PivotFields("店舗コード").Orientation = xlColumnField
        .PivotFields("合計 / 売上金額").Orientation = xlDataField
        .PivotFields("合計 / 差益金額").Orientation = xlDataField

    End With


    '従来のピボットレイアウトにする


    Dim pvt最終 As PivotTable
    Set pvt最終 = ActiveSheet.PivotTables(1)
    With pvt最終
        .InGridDropZones = True 'グリッド内でフィールドのドラッグを可能にするプロパティ
        .RowAxisLayout xlTabularRow  '表形式にするメソッド
    End With


    '小計を削除する


    Dim pivfld最終 As PivotField
    On Error Resume Next
    For Each pivfld最終 In ActiveSheet.PivotTables(1).PivotFields
        pivfld最終.Subtotals(1) = True
        pivfld最終.Subtotals(1) = False
    Next
    On Error GoTo 0



    '値を行へ移動


    With ピボットテーブル最終.DataPivotField
        .Orientation = xlRowField
        .Position = 1
    End With



    Cells.Select
    Application.CutCopyMode = False
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Columns("A:C").Select
    Application.CutCopyMode = False
    Selection.Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    Range("D5:F5").Select
    Range("F5").Activate
    Selection.Copy
    Range("A5").Select
    ActiveSheet.Paste
    Range("A6").Select
    Application.CutCopyMode = False
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=IF(RC[3]="""",R[-1]C,RC[3])"
    Range("A6").Select
    Selection.Copy
    Range("B6").Select
    ActiveSheet.Paste
    Range("C6").Select
    ActiveSheet.Paste
    Range("A6:C6").Select
    Range("C6").Activate
    Application.CutCopyMode = False
    Selection.Copy
    Range("I6").Select
    Selection.End(xlDown).Select
    Selection.End(xlToLeft).Select
    Selection.End(xlToLeft).Select
    Range(Selection, Selection.End(xlUp)).Select
    ActiveSheet.Paste
    Columns("A:C").Select
    Range("A731").Activate
    Application.CutCopyMode = False
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Columns("D:F").Select
    Application.CutCopyMode = False
    Selection.Delete Shift:=xlToLeft
    Rows("5:5").Select
    Selection.Copy
    Rows("4:4").Select
    ActiveSheet.Paste
    Range("A4:F4").Select
    Application.CutCopyMode = False
    Selection.ClearContents
    Range("G4").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=R[1]C-7000"
    Range("G4").Select
    Selection.Copy
    Range(Selection, Selection.End(xlToRight)).Select
    ActiveSheet.Paste
    Selection.End(xlToLeft).Select
    Selection.End(xlToLeft).Select
    Selection.End(xlUp).Select

'そーと

    Rows("5:5").Select
    Selection.AutoFilter

    With ActiveSheet
        .Range("A5").Sort key1:=.Range("B5"), order1:=xlAscending, Header:=xlYes
    End With

    ActiveSheet.Range("$A$5").AutoFilter Field:=5, Criteria1:="(空白)"
    Rows("6:6").Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.Delete Shift:=xlUp

    ActiveSheet.ShowAllData

End Sub


Private Sub Y加工_用途中列追加(ByVal シート名 As String)

    Sheets(シート名).Select

    Columns("C:C").Select
    Selection.Copy
    Selection.Insert Shift:=xlToRight
    Range("C5").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "用途中"
    Range("C6").Select
    ActiveCell.FormulaR1C1 = "=MID(RC[1],1,FIND(""："",RC[1])-1)*1"
    Range("C6").Select
    Selection.Copy
    Range(Selection, Selection.End(xlDown)).Select
    ActiveSheet.Paste

    Columns("C:C").Select
    Application.CutCopyMode = False
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

    Columns("E:H").Select
    Selection.Copy
    Columns("I:I").Select
    Selection.Insert Shift:=xlToRight
    Range("I5").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "県"
    ActiveCell.Characters(1, 1).PhoneticCharacters = "ケン"
    Range("J5").Select
    ActiveCell.FormulaR1C1 = "広域"
    ActiveCell.Characters(1, 2).PhoneticCharacters = "コウイキ"
    Range("K5").Select
    ActiveCell.FormulaR1C1 = "＆"
    Range("L5").Select
    ActiveCell.FormulaR1C1 = "季節削除"
    ActiveCell.Characters(1, 2).PhoneticCharacters = "キセツ"
    ActiveCell.Characters(3, 2).PhoneticCharacters = "サクジョ"
    Range("I6").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=VLOOKUP(RC[-3],月次推移表!C3:C5,3,0)"
    Range("J6").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=VLOOKUP(RC[-1],月次推移表引継書!C22:C23,2,0)"
    Range("K6").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=RC[-8]&RC[-1]"
    Range("L6").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=VLOOKUP(RC[-1],月次推移表引継書!C2:C19,手順書!R2C2,0)"
    Range("I6:L6").Select
    Selection.Copy
    Range(Selection, Selection.End(xlDown)).Select
    ActiveSheet.Paste
    Columns("I:L").Select
    Application.CutCopyMode = False
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

End Sub


Private Sub Y加工_削除処理(ByVal シート名 As String, Optional ByVal マージ先 As String = "")

    Sheets(シート名 & " (2)").Select

    Rows("5:5").Select
    Selection.AutoFilter
    Rows("6:8").Select
    Selection.Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
    Range("A9:A11").Select
    Selection.Copy
    Range("A6").Select
    ActiveSheet.Paste
    Sheets("手順書").Select
    Range("A16:A18").Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets(シート名 & " (2)").Select
    Range("L6").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

    ActiveSheet.Range("$A$1").AutoFilter Field:=12, Criteria1:="0"
    Rows("6:6").Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.Delete Shift:=xlUp

    ActiveSheet.Range("$A$1").AutoFilter Field:=12, Criteria1:="#VALUE!"
    Rows("7:7").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Delete Shift:=xlUp

    ActiveSheet.Range("$A$1").AutoFilter Field:=12, Criteria1:="#N/A"
    Rows("6:6").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Delete Shift:=xlUp
    ActiveSheet.ShowAllData
    Range("A6").Select

    If マージ先 <> "" Then

        Rows("6:6").Select
        Range(Selection, Selection.End(xlDown)).Select
        Selection.Copy
        Sheets(マージ先).Select
        Rows("6:6").Select
        Selection.Insert Shift:=xlDown

        Sheets(シート名 & " (2)").Select
        ActiveWindow.SelectedSheets.Delete

    End If

End Sub


Private Sub Y加工_用途中挿入(ByVal 値 As Long, ByVal 手順書行 As Long)

    Range("A6").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = CStr(値)
    Range("A6").Select
    Selection.Copy
    Range(Selection, Selection.End(xlDown)).Select
    ActiveSheet.Paste
    Range("B6").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=手順書!R" & 手順書行 & "C1"
    Range("B6").Select
    Selection.Copy
    Range(Selection, Selection.End(xlDown)).Select
    ActiveSheet.Paste
    Columns("B:B").Select
    Application.CutCopyMode = False
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Rows("6:6").Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("Y1-5まとめ (2)").Select
    Rows("2:2").Select
    Selection.Insert Shift:=xlDown

    Sheets("用途中").Select

End Sub
