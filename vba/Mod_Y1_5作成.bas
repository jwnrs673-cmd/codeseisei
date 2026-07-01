Attribute VB_Name = "Mod_Y1_5作成"
Option Explicit

'====================================================================
' 前期/今期それぞれ5週分のCSVを取り込み、前期Y1~Y5シートを作成する。
'
' 旧コード1(Y1_5作成)は10週分の処理を1つのプロシージャに
' そのまま10回書き並べていたため、コンパイル後のサイズが
' VBAの1プロシージャあたりの上限(約64KB)を超えて
' 「プロシージャが大きすぎます」エラーになっていた。
'
' 処理内容自体は全週で完全に同一(シート名だけが違う)ため、
' 共通処理をY1_5_週次処理にまとめ、10回呼び出す形に変更した。
' 実行結果・作業内容は元のコードと完全に同じになる。
'====================================================================

Sub Y1_5作成()

    Application.DisplayAlerts = False

    Dim a
    a = ThisWorkbook.Path

    '前期1~5週目 → 前期Y1~Y5
    Call Y1_5_週次処理(a, "前期1週目", "前期Y1")
    Call Y1_5_週次処理(a, "前期2週目", "前期Y2")
    Call Y1_5_週次処理(a, "前期3週目", "前期Y3")
    Call Y1_5_週次処理(a, "前期4週目", "前期Y4")
    Call Y1_5_週次処理(a, "前期5週目", "前期Y5")

    '今期1~5週目 → 今期Y1~Y5を作成後、対応する前期Y1~Y5へ合算
    Call Y1_5_週次処理(a, "今期1週目", "今期Y1", "前期Y1")
    Call Y1_5_週次処理(a, "今期2週目", "今期Y2", "前期Y2")
    Call Y1_5_週次処理(a, "今期3週目", "今期Y3", "前期Y3")
    Call Y1_5_週次処理(a, "今期4週目", "今期Y4", "前期Y4")
    Call Y1_5_週次処理(a, "今期5週目", "今期Y5", "前期Y5")

End Sub

Private Sub Y1_5_週次処理(ByVal フォルダパス As String, ByVal 一時シート名 As String, ByVal 出力シート名 As String, Optional ByVal マージ先シート名 As String = "")

    Workbooks.Open Filename:=フォルダパス & "/" & 一時シート名 & ".csv"

    Sheets(一時シート名).Select
    Sheets(一時シート名).Move Before:=Workbooks("Y1-5作成ファイル.xlsm").Sheets(1)

'*****確認

    Range("A1") = "対象期間"
    Range("B1") = "店舗コード"
    Range("C1") = "店舗名称"
    Range("D1") = "K番：K番名称"
    Range("E1") = "用途グループコード：用途グループ名称"
    Range("F1") = "用途中分類コード：用途中分類名称"
    Range("G1") = "用途コード：用途名称"
    Range("H1") = "消化数"
    Range("I1") = "売上金額"
    Range("J1") = "売価"
    Range("K1") = "原価：送品価"
    Range("L1") = "原価：マスタ送品価"
    Range("M1") = "差益金額"

'*****確認

    Columns("A:A").Select
    Selection.Replace What:="/", Replacement:="", LookAt:=xlPart, _
    SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, _
    ReplaceFormat:=False, FormulaVersion:=xlReplaceFormula2

'*********

    Columns("D:D").Select
    Selection.Copy
    Columns("D:D").Select
    Selection.Insert Shift:=xlToRight
    Range("D1").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "K番"
    Range("D2").Select
    ActiveCell.FormulaR1C1 = "=MID(RC[1],1,FIND(""："",RC[1])-1)*1"
    Range("D2").Select
    Selection.Copy
    Range(Selection, Selection.End(xlDown)).Select
    ActiveSheet.Paste
    Columns("D:D").Select
    Application.CutCopyMode = False
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Range("O1").Select
    Application.CutCopyMode = False

    Columns("M:N").Select
    Selection.Copy
    Columns("O:O").Select
    Selection.Insert Shift:=xlToRight
    Range("O1").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "週"
    ActiveCell.Characters(1, 1).PhoneticCharacters = "シュウ"
    Range("P1").Select
    ActiveCell.FormulaR1C1 = "年"
    ActiveCell.Characters(1, 1).PhoneticCharacters = "ネン"
    Range("P2").Select
    ActiveCell.FormulaR1C1 = "=LEFT(RC[-15],4)*1"
    Range("O2").Select
    ActiveCell.FormulaR1C1 = _
        "=IF(RIGHT(RC[-14],2)*1=7,1,IF(RIGHT(RC[-14],2)*1=14,2,IF(RIGHT(RC[-14],2)*1=21,3,IF(RIGHT(RC[-14],2)*1=28,4,5))))"
    Range("O2:P2").Select
    Selection.Copy
    Range(Selection, Selection.End(xlDown)).Select
    ActiveSheet.Paste
    Columns("O:P").Select
    Application.CutCopyMode = False
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

    Rows("2:31").Select
    ActiveWindow.SmallScroll Down:=-2
    Selection.Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
    Range("D2").Select
    ActiveCell.FormulaR1C1 = "1"
    Range("D3").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=R[-1]C+1"
    Range("D3").Select
    Selection.Copy
    ActiveWindow.SmallScroll Down:=12
    Range("D3:D31").Select
    ActiveSheet.Paste
    Range("O2").Select
    Application.CutCopyMode = False
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=R[30]C"
    Range("O2").Select
    ActiveWindow.SmallScroll Down:=-1
    Selection.Copy
    Range("P2").Select
    ActiveSheet.Paste
    Range("O2:P2").Select
    Range("P2").Activate
    Application.CutCopyMode = False
    Selection.Copy
    ActiveWindow.SmallScroll Down:=9
    Range("O2:P31").Select
    Range("P2").Activate
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

'元データの指定
    Dim 元データ As Range
    Set 元データ = Sheets(一時シート名).Range("A1").CurrentRegion

    'ピボットテーブルを作る場所を指定
    Dim ピボット作るシート As Worksheet
    Set ピボット作るシート = Sheets.Add

    'ピボットキャッシュを作成する
    Dim ピボットキャッシュ As PivotCache
    Set ピボットキャッシュ = ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=元データ)

    'ピボットテーブルを作成する
    Dim ピボットテーブル As PivotTable
    Set ピボットテーブル = ピボットキャッシュ.CreatePivotTable(ピボット作るシート.Range("A4"))

    'ピボットテーブルのフィールドにセットする
    With ピボットテーブル

        .PivotFields("週").Orientation = xlRowField
        .PivotFields("年").Orientation = xlRowField
        .PivotFields("用途中分類コード：用途中分類名称").Orientation = xlRowField
        .PivotFields("K番").Orientation = xlRowField
        .PivotFields("店舗コード").Orientation = xlRowField
        .PivotFields("売上金額").Orientation = xlDataField
        .PivotFields("差益金額").Orientation = xlDataField

    End With


    '従来のピボットレイアウトにする


    Dim pvt As PivotTable
    Set pvt = ActiveSheet.PivotTables(1)
    With pvt
        .InGridDropZones = True 'グリッド内でフィールドのドラッグを可能にするプロパティ
        .RowAxisLayout xlTabularRow  '表形式にするメソッド
    End With


    '小計を削除する


    Dim pivfld As PivotField
    On Error Resume Next
    For Each pivfld In ActiveSheet.PivotTables(1).PivotFields
        pivfld.Subtotals(1) = True
        pivfld.Subtotals(1) = False
    Next
    On Error GoTo 0

    Cells.Select
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

    ActiveSheet.Name = 出力シート名

    Columns("A:D").Select
    Application.CutCopyMode = False
    Selection.Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    Range("E5:H5").Select
    Range("H5").Activate
    Selection.Copy
    Range("A5").Select
    ActiveSheet.Paste
    Range("A6").Select
    Application.CutCopyMode = False
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=IF(RC[4]="""",R[-1]C,RC[4])"
    Range("A6").Select
    Selection.Copy
    Range("A6:D6").Select
    ActiveSheet.Paste
    Application.CutCopyMode = False
    Selection.Copy
    Range("I6").Select
    Selection.End(xlDown).Select
    Selection.End(xlToLeft).Select
    Selection.End(xlToLeft).Select
    Selection.End(xlToLeft).Select
    Range(Selection, Selection.End(xlUp)).Select
    ActiveSheet.Paste
    Columns("A:D").Select
    Range("A202479").Activate
    Application.CutCopyMode = False
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Range("A202484").Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Columns("E:H").Select
    Application.CutCopyMode = False
    Selection.Delete Shift:=xlToLeft
    Range("A1").Select

    Sheets(一時シート名).Select
    ActiveWindow.SelectedSheets.Delete

    If マージ先シート名 <> "" Then

    '出力シート名に挿入手順(今期分を対応する前期Yシートへ合算)

        Sheets(出力シート名).Select
        Rows("6:6").Select
        Range(Selection, Selection.End(xlDown)).Select
        Selection.Copy
        Sheets(マージ先シート名).Select
        Rows("6:6").Select
        Selection.Insert Shift:=xlDown
        Sheets(出力シート名).Select
        Application.CutCopyMode = False
        ActiveWindow.SelectedSheets.Delete

    End If

End Sub
