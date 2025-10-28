Option Explicit

' グローバル定数
Private Const topRow As Integer = 5
Private Const writeCol As Integer = 3
' グローバル変数
Private INDEX_SHEET As Worksheet

Private Sub CommandButton1_Click()
    ' 代入
    Set INDEX_SHEET = ThisWorkbook.Worksheets("目次")
    Call ClearRange
    Call CreateSheetHyperlinks
    ' 開放
    Set INDEX_SHEET = Nothing
End Sub

' 現在の目次を削除
Private Sub ClearRange()
    ' 変数宣言
    Dim targetRange As Range
    With INDEX_SHEET
        ' もし目次が1行でもあるなら
        If .Cells(topRow, writeCol).Value <> "" Then
            ' 代入
            Set targetRange = .Range( _
                Cells(topRow, writeCol - 1), _
                Cells(.Rows.Count, writeCol).End(xlUp) _
            )
            ' Clearメソッドで値、数式、書式、コメントを全て削除
            targetRange.Clear
        End If
    End With
End Sub

' 各シートへのハイパーリンクを作成
Private Sub CreateSheetHyperlinks()
    ' 変数宣言
    Dim ws As Worksheet
    Dim i As Integer
    i = 0
    ' ブック内のすべてのワークシートをループ処理
    For Each ws In ThisWorkbook.Worksheets
        ' 自身のシートでなければ
        If ws.Name <> INDEX_SHEET.Name Then
            With INDEX_SHEET.Cells(topRow + i, writeCol - 1)
                .Value = "・"
                ' 中央揃え
                .HorizontalAlignment = xlCenter
            End With
            ' Hyperlinks.Addメソッドでハイパーリンクを作成
            INDEX_SHEET.Hyperlinks.Add _
                anchor:=INDEX_SHEET.Cells(topRow + i, writeCol), _
                Address:="", _
                SubAddress:="'" & ws.Name & "'!R1C1", _
                TextToDisplay:=ws.Name
            ' カウントアップ
            i = i + 1
        End If
    Next ws
    ' オブジェクト変数の開放
    Set ws = Nothing
End Sub
