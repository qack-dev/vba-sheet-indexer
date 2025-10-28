Option Explicit

' 目次シートへ移動
Public Sub MoveIndexSheet()
    Worksheets("目次").Activate
    Cells(1, 1).Select
End Sub
