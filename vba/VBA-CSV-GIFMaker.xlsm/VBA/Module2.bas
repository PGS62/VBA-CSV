Attribute VB_Name = "Module2"
Option Explicit

Sub FixButtons()
          Dim sourceb As Button
          Dim ws As Worksheet

1         Set sourceb = shGIF1.Buttons(1)

2         For Each ws In ThisWorkbook.Worksheets
3             If Left(ws.Name, 3) = "GIF" Then
4                 If ws.Name <> shGIF1.Name Then
5                     With ws.Buttons(1)
6                         .Top = sourceb.Top
7                         .Left = sourceb.Left
8                         .Height = sourceb.Height
9                         .Width = sourceb.Width
10                        .Placement = sourceb.Placement
11                        .Caption = sourceb.Caption
12                    End With
13                End If
14            End If
15        Next

End Sub
