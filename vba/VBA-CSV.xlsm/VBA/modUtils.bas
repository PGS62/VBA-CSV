Attribute VB_Name = "modUtils"
Option Explicit


Sub AlignButtons()

          Const HGap As Double = 20
          Dim butWidth As Double
          Dim butHeight As Double
          Dim butLeft As Double
          Dim butTop As Double
          Dim butNames As Variant
          Dim i As Long
          Dim b As Button
          
1         On Error GoTo ErrHandler
2         shTest.Unprotect

3         butNames = Array("butAllTRUE", "butALLFALSE", "butRunVBATests", "butRunCSharpTests")

4         Set b = shTest.Buttons(butNames(LBound(butNames)))
5         butWidth = b.Width
6         butHeight = b.Height
7         butLeft = b.Left
8         butTop = b.Top

9         For i = LBound(butNames) To UBound(butNames)
10            Set b = shTest.Buttons(butNames(i))
11            b.Placement = xlFreeFloating
12            b.Width = butWidth
13            b.Height = butHeight
14            b.Left = butLeft + i * (butWidth + HGap)
15            b.Top = butTop
16        Next i

17        shTest.Protect , True, True

18        Exit Sub
ErrHandler:
19        MsgBox "AlignButtons " & Err.Description, vbCritical
End Sub
