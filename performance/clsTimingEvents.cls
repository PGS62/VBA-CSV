VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTimingEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VBA-CSV

' Copyright (C) 2026 - Philip Swannell
' License MIT (https://opensource.org/licenses/MIT)
' Documentation: https://pgs62.github.io/VBA-CSV/

' Passes Excel's AfterCalculate event to modTiming. See the comments at the top of modTiming.

Option Explicit

Public WithEvents App As Application
Attribute App.VB_VarHelpID = -1

Private Sub App_AfterCalculate()
    modTiming.AfterCalculate
End Sub
