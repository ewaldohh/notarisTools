Attribute VB_Name = "Module1"
Option Explicit

Sub AutoNew()
    On Error Resume Next
    With ActiveWindow.View
        .Type = wdPrintView
        .Zoom = 120
    End With
End Sub

Sub AutoOpen()
    On Error Resume Next
    With ActiveWindow.View
        .Type = wdPrintView
        .Zoom = 120
    End With
End Sub
