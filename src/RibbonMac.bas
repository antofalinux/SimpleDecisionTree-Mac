Attribute VB_Name = "RibbonMac"
Option Explicit
' macOS Ribbon contribution: Carlos Villalobos, December 2026.
' GPL-3.0-or-later; original project copyright Thomas Seyller (2008).
Public Sub SDTAction(control As Office.IRibbonControl)
    Select Case control.Id
        Case "sdtDT_Decision"
            General.DT_Decision
        Case "sdtDT_Chance"
            General.DT_Chance
        Case "sdtDT_Grow"
            General.DT_Grow
        Case "sdtDT_Prune"
            General.DT_Prune
        Case "sdtDT_Change"
            General.DT_Change
        Case "sdtDT_Complement"
            General.DT_Complement
        Case "sdtDT_Shrink"
            General.DT_Shrink
        Case "sdtDT_Flip"
            General.DT_Flip
        Case "sdtDT_Utility"
            General.DT_Utility
        Case "sdtHelpClick"
            SDTModernHelp
        Case "sdtAboutClick"
            MsgBox "Simple Decision Tree | 1.5 - 2026 Edition" & vbCrLf & "Original: Thomas Seyller (2008)" & vbCrLf & "Contributions: William VanHoomissen (2009-2012)" & vbCrLf & "macOS adaptation: Carlos Villalobos (2026)" & vbCrLf & "GPL v3 or later", vbInformation, "About"
    End Select
End Sub

Private Sub SDTModernHelp()
    Dim frm As Object, ctl As Object, pg As Object
    Dim captions As Variant, i As Long
    captions = Array("Decision", "Chance", "Change node", "Grow", "Prune", "Probability", "Utility", "Shrink", "Flip")
    Set frm = Help
    frm.Caption = "Simple Decision Tree | Help"
    frm.BackColor = RGB(255, 255, 255)
    frm.Width = 600
    frm.Height = 420
    For Each ctl In frm.Controls
        Select Case TypeName(ctl)
            Case "Image": ctl.Visible = False
            Case "MultiPage"
                ctl.Left = 12
                ctl.Top = 12
                ctl.Width = frm.InsideWidth - 24
                ctl.Height = frm.InsideHeight - 60
                On Error Resume Next
                ctl.TabOrientation = 2
                ctl.TabFixedWidth = 115
                ctl.TabFixedHeight = 28
                On Error GoTo 0
                ctl.Font.Name = "Arial"
                ctl.Font.Size = 12
                i = 0
                For Each pg In ctl.Pages
                    If i <= UBound(captions) Then pg.Caption = captions(i)
                    i = i + 1
                    SDTStyleControls pg
                    SDTLayoutPage pg, ctl.Width - 125
                Next pg
            Case "CommandButton"
                ctl.Caption = "Close"
                ctl.Font.Name = "Arial"
                ctl.Font.Size = 12
                ctl.Font.Bold = False
                ctl.Width = 80
                ctl.Left = frm.InsideWidth - 92
                ctl.Top = frm.InsideHeight - 36
                ctl.Height = 26
        End Select
    Next ctl
    frm.Show
End Sub

Private Sub SDTStyleControls(ByVal parent As Object)
    Dim ctl As Object
    For Each ctl In parent.Controls
        Select Case TypeName(ctl)
            Case "Frame", "Label"
                ctl.Font.Name = "Arial"
                ctl.BackColor = RGB(255, 255, 255)
                ctl.ForeColor = RGB(45, 55, 65)
                ctl.SpecialEffect = 0
                If TypeName(ctl) = "Frame" Then
                    ctl.Font.Size = 15
                    ctl.Font.Bold = True
                    SDTStyleControls ctl
                Else
                    ctl.Font.Size = 14
                    ctl.TextAlign = 1
                    ctl.WordWrap = True
                    ctl.Caption = SDTCleanText(CStr(ctl.Caption))
                End If
            Case "Image": ctl.Visible = False
        End Select
    Next ctl
End Sub

Private Sub SDTLayoutPage(ByVal pg As Object, ByVal contentWidth As Single)
    Dim fr As Object, lb As Object, y As Single, h As Single
    Dim frames As Collection, item As Object, nextFrame As Object
    Set frames = New Collection
    For Each fr In pg.Controls
        If TypeName(fr) = "Frame" Then frames.Add fr
    Next fr
    y = 10
    Do While frames.Count > 0
        Set nextFrame = frames(1)
        Dim idx As Long, k As Long
        idx = 1
        For k = 2 To frames.Count
            Set item = frames(k)
            If item.Top < nextFrame.Top Then
                Set nextFrame = item
                idx = k
            End If
        Next k
        frames.Remove idx
        Set fr = nextFrame
        fr.Left = 10
        fr.Top = y
        fr.Width = contentWidth - 20
        h = 32
        For Each lb In fr.Controls
            If TypeName(lb) = "Label" Then
                lb.Left = 8
                lb.Top = h
                lb.AutoSize = False
                lb.Width = fr.Width - 16
                lb.WordWrap = True
                lb.Font.Size = 14
                lb.AutoSize = True
                lb.Width = fr.Width - 16
                h = lb.Top + lb.Height + 8
            End If
        Next lb
        fr.Height = h + 4
        y = y + fr.Height + 10
    Loop
    On Error Resume Next
    pg.ScrollBars = 2
    pg.ScrollHeight = y + 8
    On Error GoTo 0
End Sub

Private Function SDTCleanText(ByVal value As String) As String
    value = Replace(value, vbTab, " ")
    Do While InStr(value, "  ") > 0
        value = Replace(value, "  ", " ")
    Loop
    SDTCleanText = value
End Function
