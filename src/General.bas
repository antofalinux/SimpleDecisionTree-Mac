Attribute VB_Name = "General"
    'Simple Decision Tree
    'http://decisiontree.sourceforge.net
    'Copyright (C) 2008  Thomas Seyller

    'This program is free software: you can redistribute it and/or modify
    'it under the terms of the GNU General Public License as published by
    'the Free Software Foundation, either version 3 of the License, or
    '(at your option) any later version.

    'This program is distributed in the hope that it will be useful,
    'but WITHOUT ANY WARRANTY; without even the implied warranty of
    'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
    'GNU General Public License for more details.

    'You should have received a copy of the GNU General Public License
    'along with this program.  If not, see <http://www.gnu.org/licenses/>.
    
    '***************************************************************
    '*** Additional permission under GNU GPL version 3 section 7 ***
    '***************************************************************
    'As a special exception to the terms and conditions of GPL version 3.0,
    'Thomas Seyller hereby grants you the rights to link the
    'macros to functions calls that normally comes with the standard
    'built-in libraries provided by your office application programs.
    
    
    
    'This macro modified on 2/9/2009 by William VanHoomissen
    '   add "Shrink" function v1.1
    'This macro modified on 5/8/2009 by William VanHoomissen
    '   fix "ChangeNodeType" bug v1.2
    'This macro modified on 8/7/2009 by William VanHoomissen
    '   add "Flip" function v1.3
    'This macro modified on 7/27/2012 by William VanHoomissen
    '   fix "Grow" bug v1.4
    '   corrects for instability in large trees
    
    'This macro modified on 12/10/2026 by Carlos Villalobos
    '   macOS compatibility update v1.5
    '   removal of legacy CommandBars dependencies
    '   decoupling of user interface and utility calculations
    '   VBA compilation corrections
        
    
    'This program is free software: you can redistribute it and/or modify
    'it under the terms of the GNU General Public License as published by
    'the Free Software Foundation, either version 3 of the License, or
    '(at your option) any later version.

    'This program is distributed in the hope that it will be useful,
    'but WITHOUT ANY WARRANTY; without even the implied warranty of
    'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
    'GNU General Public License for more details.

    'You should have received a copy of the GNU General Public License
    'along with this program.  If not, see <http://www.gnu.org/licenses/>.
    
    '***************************************************************
    '*** Additional permission under GNU GPL version 3 section 7 ***
    '***************************************************************
    'As a special exception to the terms and conditions of GPL version 3.0,
    'Thomas Seyller hereby grants you the rights to link the
    'macros to functions calls that normally comes with the standard
    'built-in libraries provided by your office application programs.


    Public Const APPNAME As String = "Simple Decision Tree 1.4 Mac"
    Public u_curve As String
    Public utility_gamma As String

Public Sub ShowNurseryToolbar()
    Dim choice As Variant
    choice = Application.InputBox("1 Decision | 2 Chance | 3 Grow | 4 Prune | 5 Change | 6 Complement | 7 Shrink | 8 Flip | 9 Utility", APPNAME, Type:=1)
    If VarType(choice) = vbBoolean Then Exit Sub
    Select Case choice
        Case 1: DT_Decision
        Case 2: DT_Chance
        Case 3: DT_Grow
        Case 4: DT_Prune
        Case 5: DT_Change
        Case 6: DT_Complement
        Case 7: DT_Shrink
        Case 8: DT_Flip
        Case 9: DT_Utility
    End Select
End Sub

Public Function UtilityCurve() As String
    If u_curve = "" Then u_curve = "x"
    UtilityCurve = u_curve
End Function

Public Function UtilityGamma() As String
    If utility_gamma = "" Then utility_gamma = "See Spreadsheet"
    UtilityGamma = utility_gamma
End Function


Public Sub DT_Utility()

    Dim v As Variant, g As Variant
    Dim ws As Worksheet
    Dim rootIndex As Integer
    Dim rootCell As Range
    Dim resultCell As Range
    Dim utilityMode As String

    If Not TypeOf ActiveSheet Is Worksheet Then Exit Sub

    Set ws = ActiveSheet
    rootIndex = Find_Node("")

    If rootIndex < 1 Then
        MsgBox "No decision tree found on this worksheet.", _
               vbInformation, "Simple Decision Tree 1.5"
        Exit Sub
    End If

    Set rootCell = ws.Shapes(rootIndex).TopLeftCell
    Set resultCell = ws.Cells(rootCell.Row + 2, _
                             rootCell.Column - 1)

    v = Application.InputBox( _
        "Select a utility function:" & vbCrLf & vbCrLf & _
        "1 - Linear (risk neutral)" & vbCrLf & _
        "2 - Exponential", _
        "Simple Decision Tree 1.5 | Utility", 1, Type:=1)

    If VarType(v) = vbBoolean Then Exit Sub

    If v = 1 Then

        u_curve = "x"
        utilityMode = "Linear (Risk Neutral)"

    ElseIf v = 2 Then

        g = Application.InputBox( _
            "Gamma: numeric value or named range gamma", _
            "Simple Decision Tree 1.5 | Utility", _
            "gamma", Type:=2)

        If VarType(g) = vbBoolean Then Exit Sub

        If Not IsNumeric(g) And _
           LCase(CStr(g)) <> "gamma" Then Exit Sub

        utility_gamma = CStr(g)
        u_curve = "1 +/- exp(-gamma*x)"
        utilityMode = "Exponential"

    Else
        Exit Sub
    End If

    On Error GoTo UtilityError

    Values.Recalc_Leaf_U_Values
    Values.Recalc_Tree_Values

    ws.Calculate

    Application.Goto Reference:=resultCell, Scroll:=False

    Application.StatusBar = _
        "Simple Decision Tree | Utility recalculated - " & _
        utilityMode

    Exit Sub

UtilityError:

    Application.StatusBar = False

    MsgBox "Utility recalculation failed: " & Err.Description, _
           vbExclamation, "Simple Decision Tree 1.5"

End Sub


Public Sub DT_Decision()
    Call NewNode.NewDecNode
End Sub

Public Sub DT_Chance()
    Call NewNode.NewUncNode
End Sub

Public Sub DT_Grow()
    Call Grow.Grow
End Sub

Public Sub DT_Prune()
    Call Deletion.Prune
End Sub

Public Sub DT_Change()
    Call ChangeNodeType.Change_Node_Type
End Sub

Public Sub DT_Complement()
    Call ComplementaryProba.Complementary_Proba
End Sub

Public Sub DT_Shrink()
    Call Shrink.Shrink_Tree
End Sub

Public Sub DT_Flip()
    Call FlipTree.flip
End Sub

Sub HelpClick()
    Help.Show
End Sub

Sub AboutClick()
    About.Show
End Sub
