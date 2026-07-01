Attribute VB_Name = "PlaceholderEngine"
Option Explicit

' =============================================================================
' AR-REPORT-PRO Placeholder Engine
' -----------------------------------------------------------------------------
' Single responsibility: replace Word template placeholders from one student
' dictionary. Placeholders use the format <<ColumnName>>.
' =============================================================================

Private Const wdFindContinue As Long = 1
Private Const wdReplaceAll As Long = 2

Public Function ReplacePlaceholders(ByVal doc As Object, ByVal student As Object) As Boolean
    On Error GoTo CleanFail

    Dim key As Variant
    Dim placeholderText As String
    Dim replacementText As String

    If doc Is Nothing Then
        ReplacePlaceholders = False
        Exit Function
    End If

    If student Is Nothing Then
        ReplacePlaceholders = False
        Exit Function
    End If

    For Each key In student.Keys
        placeholderText = "<<" & CStr(key) & ">>"
        replacementText = CStr(student(CStr(key)))

        If Not ReplaceAllText(doc, placeholderText, replacementText) Then
            ReplacePlaceholders = False
            Exit Function
        End If
    Next key

    ReplacePlaceholders = True
    Exit Function

CleanFail:
    Logger.ErrorLog "PlaceholderEngine.ReplacePlaceholders", Err.Number, Err.Description
    ReplacePlaceholders = False
End Function

Public Function ReplaceAllText(ByVal doc As Object, ByVal findText As String, ByVal replaceText As String) As Boolean
    On Error GoTo CleanFail

    Dim storyRange As Object
    Dim currentRange As Object

    If doc Is Nothing Then
        ReplaceAllText = False
        Exit Function
    End If

    For Each storyRange In doc.StoryRanges
        Set currentRange = storyRange

        Do While Not currentRange Is Nothing
            ReplaceInRange currentRange, findText, replaceText
            Set currentRange = currentRange.NextStoryRange
        Loop
    Next storyRange

    ReplaceAllText = True
    Exit Function

CleanFail:
    Logger.ErrorLog "PlaceholderEngine.ReplaceAllText", Err.Number, Err.Description
    ReplaceAllText = False
End Function

Private Function ReplaceInRange(ByVal targetRange As Object, ByVal findText As String, _
                                ByVal replaceText As String) As Boolean
    On Error GoTo CleanFail

    With targetRange.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = findText
        .Replacement.Text = replaceText
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
        .Execute Replace:=wdReplaceAll
    End With

    ReplaceInRange = True
    Exit Function

CleanFail:
    Logger.ErrorLog "PlaceholderEngine.ReplaceInRange", Err.Number, Err.Description
    ReplaceInRange = False
End Function
