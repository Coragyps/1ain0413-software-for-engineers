Option Explicit
'jose rojas
Sub studentNames()
    Dim student_ As Integer
    For student_ = 2 To 11
        MsgBox Range("a" & student_).Value & " " & Range("b" & student_).Value _
        & " " & vbTab & Range("c" & student_).Value, vbInformation, "Student Exam Scores"
    Next
End Sub
'jose rojas
Sub reportscores()
    Dim average_ As String
    Dim minimum_ As Integer
    Dim maximum_ As Integer
    Dim median_ As String
    Dim mode_ As Integer
    Dim students_ As Range
    
    Set students_ = ActiveWorkbook.Worksheets("Exams").Range("c2:c11")
    
    average_ = Format(Application.WorksheetFunction.Average(students_), "0.0")
    minimum_ = Application.WorksheetFunction.Min(students_)
    maximum_ = Application.WorksheetFunction.Max(students_)
    median_ = Format(Application.WorksheetFunction.Median(students_), "0.0")
    mode_ = Application.WorksheetFunction.Mode(students_)
    
    MsgBox "Average: " & vbTab & vbTab & average_ & vbCrLf _
    & "Minimum: " & vbTab & minimum_ & vbCrLf _
    & "Maximum: " & vbTab & maximum_ & vbCrLf _
    & "Median: " & vbTab & vbTab & median_ & vbCrLf _
    & "Mode: " & vbTab & vbTab & mode_, vbInformation, "Exam Score Summary"
    
End Sub

