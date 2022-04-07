Option Explicit

Sub Workbooks1()
    ' This sub shows how to open or close a workbook. They are done
    ' differently. To open a workbook, use the Open method of the
    ' Workbooks collection, followed by the name of the workbook file.
    ' To close a workbook, use the Close method of that workbook.

    ' The following line assumes there is a file called Text.xlsx in the
    ' C:\Temp folder. If you want to run this (without an error message),
    ' make sure there is such a file.
    Workbooks.Open Filename:="C:\Temp\Test.xlsx"

    ' Count the worksheets in this file and display this in a message box.
    MsgBox "There are " & ActiveWorkbook.Worksheets.Count _
        & " worksheets in " & "the " & ActiveWorkbook.Name & " file."
    
    ' Close the workbook.
    Workbooks("Test.xlsx").Close
End Sub

Sub Workbooks1a()
    ' This sub illustrates a way you can avoid an error when you
    ' try to close a workbook that might not be open.
    
    On Error Resume Next
    Workbooks("Test.xlsx").Close
    If Err.Number <> 0 Then _
        MsgBox "The Test.xlsx workbook can't be closed. It isn't open."
End Sub

Sub Workbooks2()
    ' This sub shows how to save an open workbook. It mimics the familiar
    ' Save and SaveAs menu items.
    With ActiveWorkbook
        ' This saves the active workbook under the same name, no questions asked.
        .Save
        
        ' The SaveAs method requires as arguments information you would
        ' normally fill out in the SaveAs dialog box.
        .SaveAs Filename:="C:\Temp\Test", _
            FileFormat:=xlOpenXMLWorkbookMacroEnabled
        
        ' Check the name of the active workbook now.
        MsgBox "The name of the active workbook is " & .Name
    End With
End Sub

Sub Workbooks3()
    ' This sub assumes a file named Customer1.xlsx exists in the
    ' same folder as the file containing this code. Otherwise,
    ' an error message will be displayed.
    Workbooks.Open ThisWorkbook.Path & "\Customer1.xlsx"
    MsgBox "The Customer1.xlsx file is now open.", vbInformation
    
    Workbooks("Customer1.xlsx").Close
    MsgBox "The Customer1.xlsx file is now closed.", vbInformation
End Sub

Sub Workbooks4()
    ' This sub shows some properties you can obtain from an open workbook.
    With ActiveWorkbook
        ' Display the file's name.
        MsgBox "The active workbook is named " & .Name
        
        ' Check the file format (.xlsx, .xlsm, .csv, .xla, and many others).
        ' Actually, this will display an obscure number, such as 52 for .xlsm.
        ' You have to search online help to decipher the number.
        MsgBox "The file format is " & .FileFormat
        
        ' Check whether the file is password protected.
        MsgBox "Is the file password protected? " & .HasPassword
        
        ' Check whether the file is an add-in, with an .xla extension.
        MsgBox "Is the file an add-in? " & .IsAddin
        
        ' Check the file's path.
        MsgBox "The path to the file is " & .Path
        
        ' Check whether the file is ReadOnly.
        MsgBox "Is the file read only? " & .ReadOnly
        
        ' Check whether the file has been saved since the last change.
        MsgBox "Has the file been changed since the last save? " & .Saved
    End With
End Sub

Sub Workbooks5()
    ' This sub wasn't mentioned in the text, but it is added here as a bonus.  It
    ' shows how to password-protect or unprotect a workbook with the
    ' Protect and Unprotect methods. For example, you can protect the "structure"
    ' of a workbook, in which case the Structure argument of the Protect method
    ' should be set to True. (Protecting structure means a user cannot rearrange
    ' the sheets.) Then you can check whether the structure is protected with
    ' the ProtectStructure property.
    With ActiveWorkbook
        ' Protect the structure with password "Chris"
        .Protect Password:="Chris", Structure:=True
        
        ' Check if the structure is protected (should now be True).
        MsgBox "Is the workbook's structure protected? " & .ProtectStructure
        
        ' Take off the protection (which requires the case-sensitive password!).
        .Unprotect Password:="Chris"
        
        ' Check if the structure is protected (should now be False).
        MsgBox "Is the workbook's structure protected? " & .ProtectStructure
    End With
End Sub
