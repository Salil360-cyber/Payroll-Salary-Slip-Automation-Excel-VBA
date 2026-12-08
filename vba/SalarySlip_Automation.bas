Attribute VB_Name = "SalarySlipAutomation"
Option Explicit

' ==========================================================================
'  Salary slip automation - Employee_Automation_Dashboard.xlsm
'  Written with help from a generative AI assistant, then read and tested.
'
'  GenerateAllSalarySlips : one PDF salary slip per employee in tblEmployees
'  GenerateCurrentSlip    : PDF for the Employee ID now shown on Salary_Slip
'  RefreshAllData         : refreshes the PivotTable and recalculates
'
'  How it works: the Salary_Slip sheet reads one Employee ID (named cell
'  SlipEmpID) and fills itself with INDEX-MATCH formulas. The macro writes
'  each ID into that cell in turn, lets Excel recalculate, and saves the
'  sheet's print area as a PDF. No values are copied by hand.
' ==========================================================================

Public Sub GenerateAllSalarySlips()
    Dim wsSlip As Worksheet, tbl As ListObject, idCell As Range
    Dim ids As Variant, empNames As Variant, originalID As Variant
    Dim outFolder As String, sep As String, fileName As String
    Dim i As Long, made As Long, total As Long, startTime As Double
    Dim errText As String

    If ThisWorkbook.Path = "" Then
        MsgBox "Save the workbook first (as an .xlsm file), then run this again." & vbCrLf & _
               "The PDFs are saved in a folder next to the workbook.", vbExclamation, "Salary slips"
        Exit Sub
    End If

    Set wsSlip = ThisWorkbook.Worksheets("Salary_Slip")
    Set tbl = ThisWorkbook.Worksheets("Clean_Data").ListObjects("tblEmployees")
    Set idCell = ThisWorkbook.Names("SlipEmpID").RefersToRange
    If tbl.ListRows.Count = 0 Then
        MsgBox "tblEmployees has no rows, so there is nothing to print.", vbExclamation, "Salary slips"
        Exit Sub
    End If

    sep = Application.PathSeparator
    outFolder = ThisWorkbook.Path & sep & "Salary_Slips_" & SafeName(CStr(ThisWorkbook.Names("PayMonth").RefersToRange.Value))
    total = tbl.ListRows.Count

    If MsgBox("Create " & total & " PDF salary slips in:" & vbCrLf & outFolder & vbCrLf & vbCrLf & _
              "Files with the same name will be replaced.", vbOKCancel + vbQuestion, "Generate salary slips") = vbCancel Then Exit Sub

    If Dir(outFolder, vbDirectory) = "" Then MkDir outFolder

    ids = tbl.ListColumns("Emp_ID").DataBodyRange.Value
    empNames = tbl.ListColumns("Employee_Name").DataBodyRange.Value
    originalID = idCell.Value
    startTime = Timer

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo Failed

    For i = 1 To UBound(ids, 1)
        If Len(Trim$(CStr(ids(i, 1)))) > 0 Then
            idCell.Value = ids(i, 1)
            Application.Calculate
            fileName = outFolder & sep & SafeName(CStr(ids(i, 1)) & "_" & CStr(empNames(i, 1))) & ".pdf"
            wsSlip.ExportAsFixedFormat Type:=xlTypePDF, Filename:=fileName, Quality:=xlQualityStandard, _
                IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False
            made = made + 1
            If made Mod 25 = 0 Then Application.StatusBar = "Salary slips: " & made & " of " & total & " saved..."
        End If
    Next i

Finish:
    On Error Resume Next
    idCell.Value = originalID
    Application.Calculate
    Application.StatusBar = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    On Error GoTo 0
    If Len(errText) > 0 Then
        MsgBox "Stopped after " & made & " slips." & vbCrLf & errText, vbCritical, "Salary slips"
    Else
        MsgBox made & " salary slips saved in:" & vbCrLf & outFolder & vbCrLf & vbCrLf & _
               "Time taken: " & Format(Timer - startTime, "0.0") & " seconds", vbInformation, "Salary slips"
    End If
    Exit Sub

Failed:
    errText = "Error on employee " & CStr(ids(i, 1)) & ": " & Err.Description
    Resume Finish
End Sub

Public Sub GenerateCurrentSlip()
    Dim idCell As Range, outFolder As String, fileName As String, sep As String, nameText As String

    If ThisWorkbook.Path = "" Then
        MsgBox "Save the workbook first (as an .xlsm file), then run this again.", vbExclamation, "Salary slip"
        Exit Sub
    End If
    Set idCell = ThisWorkbook.Names("SlipEmpID").RefersToRange
    nameText = CStr(ThisWorkbook.Worksheets("Salary_Slip").Range("E5").Value)
    If Len(nameText) = 0 Then
        MsgBox "Employee ID " & idCell.Value & " was not found in tblEmployees.", vbExclamation, "Salary slip"
        Exit Sub
    End If

    sep = Application.PathSeparator
    outFolder = ThisWorkbook.Path & sep & "Salary_Slips_" & SafeName(CStr(ThisWorkbook.Names("PayMonth").RefersToRange.Value))
    If Dir(outFolder, vbDirectory) = "" Then MkDir outFolder
    fileName = outFolder & sep & SafeName(CStr(idCell.Value) & "_" & nameText) & ".pdf"

    ThisWorkbook.Worksheets("Salary_Slip").ExportAsFixedFormat Type:=xlTypePDF, Filename:=fileName, _
        Quality:=xlQualityStandard, IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=True
End Sub

Public Sub RefreshAllData()
    ThisWorkbook.RefreshAll
    Application.CalculateFull
    MsgBox "PivotTable refreshed and all formulas recalculated.", vbInformation, "Refresh"
End Sub

' Turns "EMP1001_Rina Iyer" into a safe file name: EMP1001_Rina_Iyer
Private Function SafeName(ByVal s As String) As String
    Dim bad As Variant, ch As Variant
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|", " ")
    s = Trim$(s)
    For Each ch In bad
        s = Replace(s, ch, "_")
    Next ch
    SafeName = s
End Function
