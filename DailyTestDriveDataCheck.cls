VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
'   ADDREESSS                                                      CONFIGURATION CONSTANTS
'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
' Define the path to your external Email Lookup file
Const EMAIL_LOOKUP_FILE_PATH As String = "C:\MACROS\LookUpData.xlsx"
Const EMAIL_LOOKUP_SHEET_NAME As String = "EMAIL_LIST"                            ' This is confirmed as "EMAIL_LIST"
Const DEMOGRAPHIC_LOOKUP_SHEET_NAME As String = "NATIONALITIES&DEMOGHRAPHIC"      ' Sheet for Nationality/Demographic lookup

'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
'                                                         MAIN SUBROUTINE
'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
Sub ValidateAndCleanPhones()
    Dim ws As Worksheet
    Dim wbLookup As Workbook
    Dim wsLookup As Worksheet
    Dim lastRow As Long
   
    '================================================================================================ Setup and Initialization
    On Error GoTo ErrorHandlerMain
    Call SetupApplicationSettings(True)
    Set ws = ThisWorkbook.ActiveSheet
    Set wbLookup = OpenLookupWorkbook()
    If wbLookup Is Nothing Then Exit Sub
    Set wsLookup = wbLookup.Sheets(DEMOGRAPHIC_LOOKUP_SHEET_NAME)
   
    '================================================================================================ Data Pre-processing
    'Debug.Print "Main: Starting data pre-processing."
    ws.Range("A:AE").NumberFormat = "@"
    Call DeleteDuplicateEnquiries(ws)
    Call SetupDataTable(ws)
    Call ClearPreviousErrorsAndFormatting(ws)
   
    '================================================================================================ Core Validation Loop
    'Debug.Print "Main: Starting core validation loop."
    Call ProcessValidationRows(ws, wsLookup)
   
    '================================================================================================ Finalization
    'Debug.Print "Main: Finalizing and prompting for next action."
    Call CloseLookupWorkbook(wbLookup)
   
    '================================================================================================ Row height and column width formatting
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    ws.Rows("2:" & lastRow).RowHeight = 15
    ws.Columns("A:AE").AutoFit
   
    '================================================================================================ The PromptAndSendEmails now handles the data analysis call
    Call PromptUserForNextAction(ws)
   
Cleanup:
    Call SetupApplicationSettings(False)
    'Debug.Print "Main: Macro finished successfully."
    Exit Sub
   
ErrorHandlerMain:
    MsgBox "A critical error occurred. The macro will stop.", vbCritical
    'Debug.Print "Main: CRITICAL ERROR - " & err.Description
    Resume Cleanup
End Sub

'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
'                                                         ORCHESTRATION SUBS
'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX

'================================================================================================ Application Settings
' Helper to turn off/on application settings for speed.
Sub SetupApplicationSettings(disableSettings As Boolean)
    With Application
        .ScreenUpdating = Not disableSettings
        .Calculation = IIf(disableSettings, xlCalculationManual, xlCalculationAutomatic)
        .EnableEvents = Not disableSettings
    End With
    'Debug.Print "SetupApplicationSettings: Settings " & IIf(disableSettings, "disabled", "restored") & "."
End Sub

'================================================================================================ Lookup Workbook Management
' Opens the lookup workbook and handles errors.
Function OpenLookupWorkbook() As Workbook
    Dim wb As Workbook
    On Error Resume Next
    Set wb = Workbooks(Dir(EMAIL_LOOKUP_FILE_PATH))
    On Error GoTo 0
    If wb Is Nothing Then
        On Error GoTo ErrorHandlerFileOpen
        Set wb = Workbooks.Open(Filename:=EMAIL_LOOKUP_FILE_PATH, ReadOnly:=True)
        'Debug.Print "OpenLookupWorkbook: Opened lookup file once."
    End If
    Set OpenLookupWorkbook = wb
    Exit Function

ErrorHandlerFileOpen:
    MsgBox "Error accessing email lookup file: " & EMAIL_LOOKUP_FILE_PATH & vbCrLf & _
           "Please ensure the file exists and is not corrupt.", vbCritical
    'Debug.Print "OpenLookupWorkbook: ERROR - " & err.Description
    Set OpenLookupWorkbook = Nothing
End Function

' Closes the lookup workbook.
Sub CloseLookupWorkbook(wbLookup As Workbook)
    If Not wbLookup Is Nothing Then
        wbLookup.Close SaveChanges:=False
        'Debug.Print "CloseLookupWorkbook: Closed lookup workbook."
    End If
End Sub

'================================================================================================ Data Table Management
' Sets up or resizes the data table.
Sub SetupDataTable(ws As Worksheet)
    Dim lastRow As Long
    Dim dataRange As Range
    Dim lo As ListObject
   
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    Set dataRange = ws.Range("A1:AE" & lastRow)
   
    On Error Resume Next
    Set lo = ws.ListObjects("BigTable")
    On Error GoTo 0
   
    If lo Is Nothing Then
        Set lo = ws.ListObjects.Add(xlSrcRange, dataRange, , xlYes)
        lo.Name = "BigTable"
        'Debug.Print "SetupDataTable: Created new ListObject 'BigTable'."
    Else
        lo.Resize dataRange
        'Debug.Print "SetupDataTable: Resized existing ListObject 'BigTable'."
    End If
End Sub

'================================================================================================ Data Cleaning
' Clears previous errors and highlighting before a new validation run.
Sub ClearPreviousErrorsAndFormatting(ws As Worksheet)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
   
    ws.Range("AE2:AE" & lastRow).ClearContents
    ws.Range("U2:X" & lastRow).Interior.ColorIndex = xlNone
    ws.Range("O2:O" & lastRow).Interior.ColorIndex = xlNone
    ws.Range("M2:M" & lastRow).Interior.ColorIndex = xlNone
    ws.Range("E2:E" & lastRow).Interior.ColorIndex = xlNone
    ws.Range("G2:G" & lastRow).Interior.ColorIndex = xlNone
    ws.Range("K2:K" & lastRow).Interior.ColorIndex = xlNone
    ws.Range("J2:J" & lastRow).Interior.ColorIndex = xlNone
    ws.Range("AC2:AD" & lastRow).Interior.ColorIndex = xlNone
    ws.Range("AE2:AE" & lastRow).Interior.ColorIndex = xlNone
    ws.Range("R2:T" & lastRow).Interior.ColorIndex = xlNone
   
    ws.Range("AE1").Value = "Errors"
    'Debug.Print "ClearPreviousErrorsAndFormatting: Cleared previous errors and highlighting."
End Sub

'================================================================================================ Data Processing Loop
' Main loop for processing each row of data.
Sub ProcessValidationRows(ws As Worksheet, wsLookup As Worksheet)
    Dim lastRow As Long
    Dim R As Long
    Dim rowError As String
   
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    Dim errorCol As Long: errorCol = ws.Range("AE1").Column
   
    For R = 2 To lastRow
        rowError = ""
        'Debug.Print "ProcessValidationRows: Processing row " & R & ", Enquiry: " & ws.Cells(R, 27).Value
       
        ' Check for COMPANY/VIP and skip if found
        If CheckForCompanyOrVIP(ws, R, errorCol) Then GoTo NextRow
       
        ' Perform all validation checks
        Call ValidatePhones(ws, R, rowError)
        Call ValidateNames(ws, R, rowError)
        Call ValidateNationalityAndDemographic(ws, R, rowError, wsLookup)
        Call ValidateCustomerIDAndDOB(ws, R, rowError)
        Call ValidateAddress(ws, R, rowError)
       
        ' Determine final status for the row
        Call SetFinalRowStatus(ws, R, errorCol, rowError)

NextRow:
    Next R
End Sub

'================================================================================================ User Prompt
' Prompts the user and sends emails
Sub PromptUserForNextAction(ws As Worksheet)
    Dim response As VbMsgBoxResult
   
    ' message box "Yes" or "No" option for drafting emails.
    response = MsgBox("Validation complete. Would you like to save the error notification emails to your Outlook drafts?" & vbCrLf & vbCrLf & _
                      "Yes: Save drafts." & vbCrLf & _
                      "No: Do nothing.", _
                      vbYesNo + vbQuestion, "Next Action?")
                     
    Select Case response
        Case vbYes
            Call SendErrorNotificationEmails(ws)
        Case vbNo
            ' No action is taken, the code continues below.
    End Select
   
    ' MODIFIED: The data analysis now happens automatically, regardless of the user's choice.
    Call PerformDataAnalysis(ws)

End Sub
'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
'                                                         VALIDATION SUBS
'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX

'================================================================================================ Company/VIP Check
' Checks for "COMPANY" or "VIP" in the profile name and marks the row.
Function CheckForCompanyOrVIP(ws As Worksheet, R As Long, errorCol As Long) As Boolean
    Dim profileName As String
    profileName = Trim(ws.Cells(R, 4).Value)
   
    If left(profileName, 8) = "Messers." Or left(profileName, 7) = "Messrs." Then
        ws.Cells(R, errorCol).Value = "COMPANY"
        ws.Cells(R, errorCol).Interior.Color = RGB(173, 216, 230)
        CheckForCompanyOrVIP = True
        'Debug.Print "CheckForCompanyOrVIP: Row " & R & " marked as 'COMPANY'."
    ElseIf left(profileName, 6) = "Sheikh" Or left(profileName, 12) = "H. H. Sheikh" Or _
           left(profileName, 4) = "H.H." Or left(profileName, 4) = "H.E." Or _
           left(profileName, 14) = "Office of H. H" Or left(profileName, 4) = "Office of H.E." Or _
           left(profileName, 13) = "H. H. Sheikha" Or left(profileName, 16) = "H. H. Dr. Sheikh" Or _
           left(profileName, 7) = "Sheikha" Or left(profileName, 13) = "Pvt. Dept. Of" Then
        ws.Cells(R, errorCol).Value = "VIP"
        ws.Cells(R, errorCol).Interior.Color = RGB(225, 210, 570)
        CheckForCompanyOrVIP = True
        'Debug.Print "CheckForCompanyOrVIP: Row " & R & " marked as 'VIP'."
    Else
        CheckForCompanyOrVIP = False
    End If
End Function
'================================================================================================
'Phone Validation
'------------------------------------------------------------------------------------------------
Sub ValidatePhones(ws As Worksheet, R As Long, ByRef rowError As String)
    Debug.Print "----------------------------------------------------------------"
    Debug.Print ">> Starting Phone Validation for Row " & R
   
    Dim phoneCol As Variant
    Dim origPhone As String
    Dim pError As String
    Dim origDigits As String
    Dim phoneFound As Boolean: phoneFound = False
    Dim i As Long
    Dim ch As String

    For Each phoneCol In Array(21, 22, 23, 24) ' Columns U, V, W, X
        Debug.Print "----------------------------------------------------------------"
        Debug.Print ">> Processing Column " & phoneCol & " (Row " & R & ")"
        origPhone = Trim(CStr(ws.Cells(R, phoneCol).Value))
        pError = ""
       
        Debug.Print "   - Original phone string: '" & origPhone & "'"
       
        If origPhone <> "" Then
            phoneFound = True
           
            origDigits = ExtractDigits(origPhone)
            Debug.Print "   - Extracted digits: '" & origDigits & "'"
           
            If Len(origDigits) = 0 Then
                pError = AppendError(pError, "No Phone")
                Debug.Print "   - No digits found, adding 'No Phone' error."
            ElseIf IsInternationalNumber(origPhone) Then
                Debug.Print "   - International number detected. Skipping further validation for this cell."
            Else
                Dim hasPlus As Boolean, hasDash As Boolean, hasSpace As Boolean, hasBracket As Boolean, hasZeroZero As Boolean
                Dim flaggedChars As Collection
                Set flaggedChars = New Collection
                hasPlus = False: hasDash = False: hasSpace = False: hasBracket = False: hasZeroZero = False
               
                Debug.Print "   - Validating formatting for local number..."
               
                If left(origPhone, 2) = "00" Then hasZeroZero = True
               
                For i = 1 To Len(origPhone)
                    ch = Mid(origPhone, i, 1)
                    Select Case ch
                        Case "+"
                            hasPlus = True
                        Case "-"
                            hasDash = True
                        Case " "
                            hasSpace = True
                        Case "(", ")"
                            hasBracket = True
                        Case Else
                            If Not (ch >= "0" And ch <= "9") Then
                                On Error Resume Next
                                flaggedChars.Add ch, ch
                                On Error GoTo 0
                            End If
                    End Select
                Next i
               
                If hasPlus Then pError = AppendError(pError, "No '+' allowed in UAE phone")
                If hasDash Then pError = AppendError(pError, "No dashes '-' allowed")
                If hasSpace Then pError = AppendError(pError, "No spaces allowed")
                If hasBracket Then pError = AppendError(pError, "No brackets '( )' allowed")
                If hasZeroZero Then pError = AppendError(pError, "00 should not be added at prefix")
               
                Dim item As Variant
                For Each item In flaggedChars
                    pError = AppendError(pError, "No '" & item & "' allowed in phone")
                Next item
               
                Debug.Print "   - Formatting validation result: '" & pError & "'"
               
                Dim intendedType As String
                intendedType = DetermineIntendedPhoneType(origDigits)
                Debug.Print "   - Intended phone type determined as '" & intendedType & "'"
               
                Select Case intendedType
                    Case "MOBILE"
                        pError = AppendError(pError, ValidateMobile(origDigits))
                        Debug.Print "     - Mobile validation errors: '" & ValidateMobile(origDigits) & "'"
                    Case "LANDLINE"
                        pError = AppendError(pError, ValidateLandline(origDigits))
                        Debug.Print "     - Landline validation errors: '" & ValidateLandline(origDigits) & "'"
                    Case "UNKNOWN"
                        pError = AppendError(pError, "Cannot determine if mobile or landline.")
                        pError = AppendError(pError, "If Landline: " & ValidateLandline(origDigits))
                        pError = AppendError(pError, "If Mobile: " & ValidateMobile(origDigits))
                        Debug.Print "     - Type UNKNOWN. Landline errors: '" & ValidateLandline(origDigits) & "'. Mobile errors: '" & ValidateMobile(origDigits) & "'"
                End Select
            End If
           
            If pError <> "" Then
                ws.Cells(R, phoneCol).Interior.Color = RGB(255, 255, 0)
                rowError = AppendError(rowError, "Phone: " & pError)
                Debug.Print "   - Validation failed. Applying yellow highlight and adding to row error."
            Else
                ws.Cells(R, phoneCol).Interior.ColorIndex = xlNone
                Debug.Print "   - Validation passed. Removing highlight."
            End If
        End If
    Next phoneCol

    If Not phoneFound Then
        rowError = AppendError(rowError, "No phone")
        Debug.Print ">> No phone number found in any column. Adding 'No phone' error."
    End If

    Debug.Print "----------------------------------------------------------------"
    Debug.Print ">> Phone Validation Complete for Row " & R & "."
    Debug.Print "   - Final row error string: '" & rowError & "'"
    Debug.Print "----------------------------------------------------------------"
End Sub

'================ Helper & Validation Functions =================

' Determine intended phone type (mobile, landline, unknown)
Function DetermineIntendedPhoneType(digits As String) As String
    Debug.Print "-- DetermineIntendedPhoneType: Analyzing '" & digits & "'"
    Dim firstFourDigits As String: firstFourDigits = left(digits, 4)
    Dim firstTwoDigits As String: firstTwoDigits = left(digits, 2)
   
    Debug.Print "   - Prefixes being checked: First 4 = '" & firstFourDigits & "', First 2 = '" & firstTwoDigits & "'"
   
    If firstFourDigits = "9715" Then
        DetermineIntendedPhoneType = "MOBILE"
        Debug.Print "   - Result: '9715' prefix detected, determined as MOBILE."
        Exit Function
    End If

    If firstTwoDigits = "05" And Len(digits) = 9 Then
        DetermineIntendedPhoneType = "LANDLINE"
        Debug.Print "   - '05' prefix with 9 digits detected, determined as LANDLINE."
        Exit Function
    ElseIf firstTwoDigits = "05" Then
        DetermineIntendedPhoneType = "MOBILE"
        Debug.Print "   - '05' prefix detected but length not 9, determined as MOBILE."
        Exit Function
    End If

    Dim validLandlinePrefixes As String
    validLandlinePrefixes = "2,3,4,6,7,9,5"
    If InStr("," & validLandlinePrefixes & ",", "," & firstTwoDigits & ",") > 0 Then
        DetermineIntendedPhoneType = "LANDLINE"
        Debug.Print "   - Result: 2-digit landline prefix found ('" & firstTwoDigits & "'), determined as LANDLINE."
        Exit Function
    End If

    Dim validLandlinePrefixes0 As String
    validLandlinePrefixes0 = "02,03,04,06,07,09"
    If InStr("," & validLandlinePrefixes0 & ",", "," & firstTwoDigits & ",") > 0 Then
        DetermineIntendedPhoneType = "LANDLINE"
        Debug.Print "   - Result: '0' prefix with valid area code found ('" & firstTwoDigits & "'), determined as LANDLINE."
        Exit Function
    End If

    DetermineIntendedPhoneType = "UNKNOWN"
    Debug.Print "   - Result: No known prefix matched, type is UNKNOWN."
End Function


' Detect international numbers
Function IsInternationalNumber(origPhone As String) As Boolean
    Debug.Print "-- IsInternationalNumber: Checking '" & origPhone & "'"

    If left(origPhone, 4) = "+971" Or left(origPhone, 5) = "00971" Then
        IsInternationalNumber = False
        Debug.Print "   - Result: False. It is an internationally formatted UAE number, which we will validate locally."
        Exit Function
    End If

    If left(origPhone, 1) = "+" Or left(origPhone, 2) = "00" Then
        IsInternationalNumber = True
        Debug.Print "   - Result: True. Generic international prefix ('+' or '00') detected."
        Exit Function
    End If
   
    Dim digits As String
    digits = ExtractDigits(origPhone)
    Debug.Print "   - Extracted digits for prefix check: '" & digits & "'"

    Dim internationalPrefixes As Variant
    internationalPrefixes = Array("1", "7", "20", "27", "30", "31", "32", "33", "34", "36", "39", "40", _
                                  "41", "43", "44", "45", "46", "47", "48", "49", "51", "52", "53", "54", _
                                  "55", "56", "57", "58", "60", "61", "62", "63", "64", "65", "66", "81", _
                                  "82", "84", "86", "90", "91", "92", "93", "94", "95", "98", "212", "213", _
                                  "216", "218", "220", "221", "222", "223", "224", "225", "226", "227", "228", _
                                  "229", "230", "231", "232", "233", "234", "235", "236", "237", "238", "239", _
                                  "240", "241", "242", "243", "244", "245", "246", "248", "249", "250", "251", _
                                  "252", "253", "254", "255", "256", "257", "258", "260", "261", "262", "263", _
                                  "264", "265", "266", "267", "268", "269", "290", "291", "297", "298", "299", _
                                  "350", "351", "352", "353", "354", "355", "356", "357", "358", "359", "370", _
                                  "371", "372", "373", "374", "375", "376", "377", "378", "380", "381", "382", _
                                  "383", "385", "386", "387", "389", "420", "421", "423", "500", "501", "502", _
                                  "503", "504", "505", "506", "507", "508", "509", "590", "591", "592", "593", _
                                  "594", "595", "596", "597", "598", "599", "670", "672", "673", "674", "675", _
                                  "676", "677", "678", "679", "680", "681", "682", "683", "684", "685", "686", _
                                  "687", "688", "689", "690", "691", "692", "850", "852", "853", "855", "856", _
                                  "880", "886", "960", "961", "962", "963", "964", "965", "966", "967", "968", _
                                  "969", "970", "972", "973", "974", "975", "976", "977", "992", "993", "994", _
                                  "995", "996", "998")

    If left(digits, 3) = "971" Or left(digits, 1) = "0" Then
        IsInternationalNumber = False
        Debug.Print "   - Result: False. UAE number detected ('" & left(digits, 3) & "') or ('" & left(digits, 1) & "')."
        Exit Function
    End If

    Dim prefix As Variant
    For Each prefix In internationalPrefixes
        If left(digits, Len(CStr(prefix))) = CStr(prefix) Then
            IsInternationalNumber = True
            Debug.Print "   - Result: True. International prefix '" & prefix & "' matched."
            Exit Function
        End If
    Next prefix

    IsInternationalNumber = False
    Debug.Print "   - Result: False. No international prefix matched."
End Function

' Validate mobile numbers
Function ValidateMobile(digits As String) As String
    Debug.Print "-- ValidateMobile: Validating mobile digits '" & digits & "'"
    Dim err As String: err = ""
    Dim prefix971 As String: prefix971 = "9715"
    Dim expectedLength971 As Long: expectedLength971 = 12

    If left(digits, Len(prefix971)) = prefix971 Then
        If Len(digits) <> expectedLength971 Then
            err = AppendError(err, "Mobile should be " & expectedLength971 & " digits long (if land line, replace '971' with '0')")
            Debug.Print "   - Error: Length check failed. Expected " & expectedLength971 & ", got " & Len(digits) & "."
        End If
    Else
        err = AppendError(err, "Mobile prefix is invalid (must be '9715')")
        Debug.Print "   - Error: Prefix check failed. Expected '9715'."
    End If
   
    Debug.Print "   - Returning error string: '" & err & "'"
    ValidateMobile = err
End Function

' Validate landline numbers
Function ValidateLandline(digits As String) As String
    Debug.Print "-- ValidateLandline: Validating landline digits '" & digits & "'"
    Dim err As String: err = ""
    Dim prefix971 As String: prefix971 = "971"
    Dim prefix0 As String: prefix0 = "0"
    Dim validAreaCodes As String
    Dim areaCode As String

    If left(digits, Len(prefix971)) = prefix971 Then
        If Len(digits) <> 11 Then
            err = AppendError(err, "Landline ('971' prefix) should be 11 digits long")
            Debug.Print "   - Error: Length check failed for '971' prefix. Expected 11, got " & Len(digits) & "."
        Else
            areaCode = Mid(digits, 4, 1)
            validAreaCodes = "2,3,4,6,7,9"
            If InStr("," & validAreaCodes & ",", "," & areaCode & ",") = 0 Then
                err = AppendError(err, "Invalid area code '" & areaCode & "' after '971'")
                Debug.Print "   - Error: Area code check failed. Area code was '" & areaCode & "'."
            End If
        End If
    ElseIf left(digits, Len(prefix0)) = prefix0 Then
        If Len(digits) = 9 And left(digits, 2) = "05" Then
            validAreaCodes = "5"
        Else
            validAreaCodes = "2,3,4,6,7,9"
        End If

        If Len(digits) <> 9 Then
            err = AppendError(err, "Landline ('0' prefix) should be 9 digits long")
            Debug.Print "   - Error: Length check failed for '0' prefix. Expected 9, got " & Len(digits) & "."
        Else
            areaCode = Mid(digits, 2, 1)
            If InStr("," & validAreaCodes & ",", "," & areaCode & ",") = 0 Then
                err = AppendError(err, "Invalid area code '" & areaCode & "' after '0'")
                Debug.Print "   - Error: Area code check failed. Area code was '" & areaCode & "'."
            End If
        End If
    Else
        err = AppendError(err, "Landline prefix is invalid (must be '971' or '0')")
        Debug.Print "   - Error: Prefix check failed. Neither '971' nor '0' found."
    End If

    Debug.Print "   - Returning error string: '" & err & "'"
    ValidateLandline = err
End Function

'================================================================================================ Name Validation
' Validates First Name (E) and Last Name (G).
Sub ValidateNames(ws As Worksheet, R As Long, ByRef rowError As String)
    Dim fName As String, lName As String
    fName = Trim(ws.Cells(R, 5).Value)
    lName = Trim(ws.Cells(R, 7).Value)
   
    If fName = "" Then
        ws.Cells(R, 5).Interior.Color = vbYellow
        rowError = AppendError(rowError, "No First Name")
    Else
        ws.Cells(R, 5).Interior.ColorIndex = xlNone
    End If
   
    If lName = "" Then
        If InStr(fName, " ") > 0 Then
            ws.Cells(R, 5).Interior.Color = vbYellow
            rowError = AppendError(rowError, "Last Name In Wrong Place")
        Else
            ws.Cells(R, 7).Interior.Color = vbYellow
            rowError = AppendError(rowError, "No Last Name")
        End If
    Else
        ws.Cells(R, 7).Interior.ColorIndex = xlNone
    End If
End Sub

'================================================================================================ Nationality and Demographic Validation
' Validates Nationality (O) and Demographic (M).
Sub ValidateNationalityAndDemographic(ws As Worksheet, R As Long, ByRef rowError As String, wsLookup As Worksheet)
    Dim nationalityValue As String, demographicValue As String
    nationalityValue = Trim(ws.Cells(R, 15).Value)
    demographicValue = Trim(ws.Cells(R, 13).Value)
   
    If nationalityValue = "" Then
        ws.Cells(R, 15).Interior.Color = vbYellow
        rowError = AppendError(rowError, "No Nationality")
    Else
        ws.Cells(R, 15).Interior.ColorIndex = xlNone
    End If
   
    If demographicValue = "" Then
        ws.Cells(R, 13).Interior.Color = vbYellow
        rowError = AppendError(rowError, "No Demographic")
    Else
        ws.Cells(R, 13).Interior.ColorIndex = xlNone
    End If
   
    If nationalityValue <> "" And demographicValue <> "" Then
        If Not IsNationalityValidForDemographic(nationalityValue, demographicValue, wsLookup) Then
            ws.Cells(R, 15).Interior.Color = vbYellow
            ws.Cells(R, 13).Interior.Color = vbYellow
            rowError = AppendError(rowError, " Nationality: '" & nationalityValue & "' doesnt belong to this Demographic: '" & demographicValue & "'.")
        End If
    End If
End Sub

' Helper function to validate Nationality against a Demographic
Function IsNationalityValidForDemographic(nationality As String, demographic As String, wsLookup As Worksheet) As Boolean
    Dim rngDemographicHeader As Range
    Dim rngNationalityCell As Range
    Dim isValid As Boolean
   
    isValid = False
   
    If nationality <> "" And demographic <> "" Then
        Set rngDemographicHeader = wsLookup.Rows(1).Find(What:=demographic, LookIn:=xlValues, LookAt:=xlWhole)
       
        If Not rngDemographicHeader Is Nothing Then
            Set rngNationalityCell = wsLookup.Range(wsLookup.Cells(2, rngDemographicHeader.Column), wsLookup.Cells(wsLookup.Rows.Count, rngDemographicHeader.Column)).Find(What:=nationality, LookIn:=xlValues, LookAt:=xlWhole)
            If Not rngNationalityCell Is Nothing Then
                isValid = True
            End If
        End If
    End If
   
    IsNationalityValidForDemographic = isValid
End Function

'================================================================================================ Address Validation
' Validates Address columns AC and AD.
' At least one of the two address columns must contain a value.
Sub ValidateAddress(ws As Worksheet, R As Long, ByRef rowError As String)
    Dim address1 As String
    Dim address2 As String

    address1 = Trim(CStr(ws.Cells(R, 29).Value)) ' Column AC
    address2 = Trim(CStr(ws.Cells(R, 30).Value)) ' Column AD

    If address1 = "" And address2 = "" Then
        ws.Cells(R, 29).Interior.Color = vbYellow
        ws.Cells(R, 30).Interior.Color = vbYellow
        rowError = AppendError(rowError, "missing address")
    Else
        ws.Cells(R, 29).Interior.ColorIndex = xlNone
        ws.Cells(R, 30).Interior.ColorIndex = xlNone
    End If
End Sub

'================================================================================================ Customer ID and DOB Validation
' Validates UAE Customer ID (K) and DOB (J).
Sub ValidateCustomerIDAndDOB(ws As Worksheet, R As Long, ByRef rowError As String)
    Dim idVal As String, idErr As String, idNum As String, dashCount As Long, idYear As String
    Dim dobVal As String, dobDig As String, dobYear As String
    Dim expectedDashes As Long: expectedDashes = 3
    Dim expectedDigits As Long: expectedDigits = 15
    Dim missingDashes As Long, extraDashes As Long
    Dim missingDigits As Long, extraDigits As Long
   
    idVal = Trim(ws.Cells(R, 11).Value)
    idErr = ""
   
    If idVal = "" Or UCase(idVal) Like "N/A" Or UCase(idVal) Like "N\\A" Or UCase(idVal) = "NA" Then
        idErr = "No ID"
        
        ' New check for short IDs
    ElseIf Len(idVal) < 10 Then
        idErr = "Invalid ID"
    Else
        idNum = ExtractDigits(idVal)
        dashCount = UBound(Split(idVal, "-"))
       
        ' Check for dashes
        missingDashes = expectedDashes - dashCount
        extraDashes = dashCount - expectedDashes
        If missingDashes > 0 Then
            idErr = AppendError(idErr, "ID Missing " & missingDashes & " dashes")
        ElseIf extraDashes > 0 Then
            idErr = AppendError(idErr, "ID has " & extraDashes & " extra dashes(s)")
        End If
       
        ' Check for digits
        missingDigits = expectedDigits - Len(idNum)
        extraDigits = Len(idNum) - expectedDigits
        If missingDigits > 0 Then
            idErr = AppendError(idErr, "ID Missing " & missingDigits & " digit(s)")
        ElseIf extraDigits > 0 Then
            idErr = AppendError(idErr, "ID has " & extraDigits & " extra digit(s)")
        End If
       
        If left(idNum, 3) <> "784" Then idErr = AppendError(idErr, "ID does not start with 784")

        If dashCount >= 1 And UBound(Split(idVal, "-")) >= 1 Then
            Dim idParts As Variant
            idParts = Split(idVal, "-")
            If UBound(idParts) >= 1 Then
                idYear = Mid(idParts(1), 1, 4)
            End If
        End If
    End If
   
    dobVal = Trim(ws.Cells(R, 10).Value)
    dobDig = ExtractDigits(dobVal)
    If Len(dobDig) >= 4 Then dobYear = Mid(dobDig, Len(dobDig) - 3, 4)
   
    If dobVal = "" Or Len(dobDig) < 8 Then
        ws.Cells(R, 10).Interior.Color = vbYellow
        rowError = AppendError(rowError, "Missing date of birth")
    Else
        ws.Cells(R, 10).Interior.ColorIndex = xlNone
    End If
   
    If idYear <> "" And dobYear <> "" And idYear <> dobYear Then
        idErr = AppendError(idErr, "ID year (" & idYear & ") does not match DOB year (" & dobYear & ")")
    End If
   
    ws.Cells(R, 11).Interior.Color = IIf(idErr <> "", vbYellow, xlNone)
    If idErr <> "" Then rowError = AppendError(rowError, idErr)
End Sub

' Determines the final status of the row (ALL CORRECT or an error message).
Sub SetFinalRowStatus(ws As Worksheet, R As Long, errorCol As Long, ByRef rowError As String)
    Dim allIgnorableForCorrect As Boolean
    Dim tempErrors() As String
   
    If rowError <> "" Then
        tempErrors = Split(rowError, "   |||   ")
        If UBound(tempErrors) = 0 And InStr(tempErrors(0), "No Phone") > 0 Then
            allIgnorableForCorrect = True
        End If
    End If
   
    If rowError = "" Or allIgnorableForCorrect Then
        ws.Cells(R, errorCol).Value = "ALL CORRECT"
        ws.Cells(R, errorCol).Interior.Color = RGB(144, 238, 144)    ' light green
    Else
        ws.Cells(R, errorCol).Value = rowError
        ws.Cells(R, errorCol).Interior.Color = vbYellow
    End If
End Sub

'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
'                                                         HELPER FUNCTIONS
'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX

'================================================================================================ Error Appending
' Appends a new error message to an existing string.
Function AppendError(current As String, newError As String) As String
    If current = "" Then
        AppendError = newError
    Else
        AppendError = current & "   |||   " & newError
    End If
End Function

'================================================================================================ Duplicate Deletion
' Deletes duplicate enquiries based on column p, keeping the latest one.
Sub DeleteDuplicateEnquiries(ws As Worksheet)
    Dim lastRow As Long, i As Long
    Dim uniqueEnquiries As Object, cellValue As String
   
    Set uniqueEnquiries = CreateObject("Scripting.Dictionary")
    'Debug.Print "DeleteDuplicateEnquiries: Starting duplicate deletion."
   
    lastRow = ws.Cells(ws.Rows.Count, 16).End(xlUp).Row
   
    For i = lastRow To 2 Step -1
        cellValue = Trim(CStr(ws.Cells(i, 16).Value))
        If cellValue <> "" Then
            If uniqueEnquiries.Exists(cellValue) Then
                ws.Rows(i).Delete
                'Debug.Print "Deleted duplicate enquiry '" & cellValue & "' from row " & i
            Else
                uniqueEnquiries.Add cellValue, i
                'Debug.Print "Added unique enquiry '" & cellValue & "' from row " & i
            End If
        End If
    Next i
End Sub

'================================================================================================ Email Lookup
' Looks up the email address for a given username.
Function GetUserEmail(userName As String) As String
    Dim wbLookup As Workbook, wsLookup As Worksheet
    Dim lastRowLookup As Long, foundRange As Range
    Dim emailAddress As String
   
    On Error GoTo ErrorHandler
   
    Set wbLookup = Workbooks.Open(Filename:=EMAIL_LOOKUP_FILE_PATH, ReadOnly:=True)
    Set wsLookup = wbLookup.Sheets(EMAIL_LOOKUP_SHEET_NAME)
   
    lastRowLookup = wsLookup.Cells(wsLookup.Rows.Count, "A").End(xlUp).Row
    Set foundRange = wsLookup.Range("A2:A" & lastRowLookup).Find( _
        What:=userName, _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        MatchCase:=False)
   
    If Not foundRange Is Nothing Then
        emailAddress = Trim(CStr(foundRange.Offset(0, 1).Value))
        'Debug.Print "GetUserEmail: Found email '" & emailAddress & "' for user '" & userName & "'"
    Else
        emailAddress = ""
        'Debug.Print "GetUserEmail: Email not found for user '" & userName & "'"
    End If
   
    wbLookup.Close SaveChanges:=False
    GetUserEmail = emailAddress
    Exit Function

ErrorHandler:
    'Debug.Print "GetUserEmail: ERROR - " & err.Description
    MsgBox "Error accessing email lookup file: " & EMAIL_LOOKUP_FILE_PATH & vbCrLf & _
           "Please ensure the file exists.", vbCritical
    If Not wbLookup Is Nothing Then
        On Error Resume Next
        wbLookup.Close SaveChanges:=False
    End If
    GetUserEmail = ""
End Function
Function GetUserCC(userName As String) As String
    Dim wbLookup As Workbook, wsLookup As Worksheet
    Dim lastRowLookup As Long, foundRange As Range

    On Error GoTo ErrorHandler

    Set wbLookup = Workbooks.Open(Filename:=EMAIL_LOOKUP_FILE_PATH, ReadOnly:=True)
    Set wsLookup = wbLookup.Sheets(EMAIL_LOOKUP_SHEET_NAME)

    lastRowLookup = wsLookup.Cells(wsLookup.Rows.Count, "A").End(xlUp).Row
    Set foundRange = wsLookup.Range("A2:A" & lastRowLookup).Find( _
        What:=userName, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)

    If Not foundRange Is Nothing Then
        GetUserCC = Trim(CStr(foundRange.Offset(0, 2).Value))
    Else
        GetUserCC = ""
    End If

    wbLookup.Close SaveChanges:=False
    Exit Function

ErrorHandler:
    If Not wbLookup Is Nothing Then wbLookup.Close SaveChanges:=False
    GetUserCC = ""
End Function


'================================================================================================ Email Generation
' Subroutine to Send Emails to Users with Errors
' Reads errors from the sheet and saves personalized emails to Outlook Drafts.
Sub SendErrorNotificationEmails(ws As Worksheet)
    Dim lastRow As Long, R As Long
    Dim nameColB As Long: nameColB = 2                          ' Column B
    Dim nameColAB As Long: nameColAB = 28                         ' Column AB
    Dim errorsCol As Long: errorsCol = 31                         ' Column AE
    Dim enquiryCol As Long: enquiryCol = 27                       ' Column AA
    Dim magicNumberCol As Long: magicNumberCol = 16
    Dim dictUsers As Object, userNameForGrouping As Variant
    Dim enquiryNumber As Variant, errorMessage As String
    Dim magicNumber As String
    Dim outlookApp As Object, mailItem As Object, userEmail As String
    Dim oRecip As Object
    Dim usersWithoutEmail As String
    Dim emailsSaved As Long: emailsSaved = 0

    Set dictUsers = CreateObject("Scripting.Dictionary")
    'Debug.Print "SendErrorNotificationEmails: Starting email notification process."
    usersWithoutEmail = ""
   
    lastRow = ws.Cells(ws.Rows.Count, errorsCol).End(xlUp).Row
   
    For R = 2 To lastRow
        Dim nameInColB As String, nameInColAB As String
        nameInColB = Trim(CStr(ws.Cells(R, nameColB).Value))
        nameInColAB = Trim(CStr(ws.Cells(R, nameColAB).Value))
        enquiryNumber = Trim(CStr(ws.Cells(R, enquiryCol).Value))
        errorMessage = Trim(CStr(ws.Cells(R, errorsCol).Value))
       
        magicNumber = Trim(CStr(ws.Cells(R, magicNumberCol).Value))
       
        If errorMessage <> "" And UCase(errorMessage) <> "ALL CORRECT" And UCase(errorMessage) <> "COMPANY" And UCase(errorMessage) <> "VIP" Then
            If nameInColB = "Ab" Or nameInColB = "a" Then
                userNameForGrouping = nameInColB
            Else
                userNameForGrouping = nameInColAB
            End If
           
            If Not dictUsers.Exists(userNameForGrouping) Then
                Set dictUsers(userNameForGrouping) = CreateObject("Scripting.Dictionary")
            End If
            
            ' MODIFIED: We now use the Magic Number as the key for the inner dictionary.
            On Error Resume Next
            ' Add a new entry for the magic number.
            ' The value is an array containing the enquiry number and the error message.
            dictUsers(userNameForGrouping).Add magicNumber, Array(enquiryNumber, errorMessage)
            If err.Number <> 0 Then
                ' If the magic number already exists, append the new error message to the existing one.
                Dim existingData As Variant
                existingData = dictUsers(userNameForGrouping).item(magicNumber)
                dictUsers(userNameForGrouping).item(magicNumber) = Array(existingData(0), existingData(1) & "   |||   " & errorMessage)
                err.Clear
            End If
            On Error GoTo 0
        End If
    Next R
   
    If dictUsers.Count = 0 Then
        MsgBox "No errors found to save as drafts.", vbInformation
        Exit Sub
    End If
   
    On Error GoTo ErrorHandlerOutlook
    Set outlookApp = CreateObject("Outlook.Application")
   
    For Each userNameForGrouping In dictUsers.Keys
        userEmail = GetUserEmail(CStr(userNameForGrouping))
        If userEmail <> "" Then
            Set mailItem = outlookApp.CreateItem(0)
            With mailItem
               Set oRecip = .Recipients.Add(userEmail)
                oRecip.Resolve
                Dim ccEmail As String
                ccEmail = GetUserCC(CStr(userNameForGrouping))
                If ccEmail <> "" Then
                    Dim oCCRecip As Object
                    Set oCCRecip = .Recipients.Add(ccEmail)
                    oCCRecip.Type = 2  ' olCC
                    oCCRecip.Resolve
                End If
                .Subject = "Review of Customer Information Collection"
                .htmlBody = GetEmailBody(CStr(userNameForGrouping), dictUsers(userNameForGrouping))
                .Save
                emailsSaved = emailsSaved + 1
                DoEvents
                Application.Wait Now + TimeValue("00:00:01")
            End With
        Else
            If usersWithoutEmail = "" Then
                usersWithoutEmail = userNameForGrouping
            Else
                usersWithoutEmail = usersWithoutEmail & vbCrLf & userNameForGrouping
            End If
        End If
    Next userNameForGrouping
   
    Dim finalMsg As String
    finalMsg = emailsSaved & " email(s) have been saved to your Outlook Drafts folder."
    
    If usersWithoutEmail <> "" Then
        finalMsg = finalMsg & vbCrLf & vbCrLf & "The following users do not have an email address in the LookUpData.xlsx file and no email drafts were created for them:" & vbCrLf & usersWithoutEmail
    End If
    
    MsgBox finalMsg, vbInformation, "Email Notification Summary"
       
        Exit Sub
       
ErrorHandlerOutlook:
        MsgBox "An error occurred with Outlook. Make sure Outlook is installed.", vbCritical
    End Sub

' Helper function to generate the HTML email body.
' MODIFIED: This now loops through the Magic Numbers as the primary key.
Function GetEmailBody(userName As String, errorDict As Object) As String
    Dim htmlBody As String
    Dim magicNumber As Variant
    Dim errorData As Variant
    Dim enquiryNumber As String
    Dim originalErrorsString As String
    Dim errorParts As Variant
    Dim singleError As Variant
   
    htmlBody = "<!DOCTYPE html>" & _
               "<html>" & _
               "<head>" & _
               "   <meta http-equiv='Content-Type' content='text/html; charset=utf-8'>" & _
               "   <meta name='viewport' content='width=device-width, initial-scale=1.0'>" & _
               "   <title>Customer Information Review</title>" & _
               "   <style type='text/css'>" & _
               "     body { font-family: Arial, sans-serif; font-size: 11pt; line-height: 1.5; }" & _
               "     ul { list-style-type: disc; margin-left: 20px; }" & _
               "     li { margin-bottom: 5px; }" & _
               "     b { font-weight: bold; }" & _
               "   </style>" & _
               "</head>" & _
               "<body style='font-family: Arial, sans-serif; font-size: 11pt; line-height: 1.5;'>" & _
               "Dear Team,<br><br>" & _
               "I hope you are doing well.<br><br>" & _
               "Some details in the client information you submitted are missing or incorrect. This is a reminder to fix them if you have not done so already.<br>" & _
               "Best regards,<br><br>" & _
               "<table border='1' cellpadding='5' cellspacing='0' style='border-collapse: collapse; width: 100%;'>" & _
               "<tr style='background-color:#f2f2f2;'><th>Magic Number</th><th>Enquiry Number</th><th>Errors</th><th>Username</th></tr>"
   
            For Each magicNumber In errorDict.Keys
                errorData = errorDict(magicNumber)
                enquiryNumber = errorData(0)
                originalErrorsString = errorData(1)
            
                errorParts = Split(originalErrorsString, "   |||   ")
            
                htmlBody = htmlBody & "<tr><td>" & magicNumber & "</td><td>" & enquiryNumber & "</td><td><ul>"
            
                For Each singleError In errorParts
                    If Trim(singleError) <> "" Then
                        htmlBody = htmlBody & "<li>" & Trim(singleError) & "</li>"
                    End If
                Next singleError
            
                htmlBody = htmlBody & "</ul></td><td>" & userName & "</td></tr>"
            Next magicNumber
   
    htmlBody = htmlBody & "</table><br><br>" & _
                        "(Please note that even if it was not, you who has created the profile and made the mistake you must still check update and correct customer information at every possible opportunity including before test drives.)<br><br>" & _
                        "</body>" & _
                        "</html>"
   
    GetEmailBody = htmlBody
End Function

'================================================================================================ Digit Extraction
' Returns only the numeric characters from the string.
Function ExtractDigits(s As String) As String
    Dim i As Long, res As String, ch As String
    res = ""
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch Like "[0-9]" Then res = res & ch
    Next i
    ExtractDigits = res
End Function

'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
'                                                         DATA ANALYSIS MACRO
'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
' Creates a new sheet and performs a detailed data analysis
' on the validated data, excluding "COMPANY" AND "VIP entries.
' Calculates metrics based on individual error entries.
'
' MODIFIED: Updated the Split delimiter to match the AppendError function.
'=================================================================================================================================================================================================================================================
Sub PerformDataAnalysis(wsData As Worksheet)
    Dim wsAnalysis As Worksheet
    Dim lastRowData As Long
    Dim R As Long                                           ' Loop counter for data rows

    Dim errorCol As Long: errorCol = 31                     ' Column AE (Errors)
    Dim nameColB As Long: nameColB = 2                      ' Column B (Salesman Name)
    Dim nameColAB As Long: nameColAB = 28                   ' Column AB (Username)

    Dim totalProfilesAnalyzed As Long
    Dim totalCorrectProfiles As Long
    Dim totalProfilesWithAnyError As Long
    Dim totalIndividualErrorsCount As Long
    Dim totalValidationAreasConsidered As Long
    Const NUM_VALIDATION_AREAS_PER_PROFILE As Long = 8

    Dim dictSalesmanErrors As Object
    Dim dictSalesmanCorrectProfiles As Object
    Dim dictIndividualErrors As Object

    Dim currentErrors As String
    Dim nameInColB As String, nameInColAB As String, userNameForGrouping As String
    Dim errorParts As Variant
    Dim singleError As Variant
    Dim salesmanName As Variant
    Dim sCorrectProfiles As Long
    Dim sErrorProfiles As Long
    Dim sTotalProfiles As Long
    Dim sIndividualErrors As Long
    Dim sValidationAreas As Long
    Dim sCorrectEntries As Long
    Dim sErrorsOnlyProfileCount As Long
    Dim sIndividualErrorsOnly As Long
    Dim sTotalProfilesOnlyErrors As Long
    Dim sValidationAreasOnlyErrors As Long
    Dim sCorrectEntriesOnlyErrors As Long
    Dim tempErrors As String
    Dim tempUser As String
    Dim trimmedError As String

    Set dictSalesmanErrors = CreateObject("Scripting.Dictionary")
    Set dictSalesmanCorrectProfiles = CreateObject("Scripting.Dictionary")
    Set dictIndividualErrors = CreateObject("Scripting.Dictionary")

    lastRowData = wsData.Cells(wsData.Rows.Count, errorCol).End(xlUp).Row
   
    On Error Resume Next
    Application.DisplayAlerts = False
    Set wsAnalysis = ThisWorkbook.Sheets("Data Analysis Report")
    If wsAnalysis Is Nothing Then
        Set wsAnalysis = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsAnalysis.Name = "Data Analysis Report"
    Else
        wsAnalysis.Cells.ClearContents
    End If
    Application.DisplayAlerts = True
    On Error GoTo 0

    For R = 2 To lastRowData
        currentErrors = Trim(CStr(wsData.Cells(R, errorCol).Value))
       
        nameInColB = Trim(CStr(wsData.Cells(R, nameColB).Value))
        nameInColAB = Trim(CStr(wsData.Cells(R, nameColAB).Value))

        If nameInColB = "ab" Or nameInColB = "a" Then
            userNameForGrouping = nameInColB
        Else
            userNameForGrouping = nameInColAB
        End If

        If UCase(currentErrors) = "COMPANY" Then
            GoTo NextRowAnalysis
        End If
        
        
        If UCase(currentErrors) = "VIP" Then
            GoTo NextRowAnalysis
        End If


        totalProfilesAnalyzed = totalProfilesAnalyzed + 1
        totalValidationAreasConsidered = totalValidationAreasConsidered + NUM_VALIDATION_AREAS_PER_PROFILE

        If UCase(currentErrors) = "ALL CORRECT" Then
            totalCorrectProfiles = totalCorrectProfiles + 1
            If Not dictSalesmanCorrectProfiles.Exists(userNameForGrouping) Then
                dictSalesmanCorrectProfiles.Add userNameForGrouping, 1
            Else
                dictSalesmanCorrectProfiles(userNameForGrouping) = dictSalesmanCorrectProfiles(userNameForGrouping) + 1
            End If
        Else
            totalProfilesWithAnyError = totalProfilesWithAnyError + 1

            errorParts = Split(currentErrors, "   |||   ")
            For Each singleError In errorParts
                trimmedError = Trim(CStr(singleError))
                If trimmedError <> "" Then
                    totalIndividualErrorsCount = totalIndividualErrorsCount + 1

                    If InStr(trimmedError, "Phone") > 0 Or InStr(trimmedError, "No phone") > 0 Then
                        trimmedError = "Phone Issues"
                    ElseIf InStr(trimmedError, "First Name") > 0 Or InStr(trimmedError, "Last Name") > 0 Then
                        trimmedError = "Name Issues"
                    ElseIf InStr(trimmedError, "ID") > 0 Then
                        trimmedError = "Customer ID Issues"
                    ElseIf InStr(trimmedError, "date of birth") > 0 Or InStr(trimmedError, "DOB") > 0 Then
                        trimmedError = "Date of Birth Issues"
                    ElseIf InStr(trimmedError, "Nationality") > 0 Or InStr(trimmedError, "Demographic") > 0 Then
                        trimmedError = "Nationality/Demographic Issues"
                    ElseIf InStr(1, trimmedError, "missing address", vbTextCompare) > 0 Then
                        trimmedError = "Address Issues"
                    End If

                    If Not dictIndividualErrors.Exists(trimmedError) Then
                        dictIndividualErrors.Add trimmedError, 1
                    Else
                        dictIndividualErrors(trimmedError) = dictIndividualErrors(trimmedError) + 1
                    End If

                    If Not dictSalesmanErrors.Exists(userNameForGrouping) Then
                        dictSalesmanErrors.Add userNameForGrouping, 1
                    Else
                        dictSalesmanErrors(userNameForGrouping) = dictSalesmanErrors(userNameForGrouping) + 1
                    End If
                End If
            Next singleError
        End If
NextRowAnalysis:
    Next R

    Dim totalIndividualCorrectEntries As Long
    totalIndividualCorrectEntries = totalValidationAreasConsidered - totalIndividualErrorsCount

    Dim pctProfilesAllCorrect As Double
    Dim pctProfilesWithAnyError As Double
    Dim pctIndividualCorrectEntries As Double
    Dim pctIndividualErrors As Double

    If totalProfilesAnalyzed > 0 Then
        pctProfilesAllCorrect = totalCorrectProfiles / totalProfilesAnalyzed
        pctProfilesWithAnyError = totalProfilesWithAnyError / totalProfilesAnalyzed
    Else
        pctProfilesAllCorrect = 0
        pctProfilesWithAnyError = 0
    End If

    If totalValidationAreasConsidered > 0 Then
        pctIndividualCorrectEntries = totalIndividualCorrectEntries / totalValidationAreasConsidered
        pctIndividualErrors = totalIndividualErrorsCount / totalValidationAreasConsidered
    Else
        pctIndividualCorrectEntries = 0
        pctIndividualErrors = 0
    End If

    Dim startRow As Long: startRow = 1
    Dim currentColumn As Long: currentColumn = 1

    With wsAnalysis

        .Cells(startRow, currentColumn).Value = "Overall Summary (Excluding 'COMPANY' and 'VIP' Profiles)"
        .Cells(startRow, currentColumn + 1).Value = "Value"
        .Range(.Cells(startRow, currentColumn), .Cells(startRow, currentColumn + 1)).Font.Bold = True

        .Cells(startRow + 1, currentColumn).Value = "Total Profiles Analyzed:"
        .Cells(startRow + 1, currentColumn + 1).Value = totalProfilesAnalyzed

        .Cells(startRow + 2, currentColumn).Value = "Total 'ALL CORRECT' Profiles:"
        .Cells(startRow + 2, currentColumn + 1).Value = totalCorrectProfiles

        .Cells(startRow + 3, currentColumn).Value = "Total Profiles with ANY Error:"
        .Cells(startRow + 3, currentColumn + 1).Value = totalProfilesWithAnyError

        .Cells(startRow + 4, currentColumn).Value = "% 'ALL CORRECT' Profiles (of Analyzed):"
        .Cells(startRow + 4, currentColumn + 1).Value = pctProfilesAllCorrect
        .Cells(startRow + 4, currentColumn + 1).NumberFormat = "0.00%"

        .Cells(startRow + 5, currentColumn).Value = "% Profiles with ANY Error (of Analyzed):"
        .Cells(startRow + 5, currentColumn + 1).Value = pctProfilesWithAnyError
        .Cells(startRow + 5, currentColumn + 1).NumberFormat = "0.00%"

        .Cells(startRow + 7, currentColumn).Value = "Calculation Explained: (Total Profiles (excl. Company) = # ALL CORRECT + # WITH ANY ERROR)"

        .Cells(startRow + 9, currentColumn).Value = "Total Individual Validation Points Considered:"
        .Cells(startRow + 9, currentColumn + 1).Value = totalValidationAreasConsidered

        .Cells(startRow + 10, currentColumn).Value = "Total Individual Errors Found:"
        .Cells(startRow + 10, currentColumn + 1).Value = totalIndividualErrorsCount

        .Cells(startRow + 11, currentColumn).Value = "Total Individual Correct Entries Found:"
        .Cells(startRow + 11, currentColumn + 1).Value = totalIndividualCorrectEntries

        .Cells(startRow + 12, currentColumn).Value = "% Individual Correct Entries (of Total Points):"
        .Cells(startRow + 12, currentColumn + 1).Value = pctIndividualCorrectEntries
        .Cells(startRow + 12, currentColumn + 1).NumberFormat = "0.00%"

        .Cells(startRow + 13, currentColumn).Value = "% Individual Errors (of Total Points):"
        .Cells(startRow + 13, currentColumn + 1).Value = pctIndividualErrors
        .Cells(startRow + 13, currentColumn + 1).NumberFormat = "0.00%"

        .Cells(startRow + 15, currentColumn).Value = "Calculation Explained: (Total Points = # Analyzed Profiles * " & NUM_VALIDATION_AREAS_PER_PROFILE & " validation areas per profile)"
        .Cells(startRow + 16, currentColumn).Value = "(Total Correct Entries = Total Points - Total Individual Errors)"



        currentColumn = 5

        .Cells(startRow, currentColumn).Value = "Salesman Name"
        .Cells(startRow, currentColumn + 1).Value = "Perfect Profiles"
        .Cells(startRow, currentColumn + 2).Value = "Profiles w/ Errors"
        .Cells(startRow, currentColumn + 3).Value = "Total Profiles"
        .Cells(startRow, currentColumn + 4).Value = "Individual Errors"
        .Cells(startRow, currentColumn + 5).Value = "Individual Correct"
        .Cells(startRow, currentColumn + 6).Value = "Personal Accuracy %"
        .Cells(startRow, currentColumn + 7).Value = "% of All Errors"
        .Cells(startRow, currentColumn + 8).Value = "% of All Correct"
        .Range(.Cells(startRow, currentColumn), .Cells(startRow, currentColumn + 8)).Font.Bold = True

        Dim currentRowForSalesman As Long: currentRowForSalesman = startRow + 1

        For Each salesmanName In dictSalesmanCorrectProfiles.Keys
            sCorrectProfiles = dictSalesmanCorrectProfiles(salesmanName)
            sIndividualErrors = 0
            If dictSalesmanErrors.Exists(salesmanName) Then
                sIndividualErrors = dictSalesmanErrors(salesmanName)
            End If

            sErrorProfiles = 0
            For R = 2 To lastRowData
                tempErrors = Trim(CStr(wsData.Cells(R, errorCol).Value))
               
                nameInColB = Trim(CStr(wsData.Cells(R, nameColB).Value))
                nameInColAB = Trim(CStr(wsData.Cells(R, nameColAB).Value))

                If nameInColB = "AB" Or nameInColB = "a" Then
                    tempUser = nameInColB
                Else
                    tempUser = nameInColAB
                End If

                If tempUser = salesmanName And UCase(tempErrors) <> "COMPANY" And UCase(tempErrors) <> "ALL CORRECT" And UCase(tempErrors) <> "VIP" Then
                    sErrorProfiles = sErrorProfiles + 1
                End If
            Next R

            sTotalProfiles = sCorrectProfiles + sErrorProfiles
            sValidationAreas = sTotalProfiles * NUM_VALIDATION_AREAS_PER_PROFILE
            sCorrectEntries = sValidationAreas - sIndividualErrors

            .Cells(currentRowForSalesman, currentColumn).Value = salesmanName
            .Cells(currentRowForSalesman, currentColumn + 1).Value = sCorrectProfiles
            .Cells(currentRowForSalesman, currentColumn + 2).Value = sErrorProfiles
            .Cells(currentRowForSalesman, currentColumn + 3).Value = sTotalProfiles
            .Cells(currentRowForSalesman, currentColumn + 4).Value = sIndividualErrors
            .Cells(currentRowForSalesman, currentColumn + 5).Value = sCorrectEntries

            If sValidationAreas > 0 Then
                .Cells(currentRowForSalesman, currentColumn + 6).Value = sCorrectEntries / sValidationAreas
                .Cells(currentRowForSalesman, currentColumn + 6).NumberFormat = "0.00%"
            Else
                .Cells(currentRowForSalesman, currentColumn + 6).Value = "N/A"
            End If
            
            If totalIndividualErrorsCount > 0 Then
                .Cells(currentRowForSalesman, currentColumn + 7).Value = sIndividualErrors / totalIndividualErrorsCount
                .Cells(currentRowForSalesman, currentColumn + 7).NumberFormat = "0.00%"
            Else
                .Cells(currentRowForSalesman, currentColumn + 7).Value = "0.00%"
            End If
            
            If totalIndividualCorrectEntries > 0 Then
                .Cells(currentRowForSalesman, currentColumn + 8).Value = sCorrectEntries / totalIndividualCorrectEntries
                .Cells(currentRowForSalesman, currentColumn + 8).NumberFormat = "0.00%"
            Else
                .Cells(currentRowForSalesman, currentColumn + 8).Value = "0.00%"
            End If
            currentRowForSalesman = currentRowForSalesman + 1
        Next salesmanName

        For Each salesmanName In dictSalesmanErrors.Keys
            If Not dictSalesmanCorrectProfiles.Exists(salesmanName) Then
                sIndividualErrorsOnly = dictSalesmanErrors(salesmanName)

                sErrorsOnlyProfileCount = 0
                For R = 2 To lastRowData
                    tempErrors = Trim(CStr(wsData.Cells(R, errorCol).Value))
                   
                    nameInColB = Trim(CStr(wsData.Cells(R, nameColB).Value))
                    nameInColAB = Trim(CStr(wsData.Cells(R, nameColAB).Value))

                    If nameInColB = "ab" Or nameInColB = "a" Then
                        tempUser = nameInColB
                    Else
                        tempUser = nameInColAB
                    End If

                    If tempUser = salesmanName And UCase(tempErrors) <> "COMPANY" And UCase(tempErrors) <> "ALL CORRECT" And UCase(tempErrors) <> "VIP" Then
                        sErrorsOnlyProfileCount = sErrorsOnlyProfileCount + 1
                    End If
                Next R

                sTotalProfilesOnlyErrors = sErrorsOnlyProfileCount
                sValidationAreasOnlyErrors = sTotalProfilesOnlyErrors * NUM_VALIDATION_AREAS_PER_PROFILE
                sCorrectEntriesOnlyErrors = sValidationAreasOnlyErrors - sIndividualErrorsOnly

                .Cells(currentRowForSalesman, currentColumn).Value = salesmanName
                .Cells(currentRowForSalesman, currentColumn + 1).Value = 0
                .Cells(currentRowForSalesman, currentColumn + 2).Value = sErrorsOnlyProfileCount
                .Cells(currentRowForSalesman, currentColumn + 3).Value = sTotalProfilesOnlyErrors
                .Cells(currentRowForSalesman, currentColumn + 4).Value = sIndividualErrorsOnly
                .Cells(currentRowForSalesman, currentColumn + 5).Value = sCorrectEntriesOnlyErrors
                If sValidationAreasOnlyErrors > 0 Then
                    .Cells(currentRowForSalesman, currentColumn + 6).Value = sCorrectEntriesOnlyErrors / sValidationAreasOnlyErrors
                    .Cells(currentRowForSalesman, currentColumn + 6).NumberFormat = "0.00%"
                Else
                    .Cells(currentRowForSalesman, currentColumn + 6).Value = "N/A"
                End If
                
                If totalIndividualErrorsCount > 0 Then
                    .Cells(currentRowForSalesman, currentColumn + 7).Value = sIndividualErrorsOnly / totalIndividualErrorsCount
                    .Cells(currentRowForSalesman, currentColumn + 7).NumberFormat = "0.00%"
                Else
                    .Cells(currentRowForSalesman, currentColumn + 7).Value = "0.00%"
                End If
                
                If totalIndividualCorrectEntries > 0 Then
                    .Cells(currentRowForSalesman, currentColumn + 8).Value = sCorrectEntriesOnlyErrors / totalIndividualCorrectEntries
                    .Cells(currentRowForSalesman, currentColumn + 8).NumberFormat = "0.00%"
                Else
                    .Cells(currentRowForSalesman, currentColumn + 8).Value = "0.00%"
                End If
                currentRowForSalesman = currentRowForSalesman + 1
            End If
        Next salesmanName
        .Cells(currentRowForSalesman + 1, currentColumn).Value = "Personal Accuracy % = Individual Correct / (Total Profiles * " & NUM_VALIDATION_AREAS_PER_PROFILE & "); % of All Errors/Correct = Contribution to company totals"

        Dim table2Range As Range
        Set table2Range = .Range(.Cells(startRow, currentColumn), .Cells(currentRowForSalesman - 1, currentColumn + 8))
        .ListObjects.Add(xlSrcRange, table2Range, , xlYes).Name = "SalesmanTable"
        .ListObjects("SalesmanTable").TableStyle = "TableStyleMedium6"

        currentColumn = 15

        .Cells(startRow, currentColumn).Value = "Error Type"
        .Cells(startRow, currentColumn + 1).Value = "Count"
        .Range(.Cells(startRow, currentColumn), .Cells(startRow, currentColumn + 1)).Font.Bold = True

        Dim currentRowForErrors As Long: currentRowForErrors = startRow + 1
        Dim sortedKeys As Variant
        Dim key As Variant
        ReDim sortedKeys(0 To dictIndividualErrors.Count - 1)
        Dim i As Long: i = 0
        For Each key In dictIndividualErrors.Keys
            sortedKeys(i) = key
            i = i + 1
        Next key
        Call QuickSortString(sortedKeys, LBound(sortedKeys), UBound(sortedKeys))

        For Each key In sortedKeys
            .Cells(currentRowForErrors, currentColumn).Value = key
            .Cells(currentRowForErrors, currentColumn + 1).Value = dictIndividualErrors(key)
            currentRowForErrors = currentRowForErrors + 1
        Next key

        Dim table3Range As Range
        Set table3Range = .Range(.Cells(startRow, currentColumn), .Cells(currentRowForErrors - 1, currentColumn + 1))
        .ListObjects.Add(xlSrcRange, table3Range, , xlYes).Name = "ErrorTable"
        .ListObjects("ErrorTable").TableStyle = "TableStyleMedium16"
    End With

    On Error Resume Next
    
    Dim table1Range As Range
    Set table1Range = wsAnalysis.Range(wsAnalysis.Cells(1, 1), wsAnalysis.Cells(14, 2))
    wsAnalysis.ListObjects.Add(xlSrcRange, table1Range, , xlYes).Name = "SummaryTable"
    wsAnalysis.ListObjects("SummaryTable").TableStyle = "TableStyleMedium2"
    
    wsAnalysis.ListObjects("SalesmanTable").TableStyle = "TableStyleMedium6"
    wsAnalysis.ListObjects("ErrorTable").TableStyle = "TableStyleMedium16"
    
    On Error GoTo 0

    With wsAnalysis
        .Columns("A:Z").AutoFit
    End With
End Sub

'================================================================================================ Quicksort Helper
' Helper for sorting dictionary keys (needed for sorted error list)
Private Sub QuickSortString(arr As Variant, ByVal left As Long, ByVal right As Long)
    Dim pivot As String
    Dim L As Long
    Dim R As Long

    L = left
    R = right
    pivot = arr((left + right) \ 2)

    Do While L <= R
        Do While arr(L) < pivot And L < right
            L = L + 1
        Loop
        Do While arr(R) > pivot And R > 1
            R = R - 1
        Loop
        If L <= R Then
            Dim temp As String
            temp = arr(L)
            arr(L) = arr(R)
            arr(R) = temp
            L = L + 1
            R = R - 1
        End If
    Loop

    If left < R Then QuickSortString arr, left, R
    If L < right Then QuickSortString arr, L, right
End Sub


















