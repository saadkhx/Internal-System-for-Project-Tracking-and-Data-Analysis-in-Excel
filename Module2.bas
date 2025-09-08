Attribute VB_Name = "Module2"
Sub Logout()
    ' Hide all sheets except the login interface
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Log in" Then

' Completely hide the sheet
            Sheets("Main Page").Visible = xlVeryHidden
Sheets("Wo Followup").Visible = xlVeryHidden
Sheets("GIS Report").Visible = xlVeryHidden
Sheets("Username and Password").Visible = xlVeryHidden
Sheets("Dashboard").Visible = xlVeryHidden
Sheets("InProgressDashboard").Visible = xlVeryHidden
Sheets("ExcutedDashboard").Visible = xlVeryHidden
Sheets("Tables").Visible = xlVeryHidden
Sheets("SearchBox").Visible = xlVeryHidden
Sheets("InProgress").Visible = xlVeryHidden
Sheets("Excuted").Visible = xlVeryHidden
Sheets("Gate Pass").Visible = xlVeryHidden
Sheets("MATERIAL").Visible = xlVeryHidden
        Else
            ws.Visible = xlSheetVisible ' Ensure the login sheet is visible
        End If
    Next ws
    
    ' Clear the username and password fields
    Sheets("Log in").Range("G10").Value = "" ' Clear username
    Sheets("Log in").Range("G12").Value = "" ' Clear password
    
    ' Redirect to the login sheet
    Sheets("Log in").Activate
    MsgBox "logout successfully", vbInformation, "logout"
End Sub
