Option Explicit

Dim xlApp, xlBook, xlSheet, lastRow, lastCol, rng, todayDate, totalClients, savePath, filePath, fileName, folderPath, fso
Dim headerRow, col, dataRng, monthAbbrev, dayPadded, retrievedCol, titleText
Const xlUnchecked = 2 ' Define xlUnchecked constant

'=== Start Excel ===
Set xlApp = CreateObject("Excel.Application")
xlApp.Visible = False

' Ask user to choose file using Excel's FileDialog
With xlApp.FileDialog(3) ' 3 = msoFileDialogFilePicker
    .AllowMultiSelect = False
    .Title = "Select an Excel file"
    .Filters.Clear
    .Filters.Add "Excel Files", "*.xlsx; *.xls"
    If .Show = -1 Then
        filePath = .SelectedItems(1)
    Else
        MsgBox "No file selected. Exiting."
        xlApp.Quit
        WScript.Quit
    End If
End With

Set fso = CreateObject("Scripting.FileSystemObject")
fileName = fso.GetBaseName(filePath)
folderPath = fso.GetParentFolderName(filePath)
savePath = folderPath & "\" & fileName & "_Modified.xlsx"

Set xlBook = xlApp.Workbooks.Open(filePath)
Set xlSheet = xlBook.Sheets(1)

' Unmerge all cells to avoid issues with merged cells
xlSheet.Cells.UnMerge

' Find the header row by looking for "Folder number"
headerRow = 0
For col = 1 To 100 ' Limit to first 100 rows
    If InStr(1, xlSheet.Cells(col, 1).Value & xlSheet.Cells(col, 2).Value, "Folder number", vbTextCompare) > 0 Then
        headerRow = col
        Exit For
    End If
Next

If headerRow = 0 Then
    MsgBox "Header row not found. Exiting."
    xlBook.Close False
    xlApp.Quit
    WScript.Quit
End If

' Delete rows above the header
If headerRow > 1 Then
    xlSheet.Rows("1:" & headerRow - 1).Delete
End If

' Now header is in row 1
' Find last used row/col
lastRow = xlSheet.Cells(xlSheet.Rows.Count, 1).End(-4162).Row   ' xlUp
lastCol = xlSheet.Cells(1, xlSheet.Columns.Count).End(-4159).Column ' xlToLeft

' Remove "Alternate number" column
For col = 1 To lastCol
    If Trim(xlSheet.Cells(1, col).Value) = "Alternate number" Then
        xlSheet.Columns(col).Delete
        Exit For
    End If
Next

' Recalculate lastCol after possible deletion
lastCol = xlSheet.Cells(1, xlSheet.Columns.Count).End(-4159).Column ' xlToLeft

' Delete columns where data (rows 2 to lastRow) is entirely empty
For col = lastCol To 1 Step -1
    Set dataRng = xlSheet.Range(xlSheet.Cells(2, col), xlSheet.Cells(lastRow, col))
    If xlApp.WorksheetFunction.CountA(dataRng) = 0 And Trim(xlSheet.Cells(1, col).Value) = "" Then
        xlSheet.Columns(col).Delete
    End If
Next

' Recalculate lastCol after deletions
lastCol = xlSheet.Cells(1, xlSheet.Columns.Count).End(-4159).Column ' xlToLeft

' Recalculate lastRow
lastRow = xlSheet.Cells(xlSheet.Rows.Count, 1).End(-4162).Row

' Sort by Folder number (assuming Column A)
Set rng = xlSheet.Range("A1", xlSheet.Cells(lastRow, lastCol))
rng.Sort xlSheet.Range("A2"), 1, , , , , , 1 ' xlAscending

' Count clients (exclude header)
totalClients = lastRow - 1

' Insert title row
xlSheet.Rows("1:1").Insert
xlSheet.Rows("1:" & lastRow).RowHeight = 15

' Format date as "dd MMM yyyy"
todayDate = Date
dayPadded = Right("0" & Day(todayDate), 2)
monthAbbrev = MonthName(Month(todayDate), True)
titleText = Split(fileName, " ")(0) & " " & totalClients & " (" & dayPadded & " " & monthAbbrev & " " & Year(todayDate) & ")"

' Set title in A1, merge across columns, center, bold, font 14
xlSheet.Cells(1, 1).Value = titleText
xlSheet.Range(xlSheet.Cells(1, 1), xlSheet.Cells(1, lastCol)).Merge
With xlSheet.Cells(1, 1)
    .HorizontalAlignment = -4108 ' xlCenter
    .Font.Bold = True
    .Font.Size = 14
End With

' Headers are now in row 2, data from row 3
lastRow = lastRow + 1 ' Since we inserted a row

' Make all text bold
xlSheet.Range("A1", xlSheet.Cells(lastRow, lastCol)).Font.Bold = True

' Add "Retrieved" column
retrievedCol = lastCol + 1
xlSheet.Cells(2, retrievedCol).Value = "Retrieved"

' Add checkboxes for each data row (rows 3 to lastRow)
Dim chkBox
For col = 3 To lastRow ' col here is row index
    Set chkBox = xlSheet.CheckBoxes.Add(xlSheet.Cells(col, retrievedCol).Left + (xlSheet.Cells(col, retrievedCol).Width - 15) / 2, _
                                        xlSheet.Cells(col, retrievedCol).Top, 15, 15)
    With chkBox
        .Name = "chkRetrieved" & (col - 2) ' Unique name for each checkbox
        .Value = xlUnchecked ' Use defined constant
        .LinkedCell = xlSheet.Cells(col, retrievedCol).Address ' Link to cell
        .Placement = 1 ' Move and size with cells
    End With
    xlSheet.Cells(col, retrievedCol).Value = "" ' Clear cell content
    xlSheet.Cells(col, retrievedCol).HorizontalAlignment = -4108 ' xlCenter
Next

' Recalculate lastCol
lastCol = retrievedCol

' Apply borders to the data range
Set rng = xlSheet.Range("A2", xlSheet.Cells(lastRow, lastCol))
With rng.Borders
    .LineStyle = 1 ' xlContinuous
    .Weight = 2 ' xlThin
End With

' Auto-fit all columns
xlSheet.Columns.AutoFit

' Save as new file
xlBook.SaveAs savePath, 51   ' 51 = xlOpenXMLWorkbook (.xlsx)

xlBook.Close False
xlApp.Quit

Set xlSheet = Nothing
Set xlBook = Nothing
Set xlApp = Nothing

MsgBox "Done! Modified file saved as: " & savePath, vbInformation