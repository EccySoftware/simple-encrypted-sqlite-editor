#tag DesktopWindow
Begin DesktopWindow CSVImportWindow
   Backdrop        =   0
   BackgroundColor =   &cFFFFFF
   Composite       =   False
   DefaultLocation =   1
   FullScreen      =   False
   HasBackgroundColor=   False
   HasCloseButton  =   True
   HasFullScreenButton=   False
   HasMaximizeButton=   False
   HasMinimizeButton=   False
   HasTitleBar     =   True
   Height          =   484
   ImplicitInstance=   False
   MacProcID       =   0
   MaximumHeight   =   32000
   MaximumWidth    =   32000
   MenuBar         =   0
   MenuBarVisible  =   False
   MinimumHeight   =   64
   MinimumWidth    =   64
   Resizeable      =   False
   Title           =   "Import CSV"
   Type            =   1
   Visible         =   False
   Width           =   700
   Begin DesktopLabel lblFileCap
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   20
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   "2"
      Selectable      =   False
      TabIndex        =   0
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "File:"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   14
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   85
   End
   Begin DesktopLabel lblFile
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   110
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   "2"
      Selectable      =   False
      TabIndex        =   1
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   14
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   570
   End
   Begin DesktopLabel lblInto
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   20
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   "2"
      Selectable      =   False
      TabIndex        =   2
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "Import into:"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   48
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   85
   End
   Begin DesktopPopupMenu popInto
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      InitialValue    =   ""
      Italic          =   False
      Left            =   110
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Scope           =   2
      SelectedRowIndex=   -1
      TabIndex        =   3
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   46
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   260
   End
   Begin DesktopLabel lblName
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   385
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   "2"
      Selectable      =   False
      TabIndex        =   4
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "Table name:"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   48
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   90
   End
   Begin DesktopTextField txtName
      AllowAutoDeactivate=   True
      AllowFocusRing  =   True
      AllowSpellChecking=   False
      AllowTabs       =   False
      BackgroundColor =   &cFFFFFF
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Format          =   ""
      HasBorder       =   True
      Height          =   26
      Hint            =   ""
      Index           =   -2147483648
      Italic          =   False
      Left            =   480
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MaximumCharactersAllowed=   0
      Password        =   False
      ReadOnly        =   False
      Scope           =   "2"
      TabIndex        =   5
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   46
      Transparent     =   False
      Underline       =   False
      ValidationMask  =   ""
      Visible         =   True
      Width           =   200
   End
   Begin DesktopLabel lblSep
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   20
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   "2"
      Selectable      =   False
      TabIndex        =   6
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "Separator:"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   82
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   85
   End
   Begin DesktopPopupMenu popSep
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      InitialValue    =   ""
      Italic          =   False
      Left            =   110
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Scope           =   2
      SelectedRowIndex=   -1
      TabIndex        =   7
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   80
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   160
   End
   Begin DesktopCheckBox chkHeader
      AllowAutoDeactivate=   True
      Bold            =   False
      Caption         =   "First row has column names"
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   22
      Index           =   -2147483648
      Italic          =   False
      Left            =   300
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Scope           =   "2"
      TabIndex        =   8
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   82
      Transparent     =   False
      Underline       =   False
      Value           =   True
      Visible         =   True
      VisualState     =   1
      Width           =   380
   End
   Begin DesktopLabel lblPreview
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   20
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   "2"
      Selectable      =   False
      TabIndex        =   9
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "Preview (first 50 rows):"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   116
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   660
   End
   Begin DesktopListBox lstPreview
      AllowAutoDeactivate=   True
      AllowAutoHideScrollbars=   True
      AllowExpandableRows=   False
      AllowFocusRing  =   True
      AllowResizableColumns=   True
      AllowRowDragging=   False
      AllowRowReordering=   False
      Bold            =   False
      ColumnCount     =   1
      ColumnWidths    =   ""
      DefaultRowHeight=   -1
      DropIndicatorVisible=   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      GridLineStyle   =   3
      HasBorder       =   True
      HasHeader       =   True
      HasHorizontalScrollbar=   True
      HasVerticalScrollbar=   True
      HeadingIndex    =   -1
      Height          =   260
      Index           =   -2147483648
      InitialValue    =   ""
      Italic          =   False
      Left            =   20
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      RequiresSelection=   False
      RowSelectionType=   0
      Scope           =   2
      TabIndex        =   10
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   138
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   660
      _ScrollOffset   =   0
      _ScrollWidth    =   -1
   End
   Begin DesktopLabel lblInfo
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   36
      Index           =   -2147483648
      Italic          =   False
      Left            =   20
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   True
      Scope           =   "2"
      Selectable      =   False
      TabIndex        =   11
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   404
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   660
   End
   Begin DesktopButton btnCancel
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   True
      Caption         =   "Cancel"
      Default         =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   470
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   "2"
      TabIndex        =   12
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   446
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   100
   End
   Begin DesktopButton btnImport
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Import"
      Default         =   True
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   580
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   3
      Scope           =   "2"
      TabIndex        =   13
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   446
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   100
   End
End
#tag EndDesktopWindow

#tag WindowCode
	#tag Method, Flags = &h21
		Private Function BuildNewTableColumns(header() As String, ncols As Integer, ByRef types() As String) As String()
		  ' Column names for a new table: from the header row, or column1, column2... ;
		  ' blanks and duplicates are fixed. types() gets INTEGER, REAL or TEXT for each column,
		  ' from the values in the file.
		  Var names() As String
		  Var used As New Dictionary
		  For c As Integer = 0 To ncols - 1
		    Var name As String = ""
		    If c <= header.LastIndex Then name = header(c).Trim
		    If name = "" Then name = "column" + Str(c + 1)
		    Var base As String = name
		    Var n As Integer = 2
		    While used.HasKey(name.Lowercase)
		      name = base + "_" + Str(n)
		      n = n + 1
		    Wend
		    used.Value(name.Lowercase) = True
		    names.Add(name)
		  Next
		  
		  Var reInt As New RegEx
		  reInt.SearchPattern = "^[+-]?\d{1,18}$"
		  Var reReal As New RegEx
		  reReal.SearchPattern = "^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$"
		  types.RemoveAll
		  For c As Integer = 0 To ncols - 1
		    Var allInt As Boolean = True
		    Var allReal As Boolean = True
		    Var any As Boolean = False
		    For r As Integer = DataStart To mRows.LastIndex
		      Var f() As String = mRows(r)
		      If c > f.LastIndex Then Continue
		      Var v As String = f(c)
		      If v = "" Then Continue
		      any = True
		      If allInt And reInt.Search(v) = Nil Then allInt = False
		      If Not allInt And allReal And reReal.Search(v) = Nil Then allReal = False
		      If Not allInt And Not allReal Then Exit For
		    Next
		    If Not any Then
		      types.Add("TEXT")
		    ElseIf allInt Then
		      types.Add("INTEGER")
		    ElseIf allReal Then
		      types.Add("REAL")
		    Else
		      types.Add("TEXT")
		    End If
		  Next
		  Return names
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function ColumnCountInFile() As Integer
		  Var n As Integer = 0
		  For Each v As Variant In mRows
		    Var f() As String = v
		    n = Max(n, f.Count)
		  Next
		  Return n
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DataStart() As Integer
		  If chkHeader.Value Then Return 1
		  Return 0
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub DoImport()
		  If mRows.Count <= DataStart Then
		    MessageBox("There are no rows to import.")
		    Return
		  End If
		  
		  Var ncols As Integer = ColumnCountInFile
		  Var header() As String
		  If chkHeader.Value Then header = mRows(0)
		  Var isNew As Boolean = (popInto.SelectedRowIndex = 0)
		  Var table As String
		  Var targetCols() As String
		  Var fieldIndex() As Integer
		  Var createSQL As String
		  Var rowCount As Integer = mRows.Count - DataStart
		  
		  If isNew Then
		    table = txtName.Text.Trim
		    If table = "" Then
		      MessageBox("Please type a name for the new table.")
		      txtName.SetFocus
		      Return
		    End If
		    For i As Integer = 1 To popInto.RowCount - 1
		      If popInto.RowTextAt(i).Lowercase = table.Lowercase Then
		        MessageBox("There is already a table called " + popInto.RowTextAt(i) + "." + EndOfLine + _
		        "Type another name, or choose that table under Import into to add the rows to it.")
		        Return
		      End If
		    Next
		    Var types() As String
		    targetCols = BuildNewTableColumns(header, ncols, types)
		    Var defs() As String
		    For c As Integer = 0 To targetCols.LastIndex
		      defs.Add(QuoteIdent(targetCols(c)) + " " + types(c))
		      fieldIndex.Add(c)
		    Next
		    createSQL = "CREATE TABLE " + QuoteIdent(table) + " (" + String.FromArray(defs, ", ") + ")"
		  Else
		    table = popInto.SelectedRowText
		    Var tableCols() As String = TableColumns(table)
		    If chkHeader.Value Then
		      ' Match the file's column names to the table's (case is ignored)
		      Var missing() As String
		      For c As Integer = 0 To header.LastIndex
		        Var h As String = header(c).Trim
		        If h = "" Then Continue
		        Var found As String = ""
		        For Each tc As String In tableCols
		          If tc.Lowercase = h.Lowercase Then
		            found = tc
		            Exit For
		          End If
		        Next
		        If found = "" Then
		          missing.Add(h)
		        Else
		          targetCols.Add(found)
		          fieldIndex.Add(c)
		        End If
		      Next
		      If missing.Count > 0 Then
		        MessageBox("These columns of the file are not in table " + table + ":" + EndOfLine + _
		        String.FromArray(missing, ", ") + EndOfLine + EndOfLine + _
		        "The table's columns are: " + String.FromArray(tableCols, ", ") + EndOfLine + EndOfLine + _
		        "Rename them in the file, or untick 'First row has column names' to import by position.")
		        Return
		      End If
		      If targetCols.Count = 0 Then
		        MessageBox("None of the file's columns have names.")
		        Return
		      End If
		    Else
		      If ncols > tableCols.Count Then
		        MessageBox("The file has " + Str(ncols) + " columns but table " + table + " has only " + _
		        Str(tableCols.Count) + ".")
		        Return
		      End If
		      For c As Integer = 0 To ncols - 1
		        targetCols.Add(tableCols(c))
		        fieldIndex.Add(c)
		      Next
		    End If
		  End If
		  
		  ' Ask first
		  Var dlg As New MessageDialog
		  dlg.IconType = MessageDialog.IconTypes.Note
		  If isNew Then
		    dlg.Message = "Create table " + table + " and import " + Str(rowCount) + " row(s)?"
		    dlg.Explanation = "New table:" + EndOfLine + createSQL
		  Else
		    dlg.Message = "Add " + Str(rowCount) + " row(s) to table " + table + "?"
		    dlg.Explanation = "Columns filled: " + String.FromArray(targetCols, ", ")
		  End If
		  dlg.Explanation = dlg.Explanation + EndOfLine + EndOfLine + _
		  "Empty fields are stored as NULL. It is done as one step: if any row fails, nothing is imported."
		  dlg.ActionButton.Caption = "Import"
		  dlg.CancelButton.Visible = True
		  If dlg.ShowModal(Self) <> dlg.ActionButton Then Return
		  
		  ' Import, all in one transaction
		  Var quoted() As String
		  Var marks() As String
		  For Each tc As String In targetCols
		    quoted.Add(QuoteIdent(tc))
		    marks.Add("?")
		  Next
		  Var insertSQL As String = "INSERT INTO " + QuoteIdent(table) + " (" + String.FromArray(quoted, ", ") + _
		  ") VALUES (" + String.FromArray(marks, ", ") + ")"
		  
		  Var currentRow As Integer = -1
		  App.MouseCursor = System.Cursors.Wait
		  mDB.BeginTransaction
		  Try
		    If createSQL <> "" Then mDB.ExecuteSQL(createSQL)
		    Var ps As SQLitePreparedStatement = SQLitePreparedStatement(mDB.Prepare(insertSQL))
		    For r As Integer = DataStart To mRows.LastIndex
		      currentRow = r
		      Var f() As String = mRows(r)
		      For k As Integer = 0 To targetCols.LastIndex
		        Var idx As Integer = fieldIndex(k)
		        Var v As String = ""
		        If idx <= f.LastIndex Then v = f(idx)
		        If v = "" Then
		          ps.BindType(k, SQLitePreparedStatement.SQLITE_NULL)
		          ps.Bind(k, Nil)
		        Else
		          ps.BindType(k, SQLitePreparedStatement.SQLITE_TEXT)
		          ps.Bind(k, v)
		        End If
		      Next
		      ps.ExecuteSQL
		    Next
		    mDB.CommitTransaction
		  Catch e As DatabaseException
		    mDB.RollbackTransaction
		    App.MouseCursor = Nil
		    Var where As String = ""
		    If currentRow >= 0 Then where = " at line " + Str(currentRow + 1) + " of the file"
		    MessageBox("The import failed" + where + ", so nothing was imported." + EndOfLine + EndOfLine + e.Message)
		    Return
		  End Try
		  App.MouseCursor = Nil
		  
		  ImportedTable = table
		  ImportedRows = rowCount
		  Self.Close
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function QuoteIdent(name As String) As String
		  Return """" + name.ReplaceAll("""", """""") + """"
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub Reparse()
		  ' Splits the file with the chosen separator, then shows the preview
		  App.MouseCursor = System.Cursors.Wait
		  mRows = CSVTools.ParseCSV(mText, Separator)
		  App.MouseCursor = Nil
		  ShowPreview
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function Separator() As String
		  Select Case popSep.SelectedRowIndex
		  Case 1
		    Return ";"
		  Case 2
		    Return Chr(9)
		  Case 3
		    Return "|"
		  Else
		    Return ","
		  End Select
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function Setup(db As SQLiteDatabase, f As FolderItem, currentTable As String) As Boolean
		  ' v1.28: reads the CSV file. Returns False (after saying why) if it can't be read.
		  mDB = db
		  Var raw As String
		  Try
		    Var tis As TextInputStream = TextInputStream.Open(f)
		    raw = tis.ReadAll(Nil)
		    tis.Close
		  Catch e As IOException
		    MessageBox("The file could not be read." + EndOfLine + e.Message)
		    Return False
		  End Try
		  ' UTF-8 if it is valid UTF-8, otherwise assume Windows Latin-1 (e.g. older Excel files)
		  If Encodings.UTF8.IsValidData(raw) Then
		    mText = raw.DefineEncoding(Encodings.UTF8)
		  Else
		    mText = raw.DefineEncoding(Encodings.WindowsANSI).ConvertEncoding(Encodings.UTF8)
		  End If
		  
		  lblFile.Text = f.NativePath
		  
		  popInto.AddRow("New table")
		  Try
		    Var rs As RowSet = mDB.SelectSQL("SELECT name FROM sqlite_master WHERE type = 'table' " + _
		    "AND name NOT LIKE 'sqlite_%' ORDER BY name COLLATE NOCASE")
		    For Each r As DatabaseRow In rs
		      popInto.AddRow(r.Column("name").StringValue)
		    Next
		    rs.Close
		  Catch e As DatabaseException
		  End Try
		  popInto.SelectedRowIndex = 0
		  #Pragma Unused currentTable
		  
		  ' Suggested name for a new table: the file name without its extension
		  Var name As String = f.Name
		  Var parts As Integer = name.CountFields(".")
		  If parts > 1 Then
		    Var ext As String = name.NthField(".", parts)
		    Var withoutExt As String = name.Left(name.Length - ext.Length - 1)
		    If withoutExt <> "" Then name = withoutExt
		  End If
		  txtName.Text = name
		  
		  popSep.AddRow("Comma  ,")
		  popSep.AddRow("Semicolon  ;")
		  popSep.AddRow("Tab")
		  popSep.AddRow("Bar  |")
		  mSetting = True
		  Select Case CSVTools.DetectSeparator(mText)
		  Case ";"
		    popSep.SelectedRowIndex = 1
		  Case Chr(9)
		    popSep.SelectedRowIndex = 2
		  Case "|"
		    popSep.SelectedRowIndex = 3
		  Else
		    popSep.SelectedRowIndex = 0
		  End Select
		  mSetting = False
		  
		  Reparse
		  Return True
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub ShowPreview()
		  Var ncols As Integer = ColumnCountInFile
		  lstPreview.RemoveAllRows
		  lstPreview.ColumnCount = Max(ncols, 1)
		  
		  Var header() As String
		  If chkHeader.Value And mRows.Count > 0 Then header = mRows(0)
		  For c As Integer = 0 To ncols - 1
		    Var h As String = ""
		    If c <= header.LastIndex Then h = header(c)
		    If h = "" Then h = "column" + Str(c + 1)
		    lstPreview.HeaderAt(c) = h
		  Next
		  
		  Var last As Integer = Min(mRows.LastIndex, DataStart + 49)
		  For r As Integer = DataStart To last
		    Var f() As String = mRows(r)
		    lstPreview.AddRow("")
		    For c As Integer = 0 To f.LastIndex
		      lstPreview.CellTextAt(lstPreview.LastAddedRowIndex, c) = f(c)
		    Next
		  Next
		  
		  Var maxWidths() As Integer
		  For c As Integer = 0 To lstPreview.ColumnCount - 1
		    maxWidths.Add(200)
		  Next
		  ListSizer.FitColumns(lstPreview, maxWidths, True)
		  
		  Var rowCount As Integer = Max(mRows.Count - DataStart, 0)
		  lblInfo.Text = Str(rowCount) + " row(s) to import, " + Str(ncols) + " column(s)."
		  btnImport.Enabled = rowCount > 0
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function TableColumns(table As String) As String()
		  Var cols() As String
		  Var rs As RowSet = mDB.SelectSQL("PRAGMA table_info(" + QuoteIdent(table) + ")")
		  For Each r As DatabaseRow In rs
		    cols.Add(r.Column("name").StringValue)
		  Next
		  rs.Close
		  Return cols
		End Function
	#tag EndMethod


	#tag Property, Flags = &h0
		ImportedRows As Integer
	#tag EndProperty

	#tag Property, Flags = &h0
		ImportedTable As String
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mDB As SQLiteDatabase
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mRows() As Variant
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mSetting As Boolean
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mText As String
	#tag EndProperty


#tag EndWindowCode

#tag Events popInto
	#tag Event
		Sub SelectionChanged(item As DesktopMenuItem)
		  txtName.Enabled = (Me.SelectedRowIndex = 0)
		  lblName.Enabled = txtName.Enabled
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events popSep
	#tag Event
		Sub SelectionChanged(item As DesktopMenuItem)
		  If Not mSetting Then Reparse
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events chkHeader
	#tag Event
		Sub ValueChanged()
		  ShowPreview
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnCancel
	#tag Event
		Sub Pressed()
		  Self.Close
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnImport
	#tag Event
		Sub Pressed()
		  DoImport
		End Sub
	#tag EndEvent
#tag EndEvents
#tag ViewBehavior
	#tag ViewProperty
		Name="Name"
		Visible=true
		Group="ID"
		InitialValue=""
		Type="String"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="Interfaces"
		Visible=true
		Group="ID"
		InitialValue=""
		Type="String"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="Super"
		Visible=true
		Group="ID"
		InitialValue=""
		Type="String"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="Width"
		Visible=true
		Group="Size"
		InitialValue="600"
		Type="Integer"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="Height"
		Visible=true
		Group="Size"
		InitialValue="400"
		Type="Integer"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="MinimumWidth"
		Visible=true
		Group="Size"
		InitialValue="64"
		Type="Integer"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="MinimumHeight"
		Visible=true
		Group="Size"
		InitialValue="64"
		Type="Integer"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="MaximumWidth"
		Visible=true
		Group="Size"
		InitialValue="32000"
		Type="Integer"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="MaximumHeight"
		Visible=true
		Group="Size"
		InitialValue="32000"
		Type="Integer"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="Type"
		Visible=true
		Group="Frame"
		InitialValue="0"
		Type="Types"
		EditorType="Enum"
		#tag EnumValues
			"0 - Document"
			"1 - Movable Modal"
			"2 - Modal Dialog"
			"3 - Floating Window"
			"4 - Plain Box"
			"5 - Shadowed Box"
			"6 - Rounded Window"
			"7 - Global Floating Window"
			"8 - Sheet Window"
			"9 - Modeless Dialog"
		#tag EndEnumValues
	#tag EndViewProperty
	#tag ViewProperty
		Name="Title"
		Visible=true
		Group="Frame"
		InitialValue="Untitled"
		Type="String"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="HasCloseButton"
		Visible=true
		Group="Frame"
		InitialValue="True"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="HasMaximizeButton"
		Visible=true
		Group="Frame"
		InitialValue="True"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="HasMinimizeButton"
		Visible=true
		Group="Frame"
		InitialValue="True"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="HasFullScreenButton"
		Visible=true
		Group="Frame"
		InitialValue="False"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="HasTitleBar"
		Visible=true
		Group="Frame"
		InitialValue="True"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="Resizeable"
		Visible=true
		Group="Frame"
		InitialValue="True"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="Composite"
		Visible=false
		Group="OS X (Carbon)"
		InitialValue="False"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="MacProcID"
		Visible=false
		Group="OS X (Carbon)"
		InitialValue="0"
		Type="Integer"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="FullScreen"
		Visible=true
		Group="Behavior"
		InitialValue="False"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="DefaultLocation"
		Visible=true
		Group="Behavior"
		InitialValue="2"
		Type="Locations"
		EditorType="Enum"
		#tag EnumValues
			"0 - Default"
			"1 - Parent Window"
			"2 - Main Screen"
			"3 - Parent Window Screen"
			"4 - Stagger"
		#tag EndEnumValues
	#tag EndViewProperty
	#tag ViewProperty
		Name="Visible"
		Visible=true
		Group="Behavior"
		InitialValue="True"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="ImplicitInstance"
		Visible=true
		Group="Window Behavior"
		InitialValue="True"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="HasBackgroundColor"
		Visible=true
		Group="Background"
		InitialValue="False"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="BackgroundColor"
		Visible=true
		Group="Background"
		InitialValue="&cFFFFFF"
		Type="ColorGroup"
		EditorType="ColorGroup"
	#tag EndViewProperty
	#tag ViewProperty
		Name="Backdrop"
		Visible=true
		Group="Background"
		InitialValue=""
		Type="Picture"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="MenuBar"
		Visible=true
		Group="Menus"
		InitialValue=""
		Type="DesktopMenuBar"
		EditorType=""
	#tag EndViewProperty
	#tag ViewProperty
		Name="MenuBarVisible"
		Visible=true
		Group="Deprecated"
		InitialValue="False"
		Type="Boolean"
		EditorType=""
	#tag EndViewProperty
#tag EndViewBehavior
