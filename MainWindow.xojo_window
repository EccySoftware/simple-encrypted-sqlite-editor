#tag DesktopWindow
Begin DesktopWindow MainWindow
   Backdrop        =   0
   BackgroundColor =   &cFFFFFF
   Composite       =   False
   DefaultLocation =   2
   FullScreen      =   False
   HasBackgroundColor=   False
   HasCloseButton  =   True
   HasFullScreenButton=   False
   HasMaximizeButton=   True
   HasMinimizeButton=   True
   HasTitleBar     =   True
   Height          =   650
   ImplicitInstance=   True
   MacProcID       =   0
   MaximumHeight   =   32000
   MaximumWidth    =   32000
   MenuBar         =   1815681023
   MenuBarVisible  =   True
   MinimumHeight   =   300
   MinimumWidth    =   830
   Resizeable      =   True
   Title           =   "Simple Encrypted SQLite Editor"
   Type            =   0
   Visible         =   True
   Width           =   1000
   Begin DesktopListBox TableList
      AllowAutoDeactivate=   True
      AllowAutoHideScrollbars=   True
      AllowExpandableRows=   False
      AllowFocusRing  =   True
      AllowResizableColumns=   False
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
      GridLineStyle   =   0
      HasBorder       =   True
      HasHeader       =   True
      HasHorizontalScrollbar=   False
      HasVerticalScrollbar=   True
      HeadingIndex    =   -1
      Height          =   200
      Index           =   -2147483648
      InitialValue    =   ""
      Italic          =   False
      Left            =   146
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      RequiresSelection=   False
      RowSelectionType=   0
      Scope           =   2
      TabIndex        =   0
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   32
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   300
      _ScrollOffset   =   0
      _ScrollWidth    =   -1
   End
   Begin DesktopListBox DataList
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
      GridLineStyle   =   0
      HasBorder       =   True
      HasHeader       =   True
      HasHorizontalScrollbar=   False
      HasVerticalScrollbar=   True
      HeadingIndex    =   -1
      Height          =   200
      Index           =   -2147483648
      InitialValue    =   ""
      Italic          =   False
      Left            =   498
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      RequiresSelection=   False
      RowSelectionType=   0
      Scope           =   2
      TabIndex        =   1
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   32
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   300
      _ScrollOffset   =   0
      _ScrollWidth    =   -1
   End
   Begin DesktopButton btnAddRow
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Add Row"
      Default         =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   8
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   2
      TabIndex        =   2
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   612
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   120
   End
   Begin DesktopButton btnDeleteRow
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Delete Row(s)"
      Default         =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   136
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   2
      TabIndex        =   3
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   612
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   120
   End
   Begin DesktopButton btnNewTable
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "New Table…"
      Default         =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   264
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   2
      TabIndex        =   8
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Create a new table, choosing each field's type from a list"
      Top             =   612
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   120
   End
   Begin DesktopButton btnStructure
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Structure…"
      Default         =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   392
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   2
      TabIndex        =   6
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Show how the selected table is built: column names and types"
      Top             =   612
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   120
   End
   Begin DesktopButton btnSQL
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "SQL…"
      Default         =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   520
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   2
      TabIndex        =   7
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Type SQL commands and see the results"
      Top             =   612
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   120
   End
   Begin DesktopLabel StatusLabel
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   656
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   2
      Selectable      =   False
      TabIndex        =   4
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   617
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   336
   End
   Begin DesktopCanvas Splitter
      AllowAutoDeactivate=   True
      AllowFocus      =   False
      AllowFocusRing  =   True
      AllowTabs       =   False
      Backdrop        =   0
      Enabled         =   True
      Height          =   100
      Index           =   -2147483648
      Left            =   470
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Scope           =   2
      TabIndex        =   5
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   85
      Transparent     =   False
      Visible         =   True
      Width           =   6
   End
End
#tag EndDesktopWindow

#tag WindowCode
	#tag Event
		Sub Closing()
		  ' v1.21: close the SQL and Structure windows first; they use this database
		  If mSQLWin <> Nil Then mSQLWin.Close
		  If mStructureWin <> Nil Then mStructureWin.Close
		  If mNewTableWin <> Nil Then mNewTableWin.Close   ' v1.22
		  If mEditTableWin <> Nil Then mEditTableWin.Close ' v1.23
		  If mDB <> Nil Then mDB.Close
		End Sub
	#tag EndEvent

	#tag Event
		Sub Opening()
		  TableList.HasHeader = True
		  TableList.HeaderAt(0) = "Tables"
		  
		  DataList.HasHeader = True
		  DataList.AllowResizableColumns = True   ' drag header dividers to resize
		  DataList.HasHorizontalScrollbar = True
		  DataList.HasVerticalScrollbar = True
		  DataList.GridLineStyle = DesktopListBox.GridLineStyles.Both
		  DataList.RowSelectionType = DesktopListBox.RowSelectionTypes.Multiple
		  
		  Splitter.MouseCursor = System.Cursors.SplitterEastWest
		  
		  mEditRow = -1
		  mEditColumn = -1
		  
		  LayoutControls
		  UpdateButtons
		End Sub
	#tag EndEvent

	#tag Event
		Sub Resized()
		  LayoutControls
		End Sub
	#tag EndEvent

	#tag Event
		Sub Resizing()
		  LayoutControls
		End Sub
	#tag EndEvent


	#tag Event
		Sub MenuBarSelected()
		  ' v1.26: the Database menu items depend on whether the database is encrypted
		  Var isOpen As Boolean = (mDB <> Nil)
		  Var isEncrypted As Boolean = isOpen And mKey <> ""
		  DatabaseEncrypt.Enabled = isOpen And Not isEncrypted
		  DatabaseChangePassword.Enabled = isEncrypted
		  DatabaseRemoveEncryption.Enabled = isEncrypted
		  DatabaseSaveDecryptedCopy.Enabled = isEncrypted
		  DatabaseVacuum.Enabled = isOpen      ' v1.27
		  DatabaseCheck.Enabled = isOpen       ' v1.27
		  DatabaseExportCSV.Enabled = isOpen And mCurrentTable <> ""   ' v1.28
		  DatabaseExportJSON.Enabled = DatabaseExportCSV.Enabled          ' v1.29
		  DatabaseImportCSV.Enabled = isOpen
		  DatabaseDump.Enabled = isOpen
		  DatabaseImportSQL.Enabled = isOpen
		End Sub
	#tag EndEvent


	#tag MenuHandler
		Function DatabaseDump() As Boolean Handles DatabaseDump.Action
		  ' v1.28: writes the whole database as SQL (CREATE + INSERT statements) to a text file
		  If mDB = Nil Then Return True
		  FlushPendingCell
		  
		  Var dlg As New SaveFileDialog
		  dlg.Title = "Dump Database to SQL File"
		  dlg.SuggestedFileName = BaseFileName + ".sql"
		  If mDB.DatabaseFile <> Nil Then dlg.InitialFolder = mDB.DatabaseFile.Parent
		  Var f As FolderItem = dlg.ShowModal(Self)
		  If f = Nil Then Return True
		  If mDB.DatabaseFile <> Nil And f.NativePath = mDB.DatabaseFile.NativePath Then
		    MessageBox("Please choose a different file: that is the database itself.")
		    Return True
		  End If
		  
		  Var tableCount, rowCount As Integer
		  Var skipped() As String
		  StatusLabel.Text = "Writing the dump…"
		  App.MouseCursor = System.Cursors.Wait
		  Try
		    Var tos As TextOutputStream = TextOutputStream.Create(f)
		    tos.Encoding = Encodings.UTF8
		    Var nl As String = Chr(10)
		    tos.Write("-- SQL dump of " + mDisplayName + ", made by " + App.kAppName + " " + _
		    App.Version + " on " + DateTime.Now.SQLDateTime + nl)
		    tos.Write("PRAGMA foreign_keys=OFF;" + nl + "BEGIN TRANSACTION;" + nl)
		    
		    ' Tables and their rows
		    Var tables As RowSet = mDB.SelectSQL("SELECT name, sql FROM sqlite_master " + _
		    "WHERE type = 'table' AND sql IS NOT NULL AND name NOT LIKE 'sqlite_%' ORDER BY rowid")
		    Var names(), sqls() As String
		    For Each t As DatabaseRow In tables
		      names.Add(t.Column("name").StringValue)
		      sqls.Add(t.Column("sql").StringValue)
		    Next
		    tables.Close
		    
		    For i As Integer = 0 To names.LastIndex
		      tos.Write(sqls(i) + ";" + nl)
		      tableCount = tableCount + 1
		      If sqls(i).Left(20).Uppercase = "CREATE VIRTUAL TABLE" Then
		        skipped.Add(names(i))   ' its data lives in its shadow tables, which are dumped instead
		        Continue
		      End If
		      rowCount = rowCount + DumpRows(tos, names(i))
		    Next
		    
		    ' AUTOINCREMENT counters
		    Var hasSeq As RowSet = mDB.SelectSQL("SELECT 1 FROM sqlite_master WHERE name = 'sqlite_sequence'")
		    Var seqExists As Boolean = Not hasSeq.AfterLastRow
		    hasSeq.Close
		    If seqExists Then
		      tos.Write("DELETE FROM sqlite_sequence;" + nl)
		      Call DumpRows(tos, "sqlite_sequence")
		    End If
		    
		    ' Views, indexes and triggers (after the data, which is faster to load)
		    Var others As RowSet = mDB.SelectSQL("SELECT sql FROM sqlite_master " + _
		    "WHERE type IN ('view', 'index', 'trigger') AND sql IS NOT NULL " + _
		    "ORDER BY CASE type WHEN 'view' THEN 1 WHEN 'index' THEN 2 ELSE 3 END, rowid")
		    For Each o As DatabaseRow In others
		      tos.Write(o.Column("sql").StringValue + ";" + nl)
		    Next
		    others.Close
		    
		    tos.Write("COMMIT;" + nl)
		    tos.Close
		  Catch e As RuntimeException
		    App.MouseCursor = Nil
		    StatusLabel.Text = "The dump failed."
		    MessageBox("The dump could not be written." + EndOfLine + EndOfLine + e.Message)
		    Return True
		  End Try
		  App.MouseCursor = Nil
		  
		  StatusLabel.Text = "Dumped " + Str(tableCount) + " table(s), " + Str(rowCount) + " row(s)."
		  Var msg As String = "The database was dumped to:" + EndOfLine + f.NativePath + EndOfLine + EndOfLine + _
		  Str(tableCount) + " table(s), " + Str(rowCount) + " row(s), plus views, indexes and triggers." + _
		  EndOfLine + EndOfLine + "Database ▸ Import SQL File… (on an empty database), the sqlite3 " + _
		  "command (.read) or DB Browser for SQLite (File ▸ Import ▸ Database from SQL file) can load it."
		  If skipped.Count > 0 Then
		    msg = msg + EndOfLine + EndOfLine + "Virtual tables (" + String.FromArray(skipped, ", ") + _
		    "): only their definition is written; their data is in their shadow tables."
		  End If
		  If mKey <> "" Then msg = msg + EndOfLine + EndOfLine + "The SQL file is NOT encrypted: anyone who gets it can read the data."
		  MessageBox(msg)
		  Return True
		End Function
	#tag EndMenuHandler

	#tag MenuHandler
		Function DatabaseExportCSV() As Boolean Handles DatabaseExportCSV.Action
		  ' v1.28: writes every row of the selected table to a CSV file (comma separated,
		  ' first row = column names, UTF-8)
		  If mDB = Nil Or mCurrentTable = "" Then Return True
		  FlushPendingCell
		  
		  Var dlg As New SaveFileDialog
		  dlg.Title = "Export Table to CSV"
		  dlg.SuggestedFileName = mCurrentTable + ".csv"
		  If mDB.DatabaseFile <> Nil Then dlg.InitialFolder = mDB.DatabaseFile.Parent
		  Var f As FolderItem = dlg.ShowModal(Self)
		  If f = Nil Then Return True
		  
		  Var rowCount As Integer
		  App.MouseCursor = System.Cursors.Wait
		  Try
		    Var cols() As String = TableColumnNames(mCurrentTable)
		    Var parts(), heads() As String
		    For Each c As String In cols
		      ' BLOBs are written as hex digits; everything else as text (NULL = empty field)
		      parts.Add("CASE typeof(" + QuoteIdent(c) + ") WHEN 'blob' THEN hex(" + QuoteIdent(c) + _
		      ") ELSE CAST(" + QuoteIdent(c) + " AS TEXT) END")
		      heads.Add(CSVTools.CSVField(c, ","))
		    Next
		    Var rs As RowSet = mDB.SelectSQL("SELECT " + String.FromArray(parts, ", ") + _
		    " FROM " + QuoteIdent(mCurrentTable))
		    
		    Var tos As TextOutputStream = TextOutputStream.Create(f)
		    tos.Encoding = Encodings.UTF8
		    Var crlf As String = Chr(13) + Chr(10)
		    tos.Write(String.FromArray(heads, ",") + crlf)
		    For Each r As DatabaseRow In rs
		      Var fields() As String
		      For i As Integer = 0 To cols.LastIndex
		        fields.Add(CSVTools.CSVField(r.ColumnAt(i).StringValue, ","))
		      Next
		      tos.Write(String.FromArray(fields, ",") + crlf)
		      rowCount = rowCount + 1
		    Next
		    rs.Close
		    tos.Close
		  Catch e As RuntimeException
		    App.MouseCursor = Nil
		    MessageBox("The table could not be exported." + EndOfLine + EndOfLine + e.Message)
		    Return True
		  End Try
		  App.MouseCursor = Nil
		  
		  StatusLabel.Text = "Exported " + Str(rowCount) + " row(s) of " + mCurrentTable + "."
		  Var msg As String = "Exported " + Str(rowCount) + " row(s) of table " + mCurrentTable + " to:" + _
		  EndOfLine + f.NativePath
		  If mKey <> "" Then msg = msg + EndOfLine + EndOfLine + "The CSV file is NOT encrypted: anyone who gets it can read the data."
		  MessageBox(msg)
		  Return True
		End Function
	#tag EndMenuHandler

	#tag MenuHandler
		Function DatabaseExportJSON() As Boolean Handles DatabaseExportJSON.Action
		  ' v1.29: writes every row of the selected table to a JSON file: an array with one
		  ' object per row, {"column": value, ...}. Numbers stay numbers, NULL is null,
		  ' text is a string and BLOBs are hex strings. One row per line, UTF-8.
		  If mDB = Nil Or mCurrentTable = "" Then Return True
		  FlushPendingCell
		  
		  Var dlg As New SaveFileDialog
		  dlg.Title = "Export Table to JSON"
		  dlg.SuggestedFileName = mCurrentTable + ".json"
		  If mDB.DatabaseFile <> Nil Then dlg.InitialFolder = mDB.DatabaseFile.Parent
		  Var f As FolderItem = dlg.ShowModal(Self)
		  If f = Nil Then Return True
		  
		  Var reNumber As New RegEx
		  reNumber.SearchPattern = "^-?(0|[1-9]\d*)(\.\d+)?([eE][+-]?\d+)?$"
		  
		  Var rowCount As Integer
		  App.MouseCursor = System.Cursors.Wait
		  Try
		    Var cols() As String = TableColumnNames(mCurrentTable)
		    ' For each column: its type, then its value as text (BLOBs as hex)
		    Var parts(), keys() As String
		    For Each c As String In cols
		      Var q As String = QuoteIdent(c)
		      parts.Add("typeof(" + q + ")")
		      parts.Add("CASE typeof(" + q + ") WHEN 'blob' THEN hex(" + q + ") ELSE CAST(" + q + " AS TEXT) END")
		      keys.Add(CSVTools.JSONString(c) + ": ")
		    Next
		    Var rs As RowSet = mDB.SelectSQL("SELECT " + String.FromArray(parts, ", ") + _
		    " FROM " + QuoteIdent(mCurrentTable))
		    
		    Var tos As TextOutputStream = TextOutputStream.Create(f)
		    tos.Encoding = Encodings.UTF8
		    Var nl As String = Chr(10)
		    tos.Write("[")
		    For Each r As DatabaseRow In rs
		      Var members() As String
		      For i As Integer = 0 To cols.LastIndex
		        Var kind As String = r.ColumnAt(i * 2).StringValue
		        Var v As String = r.ColumnAt(i * 2 + 1).StringValue
		        Var json As String
		        Select Case kind
		        Case "null"
		          json = "null"
		        Case "integer", "real"
		          ' Inf / NaN are not allowed in JSON numbers: write those as strings
		          If reNumber.Search(v) <> Nil Then json = v Else json = CSVTools.JSONString(v)
		        Else   ' text, blob (hex)
		          json = CSVTools.JSONString(v)
		        End Select
		        members.Add(keys(i) + json)
		      Next
		      If rowCount > 0 Then tos.Write(",")
		      tos.Write(nl + "  {" + String.FromArray(members, ", ") + "}")
		      rowCount = rowCount + 1
		    Next
		    rs.Close
		    If rowCount > 0 Then tos.Write(nl)
		    tos.Write("]" + nl)
		    tos.Close
		  Catch e As RuntimeException
		    App.MouseCursor = Nil
		    MessageBox("The table could not be exported." + EndOfLine + EndOfLine + e.Message)
		    Return True
		  End Try
		  App.MouseCursor = Nil
		  
		  StatusLabel.Text = "Exported " + Str(rowCount) + " row(s) of " + mCurrentTable + " to JSON."
		  Var msg As String = "Exported " + Str(rowCount) + " row(s) of table " + mCurrentTable + " to:" + _
		  EndOfLine + f.NativePath + EndOfLine + EndOfLine + _
		  "Numbers are JSON numbers, NULL is null, BLOBs are hex strings."
		  If mKey <> "" Then msg = msg + EndOfLine + EndOfLine + "The JSON file is NOT encrypted: anyone who gets it can read the data."
		  MessageBox(msg)
		  Return True
		End Function
	#tag EndMenuHandler

	#tag MenuHandler
		Function DatabaseImportCSV() As Boolean Handles DatabaseImportCSV.Action
		  ' v1.28: imports a CSV file into a new or existing table (see CSVImportWindow)
		  If mDB = Nil Then Return True
		  FlushPendingCell
		  
		  Var dlg As New OpenFileDialog
		  dlg.Title = "Import CSV"
		  If mDB.DatabaseFile <> Nil Then dlg.InitialFolder = mDB.DatabaseFile.Parent
		  Var f As FolderItem = dlg.ShowModal(Self)
		  If f = Nil Then Return True
		  
		  Var w As New CSVImportWindow
		  If Not w.Setup(mDB, f, mCurrentTable) Then
		    w.Close
		    Return True
		  End If
		  w.ShowModal(Self)
		  If w.ImportedTable = "" Then Return True
		  
		  ShowTable(w.ImportedTable)
		  StatusLabel.Text = "Imported " + Str(w.ImportedRows) + " row(s) into " + w.ImportedTable + "."
		  MessageBox("Imported " + Str(w.ImportedRows) + " row(s) into table " + w.ImportedTable + ".")
		  Return True
		End Function
	#tag EndMenuHandler

	#tag MenuHandler
		Function DatabaseImportSQL() As Boolean Handles DatabaseImportSQL.Action
		  ' v1.28: runs the SQL commands in a text file (e.g. a dump) on this database
		  If mDB = Nil Then Return True
		  FlushPendingCell
		  
		  Var od As New OpenFileDialog
		  od.Title = "Import SQL File"
		  If mDB.DatabaseFile <> Nil Then od.InitialFolder = mDB.DatabaseFile.Parent
		  Var f As FolderItem = od.ShowModal(Self)
		  If f = Nil Then Return True
		  
		  Var sql As String
		  Try
		    Var tis As TextInputStream = TextInputStream.Open(f)
		    Var raw As String = tis.ReadAll(Nil)
		    tis.Close
		    If Encodings.UTF8.IsValidData(raw) Then
		      sql = raw.DefineEncoding(Encodings.UTF8)
		    Else
		      sql = raw.DefineEncoding(Encodings.WindowsANSI).ConvertEncoding(Encodings.UTF8)
		    End If
		  Catch e As IOException
		    MessageBox("The file could not be read." + EndOfLine + e.Message)
		    Return True
		  End Try
		  If sql.Trim = "" Then
		    MessageBox("The file is empty.")
		    Return True
		  End If
		  
		  ' Does the file start its own transaction (like a dump)? Then it is run as it is;
		  ' otherwise it is run inside one, so a failure changes nothing.
		  Var re As New RegEx
		  re.SearchPattern = "(?im)^\s*BEGIN(\s+(DEFERRED|IMMEDIATE|EXCLUSIVE))?(\s+TRANSACTION)?\s*;"
		  Var ownTransaction As Boolean = (re.Search(sql) <> Nil)
		  
		  Var dlg As New MessageDialog
		  dlg.IconType = MessageDialog.IconTypes.Caution
		  dlg.Message = "Run the SQL in " + f.Name + " on this database?"
		  dlg.Explanation = "Every command in the file (" + FormatSize(sql.Bytes) + ") is run on " + _
		  mDisplayName + ", in order. If one fails, the changes are rolled back." + EndOfLine + EndOfLine + _
		  "To load a dump, open an empty database first (Open Database ▸ New…), " + _
		  "otherwise its tables already exist and the import fails."
		  dlg.ActionButton.Caption = "Run"
		  dlg.AlternateActionButton.Caption = "Back Up and Run"
		  dlg.AlternateActionButton.Visible = True
		  dlg.CancelButton.Visible = True
		  Var b As MessageDialogButton = dlg.ShowModal(Self)
		  If b = dlg.CancelButton Then Return True
		  Var backupNote As String
		  If b = dlg.AlternateActionButton Then
		    Var backupPath As String = BackupDatabase
		    If backupPath = "" Then Return True
		    backupNote = EndOfLine + EndOfLine + "Backup saved as:" + EndOfLine + backupPath
		  End If
		  
		  Var before As Int64 = PragmaNumberSQL("SELECT total_changes()")
		  StatusLabel.Text = "Running " + f.Name + "…"
		  App.MouseCursor = System.Cursors.Wait
		  Try
		    If ownTransaction Then
		      mDB.ExecuteSQL(sql)
		    Else
		      mDB.BeginTransaction
		      mDB.ExecuteSQL(sql)
		      mDB.CommitTransaction
		    End If
		  Catch e As DatabaseException
		    Try
		      mDB.ExecuteSQL("ROLLBACK")
		    Catch e2 As DatabaseException
		      ' no transaction was open
		    End Try
		    App.MouseCursor = Nil
		    StatusLabel.Text = "Import SQL failed."
		    Var note As String = "The changes were rolled back."
		    If ownTransaction Then note = "The file's transaction was rolled back. Commands before its BEGIN may have been run."
		    MessageBox("The SQL file failed: " + e.Message + EndOfLine + EndOfLine + note + backupNote)
		    RefreshAfterSQL
		    Return True
		  End Try
		  App.MouseCursor = Nil
		  Var changed As Int64 = PragmaNumberSQL("SELECT total_changes()") - before
		  
		  RefreshAfterSQL
		  If mStructureWin <> Nil Then mStructureWin.Setup(mDB, Self, mCurrentTable)
		  StatusLabel.Text = "Ran " + f.Name + ": " + Str(changed) + " row(s) changed."
		  MessageBox("The SQL file was run." + EndOfLine + EndOfLine + Str(changed) + " row(s) were inserted, " + _
		  "changed or deleted. The table list has been reloaded." + backupNote)
		  Return True
		End Function
	#tag EndMenuHandler

	#tag MenuHandler
		Function DatabaseCheck() As Boolean Handles DatabaseCheck.Action
		  ' v1.27: runs SQLite's integrity check and foreign key check and shows the result,
		  ' with the file's size and how much of it is unused
		  If mDB = Nil Then Return True
		  FlushPendingCell
		  StatusLabel.Text = "Checking the database…"
		  App.MouseCursor = System.Cursors.Wait
		  
		  Var problems() As String
		  Var fkProblems() As String
		  Var pageSize, pageCount, freePages As Int64
		  Try
		    Var rs As RowSet = mDB.SelectSQL("PRAGMA integrity_check(100)")
		    For Each r As DatabaseRow In rs
		      Var v As String = r.ColumnAt(0).StringValue
		      If v <> "ok" Then problems.Add(v)
		    Next
		    rs.Close
		    
		    rs = mDB.SelectSQL("PRAGMA foreign_key_check")
		    For Each r As DatabaseRow In rs
		      Var rowText As String = r.ColumnAt(1).StringValue
		      If rowText = "" Then rowText = "?"
		      fkProblems.Add(r.ColumnAt(0).StringValue + " row " + rowText + _
		      " refers to a row that is not in " + r.ColumnAt(2).StringValue)
		    Next
		    rs.Close
		    
		    pageSize = PragmaNumber("page_size")
		    pageCount = PragmaNumber("page_count")
		    freePages = PragmaNumber("freelist_count")
		  Catch e As DatabaseException
		    App.MouseCursor = Nil
		    StatusLabel.Text = "The check could not be run."
		    MessageBox("The check could not be run." + EndOfLine + EndOfLine + e.Message)
		    Return True
		  End Try
		  App.MouseCursor = Nil
		  
		  Var sizeText As String = "File size: " + FormatSize(pageSize * pageCount) + _
		  ". Unused space: " + FormatSize(pageSize * freePages)
		  If freePages > 0 Then
		    sizeText = sizeText + " (Database ▸ Vacuum would remove it)."
		  Else
		    sizeText = sizeText + "."
		  End If
		  
		  Var dlg As New MessageDialog
		  If problems.Count = 0 And fkProblems.Count = 0 Then
		    dlg.IconType = MessageDialog.IconTypes.Note
		    dlg.Message = "The database is OK."
		    dlg.Explanation = "The integrity check and the foreign key check found no problems." + _
		    EndOfLine + EndOfLine + sizeText
		    StatusLabel.Text = "Check: the database is OK."
		  Else
		    dlg.IconType = MessageDialog.IconTypes.Caution
		    dlg.Message = "The check found problems."
		    Var t As String
		    If problems.Count > 0 Then
		      t = "Integrity check (" + problems.Count.ToString + "):" + EndOfLine + ListLines(problems, 15)
		    End If
		    If fkProblems.Count > 0 Then
		      If t <> "" Then t = t + EndOfLine + EndOfLine
		      t = t + "Foreign keys (" + fkProblems.Count.ToString + "):" + EndOfLine + ListLines(fkProblems, 15)
		    End If
		    t = t + EndOfLine + EndOfLine + "Back up the file before changing anything. " + _
		    "Problems that only affect indexes can often be fixed by running REINDEX in the SQL window." + _
		    EndOfLine + EndOfLine + sizeText
		    dlg.Explanation = t
		    StatusLabel.Text = "Check: problems were found."
		  End If
		  Call dlg.ShowModal(Self)
		  Return True
		End Function
	#tag EndMenuHandler

	#tag MenuHandler
		Function DatabaseVacuum() As Boolean Handles DatabaseVacuum.Action
		  ' v1.27: VACUUM rebuilds the file without its unused space. An encrypted
		  ' database stays encrypted with the same password.
		  If mDB = Nil Then Return True
		  FlushPendingCell
		  
		  Var dlg As New MessageDialog
		  dlg.IconType = MessageDialog.IconTypes.Note
		  dlg.Message = "Vacuum (compact) this database?"
		  dlg.Explanation = "The database file is rebuilt without its unused space, which makes it " + _
		  "smaller and can make it faster. Your data is not changed." + EndOfLine + EndOfLine + _
		  "It needs free disk space of up to twice the file's size and can take a while " + _
		  "for a large database."
		  dlg.ActionButton.Caption = "Vacuum"
		  dlg.CancelButton.Visible = True
		  If dlg.ShowModal(Self) <> dlg.ActionButton Then Return True
		  
		  CheckpointWAL
		  Var before As Int64 = DatabaseFileSize
		  StatusLabel.Text = "Vacuuming…"
		  App.MouseCursor = System.Cursors.Wait
		  Try
		    mDB.ExecuteSQL("VACUUM")
		  Catch e As DatabaseException
		    App.MouseCursor = Nil
		    StatusLabel.Text = "Vacuum failed."
		    MessageBox("The database could not be vacuumed. Nothing was changed." + EndOfLine + EndOfLine + _
		    e.Message + EndOfLine + EndOfLine + _
		    "If the SQL window is showing results of a query, close it and try again.")
		    Return True
		  End Try
		  CheckpointWAL
		  App.MouseCursor = Nil
		  Var after As Int64 = DatabaseFileSize
		  
		  ' VACUUM can renumber the hidden rowid of tables without an INTEGER PRIMARY KEY,
		  ' which this window uses to find rows, so reload the table
		  RefreshAfterSQL
		  
		  Var saved As String
		  If after < before Then
		    saved = FormatSize(before - after) + " smaller."
		  Else
		    saved = "There was no unused space to remove."
		  End If
		  StatusLabel.Text = "Vacuumed: " + FormatSize(before) + " → " + FormatSize(after)
		  MessageBox("The database was vacuumed." + EndOfLine + EndOfLine + _
		  "Size before: " + FormatSize(before) + EndOfLine + _
		  "Size after: " + FormatSize(after) + EndOfLine + saved)
		  Return True
		End Function
	#tag EndMenuHandler

	#tag MenuHandler
		Function DatabaseChangePassword() As Boolean Handles DatabaseChangePassword.Action
		  ' v1.26: re-encrypts the database with a new password (and AES-128 or AES-256)
		  If mDB = Nil Or mKey = "" Then Return True
		  FlushPendingCell
		  
		  Var pw As New PasswordWindow
		  Var newKey As String = pw.Ask(Self, "Change Password", _
		  "Type the new password for this database twice. The old password will no longer work.", _
		  "Next…", mKey.BeginsWith("aes256:"))
		  If newKey = "" Then Return True
		  
		  ApplyEncryption(newKey, "Change the password of this database?", _
		  "The database will be re-encrypted with the new password (" + EncryptionName(newKey) + ").", _
		  "Change Password", "The password was changed.")
		  Return True
		End Function
	#tag EndMenuHandler

	#tag MenuHandler
		Function DatabaseEncrypt() As Boolean Handles DatabaseEncrypt.Action
		  ' v1.26: encrypts a plain database with a password
		  If mDB = Nil Or mKey <> "" Then Return True
		  FlushPendingCell
		  
		  Var pw As New PasswordWindow
		  Var newKey As String = pw.Ask(Self, "Encrypt Database", _
		  "Type a password for this database twice. From now on the password is needed to open it. " + _
		  "If you forget it, the data cannot be recovered.", _
		  "Next…", True)
		  If newKey = "" Then Return True
		  
		  ApplyEncryption(newKey, "Encrypt this database?", _
		  "The whole database file will be encrypted with " + EncryptionName(newKey) + ". " + _
		  "Other programs (DB Browser for SQLite, SQLiteStudio…) will not be able to open it.", _
		  "Encrypt", "The database is now encrypted.")
		  Return True
		End Function
	#tag EndMenuHandler

	#tag MenuHandler
		Function DatabaseRemoveEncryption() As Boolean Handles DatabaseRemoveEncryption.Action
		  ' v1.26: decrypts the database file in place
		  If mDB = Nil Or mKey = "" Then Return True
		  FlushPendingCell
		  
		  ApplyEncryption("", "Remove the encryption from this database?", _
		  "The database file will be decrypted and will no longer need a password. " + _
		  "Anyone who can get the file will be able to read it, with any SQLite program.", _
		  "Remove Encryption", "The encryption was removed. The database no longer has a password.")
		  Return True
		End Function
	#tag EndMenuHandler

	#tag MenuHandler
		Function DatabaseSaveDecryptedCopy() As Boolean Handles DatabaseSaveDecryptedCopy.Action
		  ' v1.26: saves an unencrypted copy of the database; the open database is not changed
		  If mDB = Nil Or mKey = "" Then Return True
		  FlushPendingCell
		  SaveDecryptedCopy
		  Return True
		End Function
	#tag EndMenuHandler


	#tag Method, Flags = &h21
		Private Sub ApplyEncryption(newKey As String, question As String, explanation As String, okCaption As String, doneText As String)
		  ' v1.26: encrypts the open database with newKey, or decrypts it when newKey is "".
		  ' Asks first, with the option to back up the file before changing it.
		  Var dlg As New MessageDialog
		  dlg.IconType = MessageDialog.IconTypes.Caution
		  dlg.Message = question
		  dlg.Explanation = explanation + EndOfLine + EndOfLine + _
		  "The whole file is rewritten. It cannot be undone, so a backup is recommended."
		  dlg.ActionButton.Caption = okCaption
		  dlg.AlternateActionButton.Caption = "Back Up and " + okCaption
		  dlg.AlternateActionButton.Visible = True
		  dlg.CancelButton.Visible = True
		  Var b As MessageDialogButton = dlg.ShowModal(Self)
		  If b = dlg.CancelButton Then
		    StatusLabel.Text = "Nothing was changed."
		    Return
		  End If
		  
		  Var backupNote As String = ""
		  If b = dlg.AlternateActionButton Then
		    Var backupPath As String = BackupDatabase
		    If backupPath = "" Then Return   ' BackupDatabase has shown why
		    backupNote = EndOfLine + EndOfLine + "Backup saved as:" + EndOfLine + backupPath
		    If mKey <> "" Then
		      backupNote = backupNote + EndOfLine + "(the backup still opens with the old password, " + _
		      EncryptionName(mKey) + ")"
		    Else
		      backupNote = backupNote + EndOfLine + "(the backup is not encrypted)"
		    End If
		  End If
		  
		  Try
		    If newKey = "" Then
		      mDB.Decrypt
		    Else
		      mDB.Encrypt(newKey)
		    End If
		    ' Make sure the database can still be read with the new key
		    Var check As RowSet = mDB.SelectSQL("SELECT count(*) FROM sqlite_master")
		    check.Close
		  Catch e As DatabaseException
		    MessageBox("The encryption could not be changed." + EndOfLine + EndOfLine + _
		    e.Message + backupNote)
		    Return
		  End Try
		  
		  mKey = newKey
		  UpdateTitle
		  StatusLabel.Text = doneText
		  
		  Var howToOpen As String
		  If newKey = "" Then
		    howToOpen = "To open it again, leave the Password box empty."
		  Else
		    ' v1.27: the login tries both AES settings, so only the password is needed
		    howToOpen = "To open it again, type the new password (" + EncryptionName(newKey) + ")."
		  End If
		  MessageBox(doneText + EndOfLine + EndOfLine + howToOpen + backupNote)
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function BackupDatabase() As String
		  ' v1.26 (same as in the table editor): copies the database file to
		  ' name-backup-YYYYMMDD-HHMMSS.ext in the same folder.
		  ' Returns the backup's path, or "" if it failed.
		  Var f As FolderItem = mDB.DatabaseFile
		  If f = Nil Or Not f.Exists Then
		    MessageBox("The database file could not be found, so no backup was made. Nothing was changed.")
		    Return ""
		  End If
		  
		  CheckpointWAL
		  
		  Var name As String = f.Name
		  Var ext As String = ""
		  Var dot As Integer = name.IndexOf(".")
		  If dot > 0 Then
		    ext = name.Middle(dot)
		    name = name.Left(dot)
		  End If
		  Var now As DateTime = DateTime.Now
		  Var stamp As String = now.Year.ToString + Pad2(now.Month) + Pad2(now.Day) + "-" + _
		  Pad2(now.Hour) + Pad2(now.Minute) + Pad2(now.Second)
		  
		  Try
		    Var dest As FolderItem = f.Parent.Child(name + "-backup-" + stamp + ext)
		    f.CopyTo(dest)
		    Return dest.NativePath
		  Catch e As RuntimeException
		    MessageBox("The backup could not be made, so nothing was changed." + EndOfLine + e.Message)
		    Return ""
		  End Try
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub CheckpointWAL()
		  ' v1.26: makes sure everything is written into the main database file before it is copied
		  Try
		    Var rs As RowSet = mDB.SelectSQL("PRAGMA wal_checkpoint(TRUNCATE)")
		    rs.Close
		  Catch e As DatabaseException
		    ' Not in WAL mode: nothing to do
		  End Try
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DatabaseFileSize() As Int64
		  ' v1.27: the database file's size in bytes, read fresh from the disk
		  Var f As FolderItem = mDB.DatabaseFile
		  If f = Nil Then Return 0
		  Var fresh As New FolderItem(f.NativePath, FolderItem.PathModes.Native)
		  If Not fresh.Exists Then Return 0
		  Return fresh.Length
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function FormatSize(bytes As Int64) As String
		  ' v1.27: 512 bytes, 12.0 KB, 3.4 MB, 1.2 GB
		  Var d As Double = bytes
		  If bytes < 1024 Then Return bytes.ToString + " bytes"
		  Var units() As String = Array("KB", "MB", "GB", "TB")
		  Var i As Integer = -1
		  While d >= 1024 And i < units.LastIndex
		    d = d / 1024
		    i = i + 1
		  Wend
		  Return d.ToString(Locale.Current, "#,##0.0") + " " + units(i)
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function ListLines(lines() As String, maxLines As Integer) As String
		  ' v1.27: the first maxLines lines as a bullet list, plus "…and n more"
		  Var out() As String
		  For i As Integer = 0 To Min(lines.LastIndex, maxLines - 1)
		    out.Add("  • " + lines(i))
		  Next
		  If lines.Count > maxLines Then
		    Var more As Integer = lines.Count - maxLines
		    out.Add("  …and " + more.ToString + " more")
		  End If
		  Return String.FromArray(out, EndOfLine)
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function PragmaNumber(name As String) As Int64
		  ' v1.27: the value of a PRAGMA that returns one number, e.g. page_count
		  Var rs As RowSet = mDB.SelectSQL("PRAGMA " + name)
		  Var n As Int64 = rs.ColumnAt(0).Int64Value
		  rs.Close
		  Return n
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function BaseFileName() As String
		  ' v1.28: the database file's name without its extension
		  Var name As String = mDisplayName
		  If mDB.DatabaseFile <> Nil Then name = mDB.DatabaseFile.Name
		  Var parts As Integer = name.CountFields(".")
		  If parts > 1 Then
		    Var ext As String = name.NthField(".", parts)
		    Var withoutExt As String = name.Left(name.Length - ext.Length - 1)
		    If withoutExt <> "" Then name = withoutExt
		  End If
		  Return name
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DumpRows(tos As TextOutputStream, table As String) As Integer
		  ' v1.28: writes INSERT statements for every row of a table. SQLite's quote() turns each
		  ' value into an exact SQL literal (NULL, numbers, 'text', X'blob').
		  Var cols() As String = TableColumnNames(table)
		  If cols.Count = 0 Then Return 0
		  Var quotedCols(), parts() As String
		  For Each c As String In cols
		    quotedCols.Add(QuoteIdent(c))
		    parts.Add("quote(" + QuoteIdent(c) + ")")
		  Next
		  Var prefix As String = "INSERT INTO " + QuoteIdent(table) + " (" + String.FromArray(quotedCols, ",") + ") VALUES("
		  Var rs As RowSet = mDB.SelectSQL("SELECT " + String.FromArray(parts, " || ',' || ") + " FROM " + QuoteIdent(table))
		  Var n As Integer
		  For Each r As DatabaseRow In rs
		    tos.Write(prefix + r.ColumnAt(0).StringValue + ");" + Chr(10))
		    n = n + 1
		  Next
		  rs.Close
		  Return n
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function PragmaNumberSQL(sql As String) As Int64
		  ' v1.28: the first value of a query that returns one number
		  Var rs As RowSet = mDB.SelectSQL(sql)
		  Var n As Int64 = rs.ColumnAt(0).Int64Value
		  rs.Close
		  Return n
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function TableColumnNames(table As String) As String()
		  ' v1.28: a table's column names, in order (generated columns are left out)
		  Var cols() As String
		  Var rs As RowSet = mDB.SelectSQL("PRAGMA table_info(" + QuoteIdent(table) + ")")
		  For Each r As DatabaseRow In rs
		    cols.Add(r.Column("name").StringValue)
		  Next
		  rs.Close
		  Return cols
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function SelectionKeyDown() As Boolean
		  ' v1.30: True if Shift, Ctrl or Cmd is held during the click.
		  ' Keyboard.ShiftKey etc. come with the click itself and also work when the app runs
		  ' natively on Wayland, where the Async versions always report False.
		  Return Keyboard.ShiftKey Or Keyboard.ControlKey Or Keyboard.CommandKey _
		  Or Keyboard.AsyncShiftKey Or Keyboard.AsyncControlKey Or Keyboard.AsyncCommandKey
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function EncryptionName(key As String) As String
		  ' v1.26: "AES-256" or "AES-128" for an encryption key, "no encryption" for ""
		  If key = "" Then Return "no encryption"
		  If key.BeginsWith("aes256:") Then Return "AES-256"
		  Return "AES-128"
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function Pad2(n As Integer) As String
		  Var s As String = "0" + n.ToString
		  Return s.Right(2)
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub SaveDecryptedCopy()
		  ' v1.26: copies the database file and decrypts the copy, so other SQLite programs
		  ' can open it. The open database stays encrypted.
		  Var src As FolderItem = mDB.DatabaseFile
		  If src = Nil Or Not src.Exists Then
		    MessageBox("The database file could not be found.")
		    Return
		  End If
		  
		  Var name As String = src.Name
		  Var ext As String = ""
		  Var dot As Integer = name.IndexOf(".")
		  If dot > 0 Then
		    ext = name.Middle(dot)
		    name = name.Left(dot)
		  End If
		  
		  Var dlg As New SaveFileDialog
		  dlg.Title = "Save Decrypted Copy"
		  dlg.SuggestedFileName = name + "-decrypted" + ext
		  dlg.InitialFolder = src.Parent
		  Var dest As FolderItem = dlg.ShowModal(Self)
		  If dest = Nil Then Return
		  If dest.NativePath = src.NativePath Then
		    MessageBox("Please choose a different file name. To decrypt this database itself, " + _
		    "use Database ▸ Remove Encryption… instead.")
		    Return
		  End If
		  
		  CheckpointWAL
		  Try
		    If dest.Exists Then dest.Remove   ' the save dialog has already asked about replacing it
		    src.CopyTo(dest)
		  Catch e As RuntimeException
		    MessageBox("The copy could not be made." + EndOfLine + e.Message)
		    Return
		  End Try
		  
		  ' Decrypt the copy, then check that it opens without a password
		  Var tableCount As Integer
		  Var copy As New SQLiteDatabase
		  copy.DatabaseFile = dest
		  copy.EncryptionKey = mKey
		  Try
		    copy.Connect
		    copy.Decrypt
		    copy.Close
		    
		    Var plain As New SQLiteDatabase
		    plain.DatabaseFile = dest
		    plain.Connect
		    Var rs As RowSet = plain.SelectSQL( _
		    "SELECT count(*) AS n FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%'")
		    tableCount = rs.Column("n").IntegerValue
		    rs.Close
		    plain.Close
		  Catch e As DatabaseException
		    copy.Close
		    Try
		      dest.Remove   ' don't leave a half-done copy behind
		    Catch e2 As RuntimeException
		    End Try
		    MessageBox("The copy could not be decrypted, so it was deleted." + EndOfLine + EndOfLine + e.Message)
		    Return
		  End Try
		  
		  StatusLabel.Text = "Saved a decrypted copy: " + dest.NativePath
		  MessageBox("A decrypted copy was saved (" + tableCount.ToString + " table(s)):" + EndOfLine + _
		  dest.NativePath + EndOfLine + EndOfLine + _
		  "It has no password, so any SQLite program can open it, e.g. DB Browser for SQLite or SQLiteStudio. " + _
		  "Anyone who gets the file can read it too, so keep it safe and delete it when you have finished." + _
		  EndOfLine + EndOfLine + "This database is still encrypted.")
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub UpdateTitle()
		  ' v1.26: the title shows the file name and, if encrypted, the kind of encryption
		  Var t As String = App.kAppName + " – " + mDisplayName   ' v1.32: the app's name from App.kAppName
		  If mKey <> "" Then t = t + "  [encrypted, " + EncryptionName(mKey) + "]"
		  Self.Title = t
		End Sub
	#tag EndMethod

	#tag Property, Flags = &h21
		Private mDisplayName As String
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mMenuRow As Integer = -1
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mKey As String
	#tag EndProperty


	#tag Method, Flags = &h21
		Private Function AddRecordToList(r As DatabaseRow) As Integer
		  ' Appends one database record to DataList and returns its list index.
		  DataList.AddRow("")
		  Var rowIdx As Integer = DataList.LastAddedRowIndex
		  
		  ' Remember how to find this record again (used for UPDATE / DELETE)
		  Var key As New Dictionary
		  If mUsesRowID Then
		    key.Value(kRowIDAlias) = r.Column(kRowIDAlias).Int64Value
		  Else
		    For Each k As String In mKeyColumns
		      key.Value(k) = r.Column(k).Value
		    Next
		  End If
		  DataList.RowTagAt(rowIdx) = key
		  
		  Var offset As Integer = 0
		  If mUsesRowID Then offset = 1
		  
		  For c As Integer = 0 To mColumnNames.LastIndex
		    Var col As DatabaseColumn = r.ColumnAt(c + offset)
		    Var v As Variant = col.Value
		    
		    If v.IsNull Then
		      DataList.CellTextAt(rowIdx, c) = ""
		      DataList.CellTagAt(rowIdx, c) = Nil            ' original was NULL
		    ElseIf mColumnIsBlob(c) Then
		      Var mb As MemoryBlock = col.BlobValue
		      Var size As Integer = 0
		      If mb <> Nil Then size = mb.Size
		      DataList.CellTextAt(rowIdx, c) = "(BLOB, " + size.ToString + " bytes)"
		      DataList.CellTagAt(rowIdx, c) = Nil
		    Else
		      Var s As String = col.StringValue
		      DataList.CellTextAt(rowIdx, c) = s
		      DataList.CellTagAt(rowIdx, c) = s              ' original value
		    End If
		    
		    If mColumnIsBlob(c) Then
		      DataList.CellTypeAt(rowIdx, c) = DesktopListBox.CellTypes.Normal   ' read-only
		    End If
		  Next
		  
		  Return rowIdx
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub AutoSizeColumns()
		  ' v1.21: each column is as wide as its data,
		  ' v1.33: and wide enough for its header too (the header alone counts up to 150),
		  ' so short values no longer shrink the header to "…".
		  ' but text and BLOB columns are never wider than 200, and other columns
		  ' never wider than 400. The user can still drag the dividers in the header.
		  Const kTextMaxWidth As Integer = 200
		  Const kOtherMaxWidth As Integer = 400
		  
		  Var maxWidths() As Integer
		  For c As Integer = 0 To mColumnNames.LastIndex
		    If mColumnIsText(c) Or mColumnIsBlob(c) Then
		      maxWidths.Add(kTextMaxWidth)
		    Else
		      maxWidths.Add(kOtherMaxWidth)
		    End If
		  Next
		  
		  Const kHeaderMaxWidth As Integer = 150
		  ListSizer.FitColumns(DataList, maxWidths, True, kHeaderMaxWidth)
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub BindValue(ps As SQLitePreparedStatement, index As Integer, v As Variant)
		  Select Case v.Type
		  Case Variant.TypeNil
		    ps.BindType(index, SQLitePreparedStatement.SQLITE_NULL)
		    ps.Bind(index, Nil)
		  Case Variant.TypeInt32, Variant.TypeInt64
		    ps.BindType(index, SQLitePreparedStatement.SQLITE_INT64)
		    ps.Bind(index, v.Int64Value)
		  Case Variant.TypeDouble, Variant.TypeSingle, Variant.TypeCurrency
		    ps.BindType(index, SQLitePreparedStatement.SQLITE_DOUBLE)
		    ps.Bind(index, v.DoubleValue)
		  Else
		    ps.BindType(index, SQLitePreparedStatement.SQLITE_TEXT)
		    ps.Bind(index, v.StringValue)
		  End Select
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function BuildKeyWhere(key As Dictionary, keyValues() As Variant) As String
		  ' Returns e.g.  "id" IS ?  and fills keyValues() with the matching values.
		  ' (Arrays are passed by reference, so the caller's array is filled.)
		  Var parts() As String
		  If mUsesRowID Then
		    parts.Add("rowid = ?")
		    keyValues.Add(key.Value(kRowIDAlias))
		  Else
		    For Each k As String In mKeyColumns
		      parts.Add(QuoteIdent(k) + " IS ?")
		      keyValues.Add(key.Value(k))
		    Next
		  End If
		  Return String.FromArray(parts, " AND ")
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function BuildSelectSQL() As String
		  ' SELECT [rowid AS alias,] "col1", "col2", ... FROM "table"
		  Var cols() As String
		  For Each c As String In mColumnNames
		    cols.Add(QuoteIdent(c))
		  Next
		  
		  Var sql As String = "SELECT "
		  If mUsesRowID Then sql = sql + "rowid AS " + QuoteIdent(kRowIDAlias) + ", "
		  sql = sql + String.FromArray(cols, ", ") + " FROM " + QuoteIdent(mCurrentTable)
		  Return sql
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function ConfirmCellChange(row As Integer, column As Integer, oldValue As Variant, newText As String) As Boolean
		  ' Shows a modal OK / Cancel dialog with the old and new value. True = OK (save).
		  Var oldText As String
		  If oldValue.IsNull Then
		    oldText = "(NULL)"
		  Else
		    oldText = ShortValue(oldValue.StringValue)
		  End If

		  Var newShown As String = ShortValue(newText)
		  If newText = "" And Not mColumnNotNull(column) And Not mColumnIsText(column) Then
		    newShown = "(NULL)"
		  End If

		  Var d As New MessageDialog
		  d.IconType = MessageDialog.IconTypes.Question
		  d.Message = "Save the change to " + mCurrentTable + "." + mColumnNames(column) + _
		  " (row " + Str(row + 1) + ")?"
		  d.Explanation = "Old value:  " + oldText + EndOfLine + "New value:  " + newShown
		  d.ActionButton.Caption = "OK"
		  d.CancelButton.Visible = True
		  d.CancelButton.Caption = "Cancel"

		  Var b As MessageDialogButton = d.ShowModal(Self)
		  Return b = d.ActionButton
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub ConfirmPendingCell()
		  ' Runs (via Timer.CallLater) after a cell was left. Waits until the mouse
		  ' button is released, then asks about the change and saves it.
		  If mPendingRow < 0 Then Return
		  If System.MouseDown Then
		    Timer.CallLater(20, AddressOf ConfirmPendingCell)
		    Return
		  End If
		  FlushPendingCell
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub FlushPendingCell()
		  ' Asks about / saves a cell change that is still waiting, straight away.
		  If mPendingRow < 0 Then Return
		  Var r As Integer = mPendingRow
		  Var c As Integer = mPendingColumn
		  mPendingRow = -1
		  mPendingColumn = -1
		  SaveCell(r, c)
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub EndCellEditing()
		  ' Called (via Timer.CallLater) after a change is cancelled: no cell stays open for editing.
		  If DataList.ActiveTextControl <> Nil Then
		    Var r As Integer = mEditRow
		    Var c As Integer = mEditColumn
		    mEditRow = -1
		    mEditColumn = -1
		    mIgnoreCellAction = True
		    DataList.SetFocus
		    mIgnoreCellAction = False
		    If r >= 0 And c >= 0 Then
		      ' Nothing was typed in the newly opened cell, but restore it to be safe
		      Var orig As Variant = DataList.CellTagAt(r, c)
		      If orig.IsNull Then
		        If Not mColumnIsBlob(c) Then DataList.CellTextAt(r, c) = ""
		      Else
		        DataList.CellTextAt(r, c) = orig.StringValue
		      End If
		    End If
		  Else
		    mEditRow = -1
		    mEditColumn = -1
		  End If
		  DataList.Refresh
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function ShortValue(s As String) As String
		  ' Shortens long text for the confirm dialog.
		  If s = "" Then Return "(empty)"
		  If s.Length > 200 Then Return s.Left(200) + "…"
		  Return s
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub DeleteSelectedRows()
		  FlushPendingCell   ' finish a waiting cell change before rows move
		  If mDB = Nil Or mCurrentTable = "" Then Return
		  Var count As Integer = DataList.SelectedRowCount
		  If count = 0 Then Return
		  
		  ' ---- Confirm ---------------------------------------------------------------
		  Var d As New MessageDialog
		  d.Message = "Delete " + count.ToString + " row(s) from '" + mCurrentTable + "'?"
		  d.Explanation = "This cannot be undone."
		  d.ActionButton.Caption = "Delete"
		  d.CancelButton.Visible = True
		  Var b As MessageDialogButton = d.ShowModal(Self)
		  If b <> d.ActionButton Then Return
		  
		  ' ---- Collect selected rows, bottom to top ---------------------------------
		  Var rowsToDelete() As Integer
		  For i As Integer = DataList.RowCount - 1 DownTo 0
		    If DataList.RowSelectedAt(i) Then rowsToDelete.Add(i)
		  Next
		  
		  ' ---- Delete inside one transaction (all or nothing) -----------------------
		  Try
		    mDB.BeginTransaction
		    For Each i As Integer In rowsToDelete
		      Var keyValues() As Variant
		      Var whereClause As String = BuildKeyWhere(DataList.RowTagAt(i), keyValues)
		      Var ps As SQLitePreparedStatement = SQLitePreparedStatement( _
		      mDB.Prepare("DELETE FROM " + QuoteIdent(mCurrentTable) + " WHERE " + whereClause))
		      For k As Integer = 0 To keyValues.LastIndex
		        BindValue(ps, k, keyValues(k))
		      Next
		      ps.ExecuteSQL
		    Next
		    mDB.CommitTransaction
		  Catch e As DatabaseException
		    Try
		      mDB.RollbackTransaction
		    Catch e2 As DatabaseException
		    End Try
		    MessageBox("Could not delete the row(s):" + EndOfLine + e.Message)
		    Return
		  End Try
		  
		  ' ---- Remove from the list (bottom to top keeps indexes valid) ------------
		  For Each i As Integer In rowsToDelete
		    DataList.RemoveRowAt(i)
		  Next
		  
		  StatusLabel.Text = "Deleted " + rowsToDelete.Count.ToString + " row(s) from " + mCurrentTable + "."
		  UpdateButtons
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub InsertRow()
		  FlushPendingCell
		  If mDB = Nil Or mCurrentTable = "" Then Return
		  
		  ' ---- 1. Try a plain insert that uses each column's default ---------------
		  Var inserted As Boolean = False
		  Try
		    mDB.ExecuteSQL("INSERT INTO " + QuoteIdent(mCurrentTable) + " DEFAULT VALUES")
		    inserted = True
		  Catch e As DatabaseException
		    inserted = False
		  End Try
		  
		  ' ---- 2. Fallback: fill NOT NULL columns that have no default -------------
		  If Not inserted Then
		    Var cols() As String
		    Var marks() As String
		    Var vals() As Variant
		    
		    For i As Integer = 0 To mColumnNames.LastIndex
		      ' An INTEGER PRIMARY KEY is filled automatically by SQLite
		      Var isAutoKey As Boolean = (Not mUsesRowID) And mKeyColumns.Count = 1 _
		      And mKeyColumns(0) = mColumnNames(i) And mColumnDeclType(i) = "INTEGER"
		      
		      If mColumnNotNull(i) And Not mColumnHasDefault(i) And Not isAutoKey Then
		        cols.Add(QuoteIdent(mColumnNames(i)))
		        marks.Add("?")
		        If mColumnIsText(i) Then
		          vals.Add("")
		        Else
		          vals.Add(0)
		        End If
		      End If
		    Next
		    
		    If cols.Count > 0 Then
		      Try
		        Var sql As String = "INSERT INTO " + QuoteIdent(mCurrentTable) + _
		        " (" + String.FromArray(cols, ", ") + ") VALUES (" + String.FromArray(marks, ", ") + ")"
		        Var ps As SQLitePreparedStatement = SQLitePreparedStatement(mDB.Prepare(sql))
		        For i As Integer = 0 To vals.LastIndex
		          BindValue(ps, i, vals(i))
		        Next
		        ps.ExecuteSQL
		        inserted = True
		      Catch e As DatabaseException
		        MessageBox("Could not insert a new row:" + EndOfLine + e.Message)
		        Return
		      End Try
		    End If
		  End If
		  
		  If Not inserted Then
		    MessageBox("Could not insert a new row into '" + mCurrentTable + "'.")
		    Return
		  End If
		  
		  ' ---- 3. Read the new record back and add it to the list -------------------
		  Var newIdx As Integer = -1
		  Try
		    Var rs As RowSet = mDB.SelectSQL(BuildSelectSQL + " WHERE rowid = last_insert_rowid()")
		    If Not rs.AfterLastRow Then
		      mLoading = True
		      For Each r As DatabaseRow In rs
		        newIdx = AddRecordToList(r)
		      Next
		      mLoading = False
		    End If
		    rs.Close
		  Catch e As DatabaseException
		    ' e.g. a WITHOUT ROWID table – handled below by reloading
		    mLoading = False
		  End Try
		  
		  If newIdx < 0 Then
		    ' Could not locate it directly: reload the whole table
		    LoadTableData(mCurrentTable)
		    StatusLabel.Text = "New row inserted into " + mCurrentTable + " (table reloaded)."
		    Return
		  End If
		  
		  ' ---- 4. Select it and start editing the first editable cell -------------
		  DataList.SelectedRowIndex = newIdx
		  DataList.ScrollPosition = newIdx
		  StatusLabel.Text = "New row inserted into " + mCurrentTable + ". Fill in the values."
		  UpdateButtons
		  
		  For c As Integer = 0 To mColumnNames.LastIndex
		    If Not mColumnIsBlob(c) Then
		      DataList.EditCellAt(newIdx, c)
		      Exit For
		    End If
		  Next
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub LayoutControls()
		  Var minLeft As Integer = 120
		  Var maxLeft As Integer = Self.Width - 200
		  If maxLeft < minLeft Then maxLeft = minLeft
		  If mSplitX < minLeft Then mSplitX = minLeft
		  If mSplitX > maxLeft Then mSplitX = maxLeft
		  
		  Var listTop As Integer = kMargin
		  Var listHeight As Integer = Self.Height - (kMargin * 3) - kBarHeight
		  If listHeight < 50 Then listHeight = 50
		  Var barTop As Integer = listTop + listHeight + kMargin
		  
		  ' Left: tables
		  TableList.Left = kMargin
		  TableList.Top = listTop
		  TableList.Width = mSplitX - kMargin
		  TableList.Height = listHeight
		  
		  ' Middle: splitter
		  Splitter.Left = mSplitX
		  Splitter.Top = listTop
		  Splitter.Width = kSplitterWidth
		  Splitter.Height = listHeight
		  
		  ' Right: records
		  DataList.Left = mSplitX + kSplitterWidth
		  DataList.Top = listTop
		  DataList.Width = Self.Width - DataList.Left - kMargin
		  DataList.Height = listHeight
		  
		  ' Bottom bar: buttons + status line
		  btnAddRow.Left = kMargin
		  btnAddRow.Top = barTop
		  btnAddRow.Width = kButtonWidth
		  btnAddRow.Height = kBarHeight
		  
		  btnDeleteRow.Left = btnAddRow.Left + kButtonWidth + kMargin
		  btnDeleteRow.Top = barTop
		  btnDeleteRow.Width = kButtonWidth
		  btnDeleteRow.Height = kBarHeight
		  
		  btnNewTable.Left = btnDeleteRow.Left + kButtonWidth + kMargin
		  btnNewTable.Top = barTop
		  btnNewTable.Width = kButtonWidth
		  btnNewTable.Height = kBarHeight
		  
		  btnStructure.Left = btnNewTable.Left + kButtonWidth + kMargin
		  btnStructure.Top = barTop
		  btnStructure.Width = kButtonWidth
		  btnStructure.Height = kBarHeight
		  
		  btnSQL.Left = btnStructure.Left + kButtonWidth + kMargin
		  btnSQL.Top = barTop
		  btnSQL.Width = kButtonWidth
		  btnSQL.Height = kBarHeight
		  
		  StatusLabel.Left = btnSQL.Left + kButtonWidth + (kMargin * 2)
		  StatusLabel.Top = barTop + (kBarHeight - 20) / 2
		  StatusLabel.Width = Max(0, Self.Width - StatusLabel.Left - kMargin)
		  StatusLabel.Height = 20
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub LoadTableData(tableName As String)
		  FlushPendingCell   ' ask about a just-edited cell before the list is cleared
		  mLoading = True
		  
		  DataList.RemoveAllRows
		  mCurrentTable = tableName
		  mColumnNames.RemoveAll
		  mColumnDeclType.RemoveAll
		  mColumnIsBlob.RemoveAll
		  mColumnIsText.RemoveAll
		  mColumnNotNull.RemoveAll
		  mColumnHasDefault.RemoveAll
		  mKeyColumns.RemoveAll
		  
		  Try
		    ' ---- 1. Column information -------------------------------------------
		    Var info As RowSet = mDB.SelectSQL("PRAGMA table_info(" + QuoteIdent(tableName) + ")")
		    For Each r As DatabaseRow In info
		      Var colName As String = r.Column("name").StringValue
		      Var declType As String = r.Column("type").StringValue.Uppercase
		      
		      mColumnNames.Add(colName)
		      mColumnDeclType.Add(declType)
		      mColumnIsBlob.Add(declType.IndexOf("BLOB") >= 0)
		      mColumnIsText.Add(declType = "" Or declType.IndexOf("CHAR") >= 0 _
		      Or declType.IndexOf("CLOB") >= 0 Or declType.IndexOf("TEXT") >= 0)
		      mColumnNotNull.Add(r.Column("notnull").IntegerValue <> 0)
		      mColumnHasDefault.Add(Not r.Column("dflt_value").Value.IsNull)
		      
		      If r.Column("pk").IntegerValue > 0 Then mKeyColumns.Add(colName)
		    Next
		    info.Close
		    
		    ' Identify rows by primary key; fall back to SQLite's hidden rowid
		    mUsesRowID = (mKeyColumns.Count = 0)
		    
		    ' ---- 2. Set up the list columns -------------------------------------
		    DataList.ColumnCount = mColumnNames.Count
		    DataList.HasHeader = True
		    
		    For i As Integer = 0 To mColumnNames.LastIndex
		      DataList.HeaderAt(i) = mColumnNames(i)
		      DataList.ColumnTypeAt(i) = DesktopListBox.CellTypes.TextField   ' editable
		      DataList.ColumnSortDirectionAt(i) = DesktopListBox.SortDirections.Ascending   ' header click sorts
		    Next
		    DataList.SortingColumn = -1   ' show records in table order until a header is clicked
		    mSortAscending = True
		    
		    ' ---- 3. Read the records ---------------------------------------------
		    Var sql As String = BuildSelectSQL
		    If mUsesRowID Then sql = sql + " ORDER BY rowid"
		    Var maxRows As Integer = kMaxRows
		    sql = sql + " LIMIT " + maxRows.ToString
		    
		    Var rs As RowSet = mDB.SelectSQL(sql)
		    For Each r As DatabaseRow In rs
		      Call AddRecordToList(r)
		    Next
		    rs.Close
		    
		    ' Size the columns to suit the data (the user can still drag them)
		    AutoSizeColumns
		    
		    ' ---- 4. Status line --------------------------------------------------
		    Var cnt As RowSet = mDB.SelectSQL("SELECT count(*) FROM " + QuoteIdent(tableName))
		    Var total As Integer = cnt.ColumnAt(0).IntegerValue
		    cnt.Close
		    
		    Var msg As String = tableName + ": " + DataList.RowCount.ToString + " of " + _
		    total.ToString + " record(s). Click a cell to edit (you confirm each change). Ctrl/Shift-click or right-click to select rows. Click a header to sort."
		    If mUsesRowID Then msg = msg + "  [rows identified by rowid]"
		    StatusLabel.Text = msg
		    
		  Catch e As DatabaseException
		    MessageBox("Could not load table '" + tableName + "': " + e.Message)
		    StatusLabel.Text = "Error loading " + tableName
		  End Try
		  
		  mLoading = False
		  UpdateButtons
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub LoadTables()
		  TableList.RemoveAllRows
		  DataList.RemoveAllRows
		  mCurrentTable = ""
		  
		  Try
		    Var rs As RowSet = mDB.SelectSQL( _
		    "SELECT name FROM sqlite_master " + _
		    "WHERE type = 'table' AND name NOT LIKE 'sqlite_%' " + _
		    "ORDER BY name COLLATE NOCASE")
		    
		    For Each r As DatabaseRow In rs
		      TableList.AddRow(r.Column("name").StringValue)
		    Next
		    rs.Close
		  Catch e As DatabaseException
		    MessageBox("Could not read the table list: " + e.Message)
		  End Try
		  
		  StatusLabel.Text = TableList.RowCount.ToString + " table(s). Select a table to view its records."
		  UpdateButtons
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub OpenDatabase(db As SQLiteDatabase, displayName As String, encryptionKey As String = "")
		  ' v1.26: encryptionKey is the key the database was opened with ("" = not encrypted)
		  mDB = db
		  mDisplayName = displayName
		  mKey = encryptionKey
		  UpdateTitle
		  LoadTables
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub ChildWindowClosed(w As DesktopWindow)
		  ' v1.21: the SQL and Structure windows call this when they close,
		  ' so a closed window is never reused
		  If w = mSQLWin Then mSQLWin = Nil
		  If w = mStructureWin Then mStructureWin = Nil
		  If w = mNewTableWin Then mNewTableWin = Nil
		  If w = mEditTableWin Then mEditTableWin = Nil
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub RefreshAfterSQL()
		  ' v1.21: called by the SQL window after a command that may have changed
		  ' the database. Reloads the table list and reselects the table that was open.
		  If mDB = Nil Then Return
		  Var keep As String = mCurrentTable
		  LoadTables
		  If keep = "" Then Return
		  For i As Integer = 0 To TableList.RowCount - 1
		    If TableList.CellTextAt(i, 0) = keep Then
		      TableList.SelectedRowIndex = i   ' fires SelectionChanged, which reloads the records
		      Exit For
		    End If
		  Next
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub ShowEditTable(tableName As String)
		  ' v1.23: opens the table editor on an existing table (called by the Structure window).
		  ' Only one table is edited at a time.
		  If mDB = Nil Or tableName = "" Then Return
		  If mEditTableWin <> Nil Then
		    If mEditTableWin.EditingTable = tableName Then
		      mEditTableWin.Show
		      Return
		    End If
		    mEditTableWin.Close   ' its Closing event clears mEditTableWin
		  End If
		  mEditTableWin = New NewTableWindow
		  mEditTableWin.SetupEdit(mDB, Self, tableName)
		  mEditTableWin.Show
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub ShowNewTableWindow()
		  ' v1.22: opens the New Table window, or brings it to the front if it is already open
		  If mDB = Nil Then Return
		  If mNewTableWin = Nil Then
		    mNewTableWin = New NewTableWindow
		    mNewTableWin.Setup(mDB, Self)
		  End If
		  mNewTableWin.Show
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub ShowTable(tableName As String)
		  ' v1.22: reloads the table list and selects tableName (used after New Table)
		  If mDB = Nil Then Return
		  LoadTables
		  For i As Integer = 0 To TableList.RowCount - 1
		    If TableList.CellTextAt(i, 0) = tableName Then
		      TableList.SelectedRowIndex = i   ' fires SelectionChanged, which loads it
		      Exit For
		    End If
		  Next
		  If mStructureWin <> Nil Then mStructureWin.Setup(mDB, Self, mCurrentTable)
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub ShowSQLWindow()
		  ' v1.21: opens the SQL window, or brings it to the front if it is already open
		  If mDB = Nil Then Return
		  If mSQLWin = Nil Then
		    mSQLWin = New SQLWindow
		    mSQLWin.Setup(mDB, Self, Self.Title)
		  End If
		  mSQLWin.Show
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub ShowStructureWindow()
		  ' v1.21: opens the Structure window on the selected table
		  If mDB = Nil Then Return
		  If mStructureWin = Nil Then
		    mStructureWin = New StructureWindow
		  End If
		  mStructureWin.Setup(mDB, Self, mCurrentTable)
		  mStructureWin.Show
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function QuoteIdent(name As String) As String
		  ' Safely quote a table/column name for SQL: my"table -> "my""table"
		  Return """" + name.ReplaceAll("""", """""") + """"
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub SaveCell(row As Integer, column As Integer)
		  If mDB = Nil Or mCurrentTable = "" Then Return
		  If row < 0 Or row >= DataList.RowCount Then Return
		  If column < 0 Or column > mColumnNames.LastIndex Then Return
		  If mColumnIsBlob(column) Then Return
		  
		  Var newText As String = DataList.CellTextAt(row, column)
		  Var oldValue As Variant = DataList.CellTagAt(row, column)
		  
		  ' ---- Nothing changed? (case-sensitive comparison!) ------------------------
		  If oldValue.IsNull Then
		    If newText = "" Then Return
		  ElseIf oldValue.StringValue.Compare(newText, ComparisonOptions.CaseSensitive) = 0 Then
		    Return
		  End If

		  ' ---- Ask before saving (v1.24; shown after the mouse is released, v1.25) ----
		  If Not ConfirmCellChange(row, column, oldValue, newText) Then
		    ' Cancel: put the original text back and stop editing the cell
		    If oldValue.IsNull Then
		      DataList.CellTextAt(row, column) = ""
		    Else
		      DataList.CellTextAt(row, column) = oldValue.StringValue
		    End If
		    DataList.Refresh
		    ' The click that left the cell may have opened another cell for editing:
		    ' close it now, and again a moment later to be safe.
		    EndCellEditing
		    Timer.CallLater(1, AddressOf EndCellEditing)
		    StatusLabel.Text = "Change cancelled (" + mCurrentTable + "." + mColumnNames(column) + ")"
		    Return
		  End If

		  ' Empty input -> NULL for nullable non-text columns, otherwise empty string
		  Var newValue As Variant
		  If newText = "" And Not mColumnNotNull(column) And Not mColumnIsText(column) Then
		    newValue = Nil
		  Else
		    newValue = newText
		  End If
		  
		  Var key As Dictionary = DataList.RowTagAt(row)
		  Var keyValues() As Variant
		  Var whereClause As String = BuildKeyWhere(key, keyValues)
		  
		  Var colName As String = mColumnNames(column)
		  Var sql As String = "UPDATE " + QuoteIdent(mCurrentTable) + _
		  " SET " + QuoteIdent(colName) + " = ? WHERE " + whereClause
		  
		  ' ---- Execute ---------------------------------------------------------------
		  Var changed As Integer = 0
		  Try
		    Var ps As SQLitePreparedStatement = SQLitePreparedStatement(mDB.Prepare(sql))
		    BindValue(ps, 0, newValue)
		    For i As Integer = 0 To keyValues.LastIndex
		      BindValue(ps, i + 1, keyValues(i))
		    Next
		    ps.ExecuteSQL
		    
		    Var rs As RowSet = mDB.SelectSQL("SELECT changes()")
		    changed = rs.ColumnAt(0).IntegerValue
		    rs.Close
		  Catch e As DatabaseException
		    MessageBox("Could not save the change to '" + colName + "':" + EndOfLine + e.Message)
		  End Try
		  
		  If changed = 0 Then
		    ' Failed or no matching row: restore the original text
		    If oldValue.IsNull Then
		      DataList.CellTextAt(row, column) = ""
		    Else
		      DataList.CellTextAt(row, column) = oldValue.StringValue
		    End If
		    StatusLabel.Text = "Change NOT saved (" + mCurrentTable + "." + colName + ")"
		    Return
		  End If
		  
		  ' ---- Success: remember the new value as the "original" -------------------
		  If newValue.IsNull Then
		    DataList.CellTagAt(row, column) = Nil
		  Else
		    DataList.CellTagAt(row, column) = newText
		  End If
		  
		  ' If a primary-key column was edited, update the row key too
		  If Not mUsesRowID And mKeyColumns.IndexOf(colName) >= 0 Then
		    key.Value(colName) = newValue
		  End If
		  
		  StatusLabel.Text = "Saved " + mCurrentTable + "." + colName + " (row " + str(row + 1) + ")"
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub UpdateButtons()
		  btnAddRow.Enabled = (mDB <> Nil And mCurrentTable <> "")
		  btnDeleteRow.Enabled = btnAddRow.Enabled And DataList.SelectedRowCount > 0
		  btnStructure.Enabled = (mDB <> Nil And TableList.RowCount > 0)
		  btnSQL.Enabled = (mDB <> Nil)
		  btnNewTable.Enabled = (mDB <> Nil)
		End Sub
	#tag EndMethod


	#tag Property, Flags = &h21
		Private mColumnDeclType() As String
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mColumnHasDefault() As Boolean
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mColumnIsBlob() As Boolean
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mColumnIsText() As Boolean
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mColumnNames() As String
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mColumnNotNull() As Boolean
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mCurrentTable As String
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mDB As SQLiteDatabase
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mDragOffset As Integer
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mEditColumn As Integer = -1
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mEditRow As Integer = -1
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mIgnoreCellAction As Boolean
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mPendingColumn As Integer = -1
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mPendingRow As Integer = -1
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mKeyColumns() As String
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mLoading As Boolean
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mSortAscending As Boolean = True
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mSplitX As Integer = 145
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mEditTableWin As NewTableWindow
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mNewTableWin As NewTableWindow
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mSQLWin As SQLWindow
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mStructureWin As StructureWindow
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mUsesRowID As Boolean
	#tag EndProperty


	#tag Constant, Name = kBarHeight, Type = Double, Dynamic = False, Default = \"30", Scope = Private
	#tag EndConstant

	#tag Constant, Name = kButtonWidth, Type = Double, Dynamic = False, Default = \"120", Scope = Private
	#tag EndConstant

	#tag Constant, Name = kMargin, Type = Double, Dynamic = False, Default = \"8", Scope = Private
	#tag EndConstant

	#tag Constant, Name = kMaxRows, Type = Double, Dynamic = False, Default = \"10000", Scope = Private
	#tag EndConstant

	#tag Constant, Name = kRowIDAlias, Type = String, Dynamic = False, Default = \"__xojo_rowid__", Scope = Private
	#tag EndConstant

	#tag Constant, Name = kSplitterWidth, Type = Double, Dynamic = False, Default = \"6", Scope = Private
	#tag EndConstant


#tag EndWindowCode

#tag Events TableList
	#tag Event
		Sub SelectionChanged()
		  If TableList.SelectedRowIndex = DesktopListBox.NoSelection Then Return
		  LoadTableData(TableList.CellTextAt(TableList.SelectedRowIndex, 0))
		  
		  ' v1.21: keep an open Structure window showing the same table
		  If mStructureWin <> Nil Then mStructureWin.Setup(mDB, Self, mCurrentTable)
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events DataList
	#tag Event , Description = 586F6A6F2066697265732074686973207768656E2074686520757365722066696E69736865732065646974696E6720612063656C6C202852657475726E2C205461622C206F7220636C69636B696E672061776179292E
		Sub CellAction(row As Integer, column As Integer)
		  If mLoading Or mIgnoreCellAction Then Return
		  ' v1.25: don't show the confirm dialog while the mouse button is still down
		  ' (the dialog would swallow the button release and the list would keep
		  ' drag-selecting rows). Remember the cell and ask once the button is up.
		  FlushPendingCell
		  mPendingRow = row
		  mPendingColumn = column
		  Timer.CallLater(1, AddressOf ConfirmPendingCell)
		End Sub
	#tag EndEvent
	#tag Event
		Function ConstructContextualMenu(base As DesktopMenuItem, x As Integer, y As Integer) As Boolean
		  ' v1.30: right-click menu for selecting rows without the keyboard, and deleting them
		  If mCurrentTable = "" Then Return False
		  mMenuRow = Me.RowFromXY(x, y)
		  
		  If mMenuRow >= 0 Then
		    If Me.RowSelectedAt(mMenuRow) Then
		      base.AddMenu(New DesktopMenuItem("Remove This Row from Selection", "toggle"))
		    Else
		      base.AddMenu(New DesktopMenuItem("Add This Row to Selection", "toggle"))
		    End If
		  End If
		  base.AddMenu(New DesktopMenuItem("Select All Rows", "all"))
		  base.AddMenu(New DesktopMenuItem("Clear Selection", "none"))
		  base.AddMenu(New DesktopMenuItem(DesktopMenuItem.TextSeparator))
		  Var del As New DesktopMenuItem("Delete Selected Row(s)…", "delete")
		  del.Enabled = Me.SelectedRowCount > 0
		  base.AddMenu(del)
		  Return True
		End Function
	#tag EndEvent

	#tag Event
		Function ContextualMenuItemSelected(selectedItem As DesktopMenuItem) As Boolean
		  ' v1.30: the right-click menu's actions
		  EndCellEditing
		  Select Case selectedItem.Tag.StringValue
		  Case "toggle"
		    If mMenuRow >= 0 And mMenuRow < Me.RowCount Then
		      Me.RowSelectedAt(mMenuRow) = Not Me.RowSelectedAt(mMenuRow)
		    End If
		  Case "all"
		    For i As Integer = 0 To Me.RowCount - 1
		      Me.RowSelectedAt(i) = True
		    Next
		  Case "none"
		    Me.SelectedRowIndex = DesktopListBox.NoSelection
		  Case "delete"
		    DeleteSelectedRows
		  End Select
		  UpdateButtons
		  Return True
		End Function
	#tag EndEvent

	#tag Event
		Sub SelectionChanged()
		  UpdateButtons
		End Sub
	#tag EndEvent
	#tag Event
		Function KeyDown(key As String) As Boolean
		  //This fires only when no cell is being edited. Pressing Delete or Backspace removes the selected rows, after asking for confirmation.
		  
		  
		  If key = Chr(8) Or key = Chr(127) Then
		    DeleteSelectedRows
		    Return True
		  End If
		  Return False
		End Function
	#tag EndEvent
	#tag Event , Description = 54686973206669726573207768656E20612063656C6C207374617274732065646974696E672E2049742072656D656D626572732077686963682063656C6C206973206265696E672065646974656420616E6420707574732074686520637572736F722061742074686520656E64206F662074686520746578742C20736F207468652077686F6C6520746578742069736E2774206C65667420686967686C6967687465642E
		Sub CellFocusReceived(row as Integer, column as Integer)
		  mEditRow = row
		  mEditColumn = column
		  
		  If Me.ActiveTextControl <> Nil Then
		    Me.ActiveTextControl.SelectionStart = Me.ActiveTextControl.Text.Length
		    Me.ActiveTextControl.SelectionLength = 0
		  End If
		  
		  Me.Refresh
		End Sub
	#tag EndEvent
	#tag Event , Description = 412073696E676C6520636C69636B206F70656E73207468652063656C6C20666F722065646974696E672E20412053686966742F4374726C2F436D642D636C69636B2073656C6563747320726F777320696E73746561642C20776869636820796F75206E65656420666F722064656C6574696E67207365766572616C20726F77732E
		Function CellPressed(row As Integer, column As Integer, x As Integer, y As Integer) As Boolean
		  ' v1.30: a right-click opens the row menu (ConstructContextualMenu) instead of editing,
		  ' and leaves the selection as it is, so rows can be added to it one at a time
		  If IsContextualClick Then
		    Return True
		  End If
		  If SelectionKeyDown Then
		    Return False   ' normal multi-row selection
		  End If
		  If column < 0 Or column > mColumnIsBlob.LastIndex Then Return False
		  If mColumnIsBlob(column) Then Return False   ' BLOB cells are read-only
		  
		  Me.SelectedRowIndex = row
		  Me.EditCellAt(row, column)
		  Return True
		End Function
	#tag EndEvent
	#tag Event
		Sub CellFocusLost(row as Integer, column as Integer)
		  mEditRow = -1
		  mEditColumn = -1
		  Me.Refresh
		End Sub
	#tag EndEvent
	#tag Event , Description = 4472617773207468652063656C6C206265696E67206564697465642077697468206120706C61696E206261636B67726F756E6420616E64206120686967686C696768742D636F6C6F7572656420626F726465722C20736F207468652073656C656374696F6E20636F6C6F757220646F65736E2774206869646520746865207465787420616E642074686520637572736F722E
		Function PaintCellBackground(g As Graphics, row As Integer, column As Integer) As Boolean
		  If row = mEditRow And column = mEditColumn Then
		    If Color.IsDarkMode Then
		      g.DrawingColor = Color.RGB(30, 30, 30)
		    Else
		      g.DrawingColor = Color.White
		    End If
		    g.FillRectangle(0, 0, g.Width, g.Height)
		    
		    g.DrawingColor = Color.HighlightColor
		    g.PenSize = 2
		    g.DrawRectangle(0, 0, g.Width, g.Height)
		    Return True
		  End If
		  Return False
		End Function
	#tag EndEvent
	#tag Event
		Function HeaderPressed(column as Integer) As Boolean
		  ' Clicking a header sorts by that column: the first click sorts ascending,
		  ' clicking the same header again reverses the order.
		  ' The direction is tracked in mSortAscending because on Linux the value read
		  ' back from ColumnSortDirectionAt is not reliable after a header click.
		  If column < 0 Or column >= Me.ColumnCount Then Return False
		  
		  If column = Me.SortingColumn Then
		    mSortAscending = Not mSortAscending
		  Else
		    mSortAscending = True
		  End If
		  
		  If mSortAscending Then
		    Me.ColumnSortDirectionAt(column) = DesktopListBox.SortDirections.Ascending
		  Else
		    Me.ColumnSortDirectionAt(column) = DesktopListBox.SortDirections.Descending
		  End If
		  Me.SortingColumn = column
		  Me.Sort
		  Return True   ' handled here, so Xojo does not sort a second time
		End Function
	#tag EndEvent
	#tag Event
		Function RowComparison(row1 as Integer, row2 as Integer, column as Integer, ByRef result as Integer) As Boolean
		  ' Called while sorting after a header click. Numbers are compared as numbers
		  ' (so 2 comes before 10); everything else is compared as text, ignoring case.
		  ' Empty (NULL) cells always go to the end.
		  Var a As String = Me.CellTextAt(row1, column)
		  Var b As String = Me.CellTextAt(row2, column)
		  
		  If a = "" Or b = "" Then
		    If a = "" And b = "" Then
		      result = 0
		    ElseIf a = "" Then
		      result = 1
		    Else
		      result = -1
		    End If
		    ' Keep blanks at the end whichever way the column is sorted
		    If Not mSortAscending Then result = -result
		    Return True
		  End If
		  
		  If IsNumeric(a) And IsNumeric(b) Then
		    Var da As Double = a.ToDouble
		    Var db As Double = b.ToDouble
		    If da < db Then
		      result = -1
		    ElseIf da > db Then
		      result = 1
		    Else
		      result = 0
		    End If
		  Else
		    result = a.Compare(b, ComparisonOptions.CaseInsensitive)
		  End If
		  Return True
		End Function
	#tag EndEvent
#tag EndEvents
#tag Events btnAddRow
	#tag Event
		Sub Pressed()
		  InsertRow
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnDeleteRow
	#tag Event
		Sub Pressed()
		  DeleteSelectedRows
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnNewTable
	#tag Event
		Sub Pressed()
		  ShowNewTableWindow
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnStructure
	#tag Event
		Sub Pressed()
		  ShowStructureWindow
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnSQL
	#tag Event
		Sub Pressed()
		  ShowSQLWindow
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events Splitter
	#tag Event
		Function MouseDown(x As Integer, y As Integer) As Boolean
		  mDragOffset = x
		  Return True   ' needed to receive MouseDrag
		End Function
	#tag EndEvent
	#tag Event
		Sub MouseDrag(x As Integer, y As Integer)
		  mSplitX = Splitter.Left + x - mDragOffset
		  LayoutControls
		End Sub
	#tag EndEvent
	#tag Event
		Sub Paint(g As Graphics, areas() As Rect)
		  ' A faint vertical grip line
		  g.DrawingColor = Color.RGB(128, 128, 128, 120)
		  g.DrawLine(g.Width / 2, 0, g.Width / 2, g.Height)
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
