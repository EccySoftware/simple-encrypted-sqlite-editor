#tag DesktopWindow
Begin DesktopWindow SQLWindow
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
   ImplicitInstance=   False
   MacProcID       =   0
   MaximumHeight   =   32000
   MaximumWidth    =   32000
   MenuBar         =   ""
   MenuBarVisible  =   False
   MinimumHeight   =   350
   MinimumWidth    =   500
   Resizeable      =   True
   Title           =   "SQL Query"
   Type            =   0
   Visible         =   True
   Width           =   900
   Begin DesktopTextArea SQLText
      AllowAutoDeactivate=   True
      AllowFocusRing  =   True
      AllowSpellChecking=   False
      AllowStyledText =   False
      AllowTabs       =   False
      BackgroundColor =   &cFFFFFF
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Format          =   ""
      HasBorder       =   True
      HasHorizontalScrollbar=   False
      HasVerticalScrollbar=   True
      Height          =   200
      HideSelection   =   True
      Index           =   -2147483648
      Italic          =   False
      Left            =   8
      LineHeight      =   0.0
      LineSpacing     =   1.0
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MaximumCharactersAllowed=   0
      Multiline       =   True
      ReadOnly        =   False
      Scope           =   2
      TabIndex        =   0
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   8
      Transparent     =   False
      Underline       =   False
      UnicodeMode     =   1
      ValidationMask  =   ""
      Visible         =   True
      Width           =   884
   End
   Begin DesktopButton btnRun
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Run"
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
      TabIndex        =   1
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Run the SQL (Ctrl+Enter). If some text is selected, only that is run."
      Top             =   216
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   120
   End
   Begin DesktopButton btnClearSQL
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Clear"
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
      TabIndex        =   2
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Clear the SQL box"
      Top             =   216
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   120
   End
   Begin DesktopLabel SQLStatus
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   272
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   2
      Selectable      =   False
      TabIndex        =   3
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "Type an SQL command and press Run (or Ctrl+Enter)."
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   219
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   620
   End
   Begin DesktopListBox ResultList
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
      Height          =   392
      Index           =   -2147483648
      InitialValue    =   ""
      Italic          =   False
      Left            =   8
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      RequiresSelection=   False
      RowSelectionType=   0
      Scope           =   2
      TabIndex        =   4
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   250
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   884
      _ScrollOffset   =   0
      _ScrollWidth    =   -1
   End
End
#tag EndDesktopWindow

#tag WindowCode
	#tag Event
		Sub Closing()
		  ' Tell the main window this window has gone, so it opens a fresh one next time
		  If mOwner <> Nil Then mOwner.ChildWindowClosed(Self)
		  mOwner = Nil
		  mDB = Nil
		End Sub
	#tag EndEvent

	#tag Event
		Sub Opening()
		  ' A fixed-width font makes SQL easier to read
		  #If TargetWindows Then
		    SQLText.FontName = "Consolas"
		  #ElseIf TargetMacOS Then
		    SQLText.FontName = "Menlo"
		  #Else
		    SQLText.FontName = "Monospace"
		  #EndIf
		  
		  ResultList.HasHeader = True
		  ResultList.AllowResizableColumns = True
		  ResultList.HasHorizontalScrollbar = True
		  ResultList.HasVerticalScrollbar = True
		  ResultList.GridLineStyle = DesktopListBox.GridLineStyles.Both
		  ResultList.RowSelectionType = DesktopListBox.RowSelectionTypes.Multiple
		  ResultList.ColumnCount = 1
		  ResultList.HeaderAt(0) = "Result"
		  
		  LayoutControls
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


	#tag Method, Flags = &h21
		Private Function CellText(col As DatabaseColumn) As String
		  ' Turns one result value into text for the list.
		  ' NULL shows as (NULL), binary data as (BLOB, n bytes), long text is cut short.
		  Const kMaxChars As Integer = 1000
		  
		  Var v As Variant = col.Value
		  If v.IsNull Then Return "(NULL)"
		  
		  If v.Type = Variant.TypeString Or v.Type = Variant.TypeText Then
		    Var s As String = col.StringValue
		    If s.Encoding = Nil Then
		      ' No text encoding: either plain text from a BLOB column, or binary data
		      If Encodings.UTF8.IsValidData(s) Then
		        s = s.DefineEncoding(Encodings.UTF8)
		      Else
		        Return "(BLOB, " + s.Bytes.ToString + " bytes)"
		      End If
		    End If
		    s = s.ReplaceLineEndings(" ")
		    If s.Length > kMaxChars Then s = s.Left(kMaxChars) + "…"
		    Return s
		  End If
		  
		  Return col.StringValue
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub LayoutControls()
		  Const kMargin As Integer = 8
		  Const kBarHeight As Integer = 30
		  Const kButtonWidth As Integer = 120
		  
		  ' SQL box: top third of the window
		  Var sqlHeight As Integer = Max(80, (Self.Height - kBarHeight - kMargin * 4) / 3)
		  SQLText.Left = kMargin
		  SQLText.Top = kMargin
		  SQLText.Width = Self.Width - kMargin * 2
		  SQLText.Height = sqlHeight
		  
		  ' Button bar under the SQL box
		  Var barTop As Integer = SQLText.Top + sqlHeight + kMargin
		  btnRun.Left = kMargin
		  btnRun.Top = barTop
		  btnRun.Width = kButtonWidth
		  btnRun.Height = kBarHeight
		  
		  btnClearSQL.Left = btnRun.Left + kButtonWidth + kMargin
		  btnClearSQL.Top = barTop
		  btnClearSQL.Width = kButtonWidth
		  btnClearSQL.Height = kBarHeight
		  
		  SQLStatus.Left = btnClearSQL.Left + kButtonWidth + kMargin * 2
		  SQLStatus.Top = barTop + (kBarHeight - 20) / 2
		  SQLStatus.Width = Max(0, Self.Width - SQLStatus.Left - kMargin)
		  SQLStatus.Height = 20
		  
		  ' Results: the rest of the window
		  ResultList.Left = kMargin
		  ResultList.Top = barTop + kBarHeight + kMargin
		  ResultList.Width = Self.Width - kMargin * 2
		  ResultList.Height = Max(50, Self.Height - ResultList.Top - kMargin)
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function ReturnsRows(sql As String) As Boolean
		  ' True for commands that give back a list of rows (SELECT, PRAGMA, ...)
		  Var first As String = sql.Trim.ReplaceLineEndings(" ").NthField(" ", 1).Uppercase
		  first = first.NthField("(", 1)
		  Select Case first
		  Case "SELECT", "PRAGMA", "WITH", "EXPLAIN", "VALUES"
		    Return True
		  End Select
		  Return False
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub RunSQL()
		  If mDB = Nil Then Return
		  
		  ' Run the selected text if there is any, otherwise the whole box
		  Var sql As String = SQLText.SelectedText.Trim
		  If sql = "" Then sql = SQLText.Text.Trim
		  If sql = "" Then
		    ShowStatus("Nothing to run. Type an SQL command first.", False)
		    Return
		  End If
		  
		  Var started As Double = System.Microseconds
		  
		  Try
		    If ReturnsRows(sql) Then
		      Var rs As RowSet = mDB.SelectSQL(sql)
		      Var shown As Integer = ShowRowSet(rs)
		      rs.Close
		      Var ms As Integer = (System.Microseconds - started) / 1000
		      Var msg As String = shown.ToString + " row(s) returned in " + ms.ToString + " ms."
		      Var limit As Integer = kMaxRows
		      If shown >= limit Then msg = msg + " (only the first " + limit.ToString + " are shown)"
		      ShowStatus(msg, False)
		      ' A PRAGMA can change settings, so let the main window refresh
		      If sql.Trim.Uppercase.BeginsWith("PRAGMA") And mOwner <> Nil Then mOwner.RefreshAfterSQL
		    Else
		      mDB.ExecuteSQL(sql)
		      Var ms As Integer = (System.Microseconds - started) / 1000
		      
		      Var changed As Integer = 0
		      Var c As RowSet = mDB.SelectSQL("SELECT changes()")
		      changed = c.ColumnAt(0).IntegerValue
		      c.Close
		      
		      ResultList.RemoveAllRows
		      ResultList.ColumnCount = 1
		      ResultList.HeaderAt(0) = "Result"
		      ResultList.AddRow("Done. " + changed.ToString + " row(s) changed.")
		      ResultList.ColumnWidths = "*"
		      ShowStatus("Command run in " + ms.ToString + " ms. " + changed.ToString + " row(s) changed.", False)
		      
		      ' The command may have changed tables or records: refresh the main window
		      If mOwner <> Nil Then mOwner.RefreshAfterSQL
		    End If
		    
		  Catch e As DatabaseException
		    ResultList.RemoveAllRows
		    ResultList.ColumnCount = 1
		    ResultList.HeaderAt(0) = "Error"
		    ResultList.AddRow(e.Message)
		    ResultList.ColumnWidths = "*"
		    ShowStatus("Error: " + e.Message, True)
		  End Try
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub Setup(db As SQLiteDatabase, owner As MainWindow, ownerTitle As String)
		  ' Called by MainWindow straight after New SQLWindow
		  mDB = db
		  mOwner = owner
		  Self.Title = ownerTitle.Replace(App.kAppName, "SQL Query")   ' v1.32
		  SQLText.SetFocus
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function ShowRowSet(rs As RowSet) As Integer
		  ' Fills ResultList with the rows and returns how many rows were shown
		  ResultList.RemoveAllRows
		  ResultList.SortingColumn = -1
		  
		  Var cols As Integer = rs.ColumnCount
		  If cols < 1 Then
		    ResultList.ColumnCount = 1
		    ResultList.HeaderAt(0) = "Result"
		    ResultList.AddRow("(no columns)")
		    Return 0
		  End If
		  
		  ResultList.ColumnCount = cols
		  If rs.AfterLastRow Then
		    ' No rows, so the column names cannot be read
		    For i As Integer = 0 To cols - 1
		      ResultList.HeaderAt(i) = "Column " + Str(i + 1)
		    Next
		    ResultList.ColumnWidths = ""
		    Return 0
		  End If
		  
		  For i As Integer = 0 To cols - 1
		    ResultList.HeaderAt(i) = rs.ColumnAt(i).Name
		  Next
		  
		  Var count As Integer = 0
		  While Not rs.AfterLastRow And count < kMaxRows
		    ResultList.AddRow("")
		    Var r As Integer = ResultList.LastAddedRowIndex
		    For i As Integer = 0 To cols - 1
		      ResultList.CellTextAt(r, i) = CellText(rs.ColumnAt(i))
		    Next
		    count = count + 1
		    rs.MoveToNextRow
		  Wend
		  
		  ' Size the columns to the data, at most 200 wide (drag to change)
		  Var maxWidths() As Integer
		  For i As Integer = 0 To cols - 1
		    maxWidths.Add(200)
		  Next
		  ListSizer.FitColumns(ResultList, maxWidths, True)
		  
		  Return count
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub ShowStatus(msg As String, isError As Boolean)
		  SQLStatus.Text = msg
		  SQLStatus.Tooltip = msg
		  If isError Then
		    SQLStatus.TextColor = Color.RGB(200, 0, 0)
		  Else
		    SQLStatus.TextColor = Color.TextColor
		  End If
		End Sub
	#tag EndMethod


	#tag Property, Flags = &h21
		Private mDB As SQLiteDatabase
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mOwner As MainWindow
	#tag EndProperty


	#tag Constant, Name = kMaxRows, Type = Double, Dynamic = False, Default = \"10000", Scope = Private
	#tag EndConstant


#tag EndWindowCode

#tag Events SQLText
	#tag Event
		Function KeyDown(key As String) As Boolean
		  ' Ctrl+Enter (Cmd+Enter on a Mac) runs the SQL
		  If (key = Chr(13) Or key = Chr(3)) And (Keyboard.AsyncControlKey Or Keyboard.AsyncCommandKey) Then
		    RunSQL
		    Return True
		  End If
		  Return False
		End Function
	#tag EndEvent
#tag EndEvents
#tag Events btnRun
	#tag Event
		Sub Pressed()
		  RunSQL
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnClearSQL
	#tag Event
		Sub Pressed()
		  SQLText.Text = ""
		  SQLText.SetFocus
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
