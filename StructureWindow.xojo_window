#tag DesktopWindow
Begin DesktopWindow StructureWindow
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
   Height          =   560
   ImplicitInstance=   False
   MacProcID       =   0
   MaximumHeight   =   32000
   MaximumWidth    =   32000
   MenuBar         =   ""
   MenuBarVisible  =   False
   MinimumHeight   =   350
   MinimumWidth    =   500
   Resizeable      =   True
   Title           =   "Table Structure"
   Type            =   0
   Visible         =   True
   Width           =   820
   Begin DesktopLabel lblTable
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   8
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   2
      Selectable      =   False
      TabIndex        =   0
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "Table:"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   11
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   50
   End
   Begin DesktopPopupMenu TablePopup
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
      Left            =   64
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Scope           =   2
      SelectedRowIndex=   -1
      TabIndex        =   1
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Choose the table to look at"
      Top             =   8
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   260
   End
   Begin DesktopButton btnEditStructure
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Edit Structure…"
      Default         =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   332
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
      Tooltip         =   "Change the fields of this table (you are asked before anything is changed)"
      Top             =   8
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   130
   End
   Begin DesktopLabel SummaryLabel
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   336
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   2
      Selectable      =   False
      TabIndex        =   2
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   11
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   476
   End
   Begin DesktopListBox ColumnsList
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
      Height          =   300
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
      TabIndex        =   3
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   42
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   804
      _ScrollOffset   =   0
      _ScrollWidth    =   -1
   End
   Begin DesktopLabel lblCreate
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   8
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
      Text            =   "How the table was created (SQL):"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   350
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   400
   End
   Begin DesktopTextArea CreateText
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
      Height          =   178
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
      ReadOnly        =   True
      Scope           =   2
      TabIndex        =   5
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   374
      Transparent     =   False
      Underline       =   False
      UnicodeMode     =   1
      ValidationMask  =   ""
      Visible         =   True
      Width           =   804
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
		  #If TargetWindows Then
		    CreateText.FontName = "Consolas"
		  #ElseIf TargetMacOS Then
		    CreateText.FontName = "Menlo"
		  #Else
		    CreateText.FontName = "Monospace"
		  #EndIf
		  
		  ColumnsList.HasHeader = True
		  ColumnsList.AllowResizableColumns = True
		  ColumnsList.HasHorizontalScrollbar = True
		  ColumnsList.HasVerticalScrollbar = True
		  ColumnsList.GridLineStyle = DesktopListBox.GridLineStyles.Both
		  ColumnsList.ColumnCount = 7
		  ColumnsList.HeaderAt(0) = "#"
		  ColumnsList.HeaderAt(1) = "Column"
		  ColumnsList.HeaderAt(2) = "Declared type"
		  ColumnsList.HeaderAt(3) = "Stored as"
		  ColumnsList.HeaderAt(4) = "Not null"
		  ColumnsList.HeaderAt(5) = "Default"
		  ColumnsList.HeaderAt(6) = "Primary key"
		  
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
		Private Function Affinity(declType As String) As String
		  ' How SQLite actually stores a column, worked out from its declared type
		  ' (SQLite's own rules, applied in this order). For example VARCHAR(50) -> TEXT,
		  ' DOUBLE -> REAL, BIGINT -> INTEGER, no type -> BLOB.
		  Var t As String = declType.Uppercase
		  If t.IndexOf("INT") >= 0 Then Return "INTEGER"
		  If t.IndexOf("CHAR") >= 0 Or t.IndexOf("CLOB") >= 0 Or t.IndexOf("TEXT") >= 0 Then Return "TEXT"
		  If t = "" Or t.IndexOf("BLOB") >= 0 Then Return "BLOB"
		  If t.IndexOf("REAL") >= 0 Or t.IndexOf("FLOA") >= 0 Or t.IndexOf("DOUB") >= 0 Then Return "REAL"
		  Return "NUMERIC"
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub LayoutControls()
		  Const kMargin As Integer = 8
		  
		  lblTable.Left = kMargin
		  lblTable.Top = kMargin + 3
		  TablePopup.Left = lblTable.Left + lblTable.Width + kMargin
		  TablePopup.Top = kMargin
		  btnEditStructure.Left = TablePopup.Left + TablePopup.Width + kMargin
		  btnEditStructure.Top = kMargin
		  SummaryLabel.Left = btnEditStructure.Left + btnEditStructure.Width + kMargin * 2
		  SummaryLabel.Top = kMargin + 3
		  SummaryLabel.Width = Max(0, Self.Width - SummaryLabel.Left - kMargin)
		  
		  ' Columns list gets about 60% of the remaining height, the CREATE text the rest
		  Var top As Integer = TablePopup.Top + TablePopup.Height + kMargin
		  Var avail As Integer = Self.Height - top - kMargin * 3 - 20
		  Var listHeight As Integer = Max(80, avail * 0.6)
		  
		  ColumnsList.Left = kMargin
		  ColumnsList.Top = top
		  ColumnsList.Width = Self.Width - kMargin * 2
		  ColumnsList.Height = listHeight
		  
		  lblCreate.Left = kMargin
		  lblCreate.Top = ColumnsList.Top + listHeight + kMargin
		  
		  CreateText.Left = kMargin
		  CreateText.Top = lblCreate.Top + 20 + kMargin
		  CreateText.Width = Self.Width - kMargin * 2
		  CreateText.Height = Max(40, Self.Height - CreateText.Top - kMargin)
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub LoadStructure(tableName As String)
		  ColumnsList.RemoveAllRows
		  CreateText.Text = ""
		  SummaryLabel.Text = ""
		  If mDB = Nil Or tableName = "" Then Return
		  
		  Self.Title = "Table Structure – " + tableName
		  
		  Try
		    ' ---- 1. One row per column --------------------------------------------
		    Var info As RowSet = mDB.SelectSQL("PRAGMA table_info(" + QuoteIdent(tableName) + ")")
		    Var keyCount As Integer = 0
		    For Each r As DatabaseRow In info
		      Var declType As String = r.Column("type").StringValue
		      Var dflt As Variant = r.Column("dflt_value").Value
		      Var pk As Integer = r.Column("pk").IntegerValue
		      
		      ColumnsList.AddRow("")
		      Var i As Integer = ColumnsList.LastAddedRowIndex
		      ColumnsList.CellTextAt(i, 0) = Str(r.Column("cid").IntegerValue + 1)
		      ColumnsList.CellTextAt(i, 1) = r.Column("name").StringValue
		      If declType = "" Then
		        ColumnsList.CellTextAt(i, 2) = "(none)"
		      Else
		        ColumnsList.CellTextAt(i, 2) = declType
		      End If
		      ColumnsList.CellTextAt(i, 3) = Affinity(declType)
		      If r.Column("notnull").IntegerValue <> 0 Then ColumnsList.CellTextAt(i, 4) = "Yes"
		      If Not dflt.IsNull Then ColumnsList.CellTextAt(i, 5) = dflt.StringValue
		      If pk > 0 Then
		        ColumnsList.CellTextAt(i, 6) = "Yes"
		        keyCount = keyCount + 1
		      End If
		    Next
		    info.Close
		    
		    Var maxWidths() As Integer = Array(0, 200, 200, 0, 0, 200, 0)
		    ListSizer.FitColumns(ColumnsList, maxWidths, True)
		    
		    ' ---- 2. Record count ------------------------------------------------------
		    Var cnt As RowSet = mDB.SelectSQL("SELECT count(*) FROM " + QuoteIdent(tableName))
		    Var total As Integer = cnt.ColumnAt(0).IntegerValue
		    cnt.Close
		    
		    Var summary As String = ColumnsList.RowCount.ToString + " column(s), " + total.ToString + " record(s)."
		    If keyCount = 0 Then summary = summary + " No primary key (rows are found by rowid)."
		    SummaryLabel.Text = summary
		    
		    ' ---- 3. The SQL that created the table, its indexes and triggers ------------
		    Var ps As SQLitePreparedStatement = SQLitePreparedStatement(mDB.Prepare( _
		    "SELECT type, sql FROM sqlite_master WHERE tbl_name = ? AND sql IS NOT NULL " + _
		    "ORDER BY CASE type WHEN 'table' THEN 0 WHEN 'index' THEN 1 ELSE 2 END, name"))
		    ps.BindType(0, SQLitePreparedStatement.SQLITE_TEXT)
		    ps.Bind(0, tableName)
		    Var defs As RowSet = ps.SelectSQL
		    Var parts() As String
		    For Each r As DatabaseRow In defs
		      parts.Add(r.Column("sql").StringValue.Trim + ";")
		    Next
		    defs.Close
		    CreateText.Text = String.FromArray(parts, EndOfLine + EndOfLine)
		    
		  Catch e As DatabaseException
		    SummaryLabel.Text = "Could not read the structure: " + e.Message
		  End Try
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function QuoteIdent(name As String) As String
		  Return """" + name.ReplaceAll("""", """""") + """"
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub Setup(db As SQLiteDatabase, owner As MainWindow, tableName As String)
		  ' Called by MainWindow. Fills the table menu and shows tableName
		  ' (or the first table when tableName is empty).
		  mDB = db
		  mOwner = owner
		  
		  mFilling = True
		  TablePopup.RemoveAllRows
		  Try
		    Var rs As RowSet = mDB.SelectSQL( _
		    "SELECT name FROM sqlite_master " + _
		    "WHERE type = 'table' AND name NOT LIKE 'sqlite_%' " + _
		    "ORDER BY name COLLATE NOCASE")
		    For Each r As DatabaseRow In rs
		      TablePopup.AddRow(r.Column("name").StringValue)
		    Next
		    rs.Close
		  Catch e As DatabaseException
		    SummaryLabel.Text = "Could not read the table list: " + e.Message
		  End Try
		  
		  Var pick As Integer = -1
		  For i As Integer = 0 To TablePopup.RowCount - 1
		    If TablePopup.RowTextAt(i) = tableName Then pick = i
		  Next
		  If pick < 0 And TablePopup.RowCount > 0 Then pick = 0
		  TablePopup.SelectedRowIndex = pick
		  mFilling = False
		  
		  If pick >= 0 Then LoadStructure(TablePopup.RowTextAt(pick))
		End Sub
	#tag EndMethod


	#tag Property, Flags = &h21
		Private mDB As SQLiteDatabase
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mFilling As Boolean
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mOwner As MainWindow
	#tag EndProperty


#tag EndWindowCode

#tag Events btnEditStructure
	#tag Event
		Sub Pressed()
		  ' v1.23: open the table editor on the table shown here
		  If mOwner = Nil Or TablePopup.SelectedRowIndex < 0 Then Return
		  mOwner.ShowEditTable(TablePopup.SelectedRowText)
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events TablePopup
	#tag Event
		Sub SelectionChanged(item As DesktopMenuItem)
		  If mFilling Then Return
		  If Me.SelectedRowIndex < 0 Then Return
		  LoadStructure(Me.SelectedRowText)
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
