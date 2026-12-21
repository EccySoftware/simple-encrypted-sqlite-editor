#tag DesktopWindow
Begin DesktopWindow NewTableWindow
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
   Height          =   620
   ImplicitInstance=   False
   MacProcID       =   0
   MaximumHeight   =   32000
   MaximumWidth    =   32000
   MenuBar         =   ""
   MenuBarVisible  =   False
   MinimumHeight   =   500
   MinimumWidth    =   660
   Resizeable      =   True
   Title           =   "New Table"
   Type            =   0
   Visible         =   True
   Width           =   740
   Begin DesktopLabel lblTableName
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
      Text            =   "Table name:"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   11
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   100
   End
   Begin DesktopTextField txtTableName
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
      Left            =   112
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MaximumCharactersAllowed=   0
      Password        =   False
      ReadOnly        =   False
      Scope           =   "2"
      TabIndex        =   1
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   "The name of the new table"
      Top             =   8
      Transparent     =   False
      Underline       =   False
      ValidationMask  =   ""
      Visible         =   True
      Width           =   260
   End
   Begin DesktopLabel lblFieldName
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
      TabIndex        =   2
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "Field name:"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   55
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   100
   End
   Begin DesktopTextField txtFieldName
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
      Left            =   112
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MaximumCharactersAllowed=   0
      Password        =   False
      ReadOnly        =   False
      Scope           =   "2"
      TabIndex        =   3
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   "The name of the field (column)"
      Top             =   52
      Transparent     =   False
      Underline       =   False
      ValidationMask  =   ""
      Visible         =   True
      Width           =   170
   End
   Begin DesktopLabel lblType
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   294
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
      Text            =   "Type:"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   55
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   44
   End
   Begin DesktopPopupMenu popType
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
      Left            =   340
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Scope           =   2
      SelectedRowIndex=   -1
      TabIndex        =   5
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "The kind of data this field holds"
      Top             =   52
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   150
   End
   Begin DesktopLabel lblSize
      AllowAutoDeactivate=   True
      Bold            =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   20
      Index           =   -2147483648
      Italic          =   False
      Left            =   502
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   2
      Selectable      =   False
      TabIndex        =   6
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "Size:"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   55
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   40
   End
   Begin DesktopTextField txtSize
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
      Left            =   544
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MaximumCharactersAllowed=   0
      Password        =   False
      ReadOnly        =   False
      Scope           =   "2"
      TabIndex        =   7
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   "VARCHAR/CHAR: number of characters, e.g. 50. DECIMAL: digits and decimals, e.g. 10,2"
      Top             =   52
      Transparent     =   False
      Underline       =   False
      ValidationMask  =   ""
      Visible         =   True
      Width           =   70
   End
   Begin DesktopCheckBox chkNotNull
      AllowAutoDeactivate=   True
      Bold            =   False
      Caption         =   "Not null"
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   22
      Index           =   -2147483648
      Italic          =   False
      Left            =   112
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Scope           =   "2"
      TabIndex        =   8
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "The field must always have a value"
      Top             =   88
      Transparent     =   False
      Underline       =   False
      Value           =   False
      Visible         =   True
      VisualState     =   0
      Width           =   100
   End
   Begin DesktopCheckBox chkPrimaryKey
      AllowAutoDeactivate=   True
      Bold            =   False
      Caption         =   "Primary key"
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   22
      Index           =   -2147483648
      Italic          =   False
      Left            =   216
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Scope           =   "2"
      TabIndex        =   9
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "This field identifies each record. Tick it on several fields for a combined key."
      Top             =   88
      Transparent     =   False
      Underline       =   False
      Value           =   False
      Visible         =   True
      VisualState     =   0
      Width           =   120
   End
   Begin DesktopCheckBox chkAutoInc
      AllowAutoDeactivate=   True
      Bold            =   False
      Caption         =   "Auto increment"
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   22
      Index           =   -2147483648
      Italic          =   False
      Left            =   340
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Scope           =   "2"
      TabIndex        =   10
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Only for a single INTEGER primary key: SQLite numbers new records 1, 2, 3 ..."
      Top             =   88
      Transparent     =   False
      Underline       =   False
      Value           =   False
      Visible         =   True
      VisualState     =   0
      Width           =   140
   End
   Begin DesktopCheckBox chkUnique
      AllowAutoDeactivate=   True
      Bold            =   False
      Caption         =   "Unique"
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   22
      Index           =   -2147483648
      Italic          =   False
      Left            =   484
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Scope           =   "2"
      TabIndex        =   11
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "No two records may have the same value"
      Top             =   88
      Transparent     =   False
      Underline       =   False
      Value           =   False
      Visible         =   True
      VisualState     =   0
      Width           =   90
   End
   Begin DesktopLabel lblDefault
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
      TabIndex        =   12
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "Default:"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   123
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   100
   End
   Begin DesktopTextField txtDefault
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
      Left            =   112
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MaximumCharactersAllowed=   0
      Password        =   False
      ReadOnly        =   False
      Scope           =   "2"
      TabIndex        =   13
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   "Value used when none is given, e.g. 0, Unknown or CURRENT_TIMESTAMP. Leave empty for none."
      Top             =   120
      Transparent     =   False
      Underline       =   False
      ValidationMask  =   ""
      Visible         =   True
      Width           =   170
   End
   Begin DesktopButton btnAddField
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Add Field"
      Default         =   True
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   294
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   2
      TabIndex        =   14
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Add this field to the list (Return)"
      Top             =   120
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   110
   End
   Begin DesktopButton btnUpdateField
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Update Field"
      Default         =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   412
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   2
      TabIndex        =   15
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Save the changes to the field selected in the list"
      Top             =   120
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   110
   End
   Begin DesktopButton btnRemoveField
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Remove Field"
      Default         =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   530
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   2
      TabIndex        =   16
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Remove the field selected in the list"
      Top             =   120
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   110
   End
   Begin DesktopListBox FieldList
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
      Height          =   190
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
      TabIndex        =   17
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   ""
      Top             =   156
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   724
      _ScrollOffset   =   0
      _ScrollWidth    =   -1
   End
   Begin DesktopButton btnMoveUp
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Move Up"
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
      TabIndex        =   18
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Move the selected field up"
      Top             =   354
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   110
   End
   Begin DesktopButton btnMoveDown
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Move Down"
      Default         =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   126
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   2
      TabIndex        =   19
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Move the selected field down"
      Top             =   354
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   110
   End
   Begin DesktopLabel lblSQL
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
      TabIndex        =   20
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "SQL that will be run:"
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   390
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   300
   End
   Begin DesktopTextArea SQLPreview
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
      Height          =   150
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
      TabIndex        =   21
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   ""
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   414
      Transparent     =   False
      Underline       =   False
      UnicodeMode     =   1
      ValidationMask  =   ""
      Visible         =   True
      Width           =   724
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
      Left            =   8
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      Multiline       =   False
      Scope           =   2
      Selectable      =   False
      TabIndex        =   22
      TabPanelIndex   =   0
      TabStop         =   True
      Text            =   "Add at least one field, then press Create Table."
      TextAlignment   =   0
      TextColor       =   &c000000
      Tooltip         =   ""
      Top             =   583
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   460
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
      Left            =   494
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   2
      TabIndex        =   23
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Run the SQL (Ctrl+Enter). If some text is selected, only that is run."
      Top             =   578
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   110
   End
   Begin DesktopButton btnCreate
      AllowAutoDeactivate=   True
      Bold            =   False
      Cancel          =   False
      Caption         =   "Create Table"
      Default         =   False
      Enabled         =   True
      FontName        =   "System"
      FontSize        =   0.0
      FontUnit        =   0
      Height          =   26
      Index           =   -2147483648
      Italic          =   False
      Left            =   622
      LockBottom      =   False
      LockedInPosition=   False
      LockLeft        =   True
      LockRight       =   False
      LockTop         =   True
      MacButtonStyle  =   0
      Scope           =   2
      TabIndex        =   24
      TabPanelIndex   =   0
      TabStop         =   True
      Tooltip         =   "Run the SQL (Ctrl+Enter). If some text is selected, only that is run."
      Top             =   578
      Transparent     =   False
      Underline       =   False
      Visible         =   True
      Width           =   110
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
		  ' The field types offered in the drop-down
		  For Each t As String In Array("INTEGER", "TEXT", "VARCHAR", "CHAR", "REAL", "DOUBLE", _
		    "NUMERIC", "DECIMAL", "BOOLEAN", "DATE", "DATETIME", "BLOB")
		    popType.AddRow(t)
		  Next
		  popType.SelectedRowIndex = 1   ' TEXT
		  
		  FieldList.HasHeader = True
		  FieldList.ColumnCount = 6
		  FieldList.HeaderAt(0) = "Field"
		  FieldList.HeaderAt(1) = "Type"
		  FieldList.HeaderAt(2) = "Not null"
		  FieldList.HeaderAt(3) = "Primary key"
		  FieldList.HeaderAt(4) = "Unique"
		  FieldList.HeaderAt(5) = "Default"
		  FieldList.ColumnWidths = "30%,20%,12%,14%,10%,14%"
		  FieldList.GridLineStyle = DesktopListBox.GridLineStyles.Both
		  
		  #If TargetWindows Then
		    SQLPreview.FontName = "Consolas"
		  #ElseIf TargetMacOS Then
		    SQLPreview.FontName = "Menlo"
		  #Else
		    SQLPreview.FontName = "Monospace"
		  #EndIf
		  SQLPreview.ReadOnly = True
		  
		  UpdateFieldControls
		  UpdatePreview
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
		Private Sub AddOrUpdateField(row As Integer)
		  ' Adds the field in the editor to the list (row = -1), or replaces list row "row"
		  Var name As String = txtFieldName.Text.Trim
		  If name = "" Then
		    ShowStatus("Type a field name first.", True)
		    txtFieldName.SetFocus
		    Return
		  End If
		  
		  ' Field names must be unique (SQLite ignores case)
		  For i As Integer = 0 To FieldList.RowCount - 1
		    If i <> row And FieldList.CellTextAt(i, 0).Compare(name, ComparisonOptions.CaseInsensitive) = 0 Then
		      ShowStatus("There is already a field called " + name + ".", True)
		      txtFieldName.SetFocus
		      Return
		    End If
		  Next
		  
		  Var typeName As String = popType.SelectedRowText
		  Var size As String = txtSize.Text.Trim.ReplaceAll(" ", "")
		  If Not txtSize.Enabled Then size = ""
		  If size <> "" And Not IsValidSize(size) Then
		    ShowStatus("Size must be a number, e.g. 50, or for DECIMAL two numbers, e.g. 10,2.", True)
		    txtSize.SetFocus
		    Return
		  End If
		  
		  Var d As New Dictionary
		  d.Value("name") = name
		  d.Value("type") = typeName
		  d.Value("size") = size
		  d.Value("notnull") = chkNotNull.Value
		  d.Value("pk") = chkPrimaryKey.Value
		  d.Value("autoinc") = chkAutoInc.Enabled And chkAutoInc.Value
		  d.Value("unique") = chkUnique.Value
		  d.Value("dflt") = txtDefault.Text.Trim
		  
		  ' v1.23: remember which existing column this field was (empty for a new field)
		  d.Value("orig") = ""
		  If row >= 0 Then
		    Var old As Dictionary = FieldList.RowTagAt(row)
		    If old.HasKey("orig") Then d.Value("orig") = old.Value("orig")
		  End If
		  
		  Var action As String = "updated"
		  If row < 0 Then
		    FieldList.AddRow("")
		    row = FieldList.LastAddedRowIndex
		    action = "added"
		  End If
		  ShowFieldInList(row, d)
		  
		  ' Clear the editor ready for the next field
		  FieldList.SelectedRowIndex = DesktopListBox.NoSelection
		  ClearEditor
		  UpdatePreview
		  ShowStatus("Field " + name + " " + action + ". Add another, or press " + btnCreate.Caption.ReplaceAll("…", "") + ".", False)
		  txtFieldName.SetFocus
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function BuildCreateSQL() As String
		  Return BuildCreateSQLNamed(txtTableName.Text.Trim)
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function BuildCreateSQLNamed(tableName As String) As String
		  ' The CREATE TABLE statement for the fields entered so far, using tableName
		  If tableName = "" Or FieldList.RowCount = 0 Then Return ""
		  
		  Var singlePK As Boolean = (PrimaryKeyCount = 1)
		  Var pkNames() As String
		  Var lines() As String
		  For i As Integer = 0 To FieldList.RowCount - 1
		    Var d As Dictionary = FieldList.RowTagAt(i)
		    lines.Add("  " + FieldSQL(d, singlePK))
		    If d.Value("pk").BooleanValue Then pkNames.Add(QuoteIdent(d.Value("name").StringValue))
		  Next
		  ' Several primary-key fields make a combined key
		  If pkNames.Count > 1 Then lines.Add("  PRIMARY KEY (" + String.FromArray(pkNames, ", ") + ")")
		  
		  Var sql As String = "CREATE TABLE " + QuoteIdent(tableName) + " (" + EndOfLine + _
		  String.FromArray(lines, "," + EndOfLine) + EndOfLine + ")"
		  If mWithoutRowID Then sql = sql + " WITHOUT ROWID"   ' v1.23: keep this option when editing
		  Return sql
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub ApplyChanges()
		  ' v1.23: checks the edited structure, shows a warning listing every change,
		  ' then rebuilds the table if the user agrees.
		  If mDB = Nil Then Return
		  Var newName As String = txtTableName.Text.Trim
		  If newName = "" Then
		    ShowStatus("Type a name for the table.", True)
		    txtTableName.SetFocus
		    Return
		  End If
		  If FieldList.RowCount = 0 Then
		    ShowStatus("A table must keep at least one field.", True)
		    Return
		  End If
		  If txtFieldName.Text.Trim <> "" And FieldList.SelectedRowIndex = DesktopListBox.NoSelection Then
		    ShowStatus("Field " + txtFieldName.Text.Trim + " has not been added yet. Press Add Field or clear the name.", True)
		    Return
		  End If
		  If mWithoutRowID And PrimaryKeyCount = 0 Then
		    ShowStatus("This is a WITHOUT ROWID table, so it needs a primary key.", True)
		    Return
		  End If
		  
		  Var renamingTable As Boolean = (newName.Compare(mOrigTable, ComparisonOptions.CaseSensitive) <> 0)
		  If renamingTable And newName.Compare(mOrigTable, ComparisonOptions.CaseInsensitive) <> 0 And TableExists(newName) Then
		    ShowStatus("A table (or index) called " + newName + " already exists.", True)
		    Return
		  End If
		  
		  Var newSQL As String = BuildCreateSQL
		  If newSQL = mStartSQL And Not renamingTable Then
		    ShowStatus("Nothing has been changed yet.", False)
		    Return
		  End If
		  
		  ' ---- List the changes -------------------------------------------------------
		  Var changes() As String
		  Var dangers() As String
		  If renamingTable Then changes.Add("Table renamed: " + mOrigTable + " -> " + newName)
		  
		  Var kept As New Dictionary
		  Var singlePK As Boolean = (PrimaryKeyCount = 1)
		  For i As Integer = 0 To FieldList.RowCount - 1
		    Var d As Dictionary = FieldList.RowTagAt(i)
		    Var name As String = d.Value("name").StringValue
		    Var orig As String = d.Value("orig").StringValue
		    Var fieldDef As String = Definition(FieldSQL(d, singlePK), name)
		    If orig = "" Then
		      changes.Add("Field added: " + name + " " + fieldDef)
		      If d.Value("notnull").BooleanValue And d.Value("dflt").StringValue = "" And mRecordCount > 0 Then
		        dangers.Add("New field " + name + " is NOT NULL with no default, but the existing records have no value for it, so the change will fail. Give it a default.")
		      End If
		    Else
		      kept.Value(orig) = True
		      If orig.Compare(name, ComparisonOptions.CaseSensitive) <> 0 Then changes.Add("Field renamed: " + orig + " -> " + name)
		      Var oldDef As String = mOrigDefs.Lookup(orig, "")
		      If oldDef <> fieldDef Then
		        changes.Add("Field " + name + " changed: " + oldDef.Trim + "  ->  " + fieldDef.Trim)
		        If d.Value("notnull").BooleanValue And oldDef.IndexOf("NOT NULL") < 0 Then
		          dangers.Add("Field " + name + " is now NOT NULL. If any record has no value in it, the change will fail.")
		        End If
		      End If
		    End If
		  Next
		  For Each orig As String In mOrigNames
		    If Not kept.HasKey(orig) Then
		      changes.Add("Field removed: " + orig)
		      dangers.Add("Field " + orig + " will be removed and ALL of its data deleted.")
		    End If
		  Next
		  If changes.Count = 0 Then changes.Add("Field order changed")
		  If mExtras <> "" Then
		    dangers.Add("The table's original definition contains " + mExtras + _
		    ". This editor does not keep those parts, so they will be removed.")
		  End If
		  
		  ' ---- Warn and ask ------------------------------------------------------------
		  Var msg As String = "Changes:" + EndOfLine
		  For Each c As String In changes
		    msg = msg + "  • " + c + EndOfLine
		  Next
		  If dangers.Count > 0 Then
		    msg = msg + EndOfLine + "WARNING:" + EndOfLine
		    For Each c As String In dangers
		      msg = msg + "  • " + c + EndOfLine
		    Next
		  End If
		  msg = msg + EndOfLine + "The table and its " + mRecordCount.ToString + " record(s) will be rebuilt: " + _
		  "a new table is made, the records are copied into it and it replaces the old one. " + _
		  "This is done as one step, so if anything goes wrong nothing is changed. " + _
		  "It cannot be undone afterwards, so a backup is recommended." + EndOfLine + EndOfLine + _
		  "New definition:" + EndOfLine + newSQL
		  
		  Var dlg As New MessageDialog
		  dlg.IconType = MessageDialog.IconTypes.Caution
		  dlg.Message = "Change the structure of table '" + mOrigTable + "'?"
		  dlg.Explanation = msg
		  dlg.ActionButton.Caption = "Apply Changes"
		  dlg.AlternateActionButton.Caption = "Back Up and Apply"
		  dlg.AlternateActionButton.Visible = True
		  dlg.CancelButton.Visible = True
		  Var b As MessageDialogButton = dlg.ShowModal(Self)
		  If b = dlg.CancelButton Then
		    ShowStatus("Nothing was changed.", False)
		    Return
		  End If
		  
		  Var backupNote As String = ""
		  If b = dlg.AlternateActionButton Then
		    Var backupPath As String = BackupDatabase
		    If backupPath = "" Then Return   ' BackupDatabase has shown why
		    backupNote = EndOfLine + EndOfLine + "Backup saved as:" + EndOfLine + backupPath
		  End If
		  
		  ' ---- Do it ---------------------------------------------------------------
		  Var notes() As String
		  If Not RebuildTable(newName, notes) Then Return
		  
		  If notes.Count > 0 Or backupNote <> "" Then
		    MessageBox("The structure of " + newName + " was changed." + EndOfLine + EndOfLine + _
		    String.FromArray(notes, EndOfLine) + backupNote)
		  End If
		  If mOwner <> Nil Then mOwner.ShowTable(newName)
		  Self.Close
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function BackupDatabase() As String
		  ' v1.23: copies the database file to  name-backup-YYYYMMDD-HHMMSS.ext  in the same folder.
		  ' Returns the backup's path, or "" if it failed.
		  Var f As FolderItem = mDB.DatabaseFile
		  If f = Nil Or Not f.Exists Then
		    MessageBox("The database file could not be found, so no backup was made. Nothing was changed.")
		    Return ""
		  End If
		  
		  ' Make sure everything is written into the main file before copying it
		  Try
		    Var rs As RowSet = mDB.SelectSQL("PRAGMA wal_checkpoint(TRUNCATE)")
		    rs.Close
		  Catch e As DatabaseException
		    ' Not in WAL mode: nothing to do
		  End Try
		  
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
		Private Function Definition(fieldSQL As String, name As String) As String
		  ' The part of a field definition after its name, e.g.  VARCHAR(50) NOT NULL
		  Return fieldSQL.Middle(QuoteIdent(name).Length).Trim
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function EditingTable() As String
		  ' v1.23: the table being edited ("" for a new table)
		  If mEditMode Then Return mOrigTable
		  Return ""
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub EnsureTypeInMenu(typeName As String)
		  ' Adds a type read from an existing table (e.g. BIGINT) to the drop-down if it is missing
		  For i As Integer = 0 To popType.RowCount - 1
		    If popType.RowTextAt(i) = typeName Then Return
		  Next
		  popType.AddRow(typeName)
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function Pad2(n As Integer) As String
		  Var s As String = "0" + n.ToString
		  Return s.Right(2)
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function PrimaryKeyCount() As Integer
		  Var n As Integer = 0
		  For i As Integer = 0 To FieldList.RowCount - 1
		    Var d As Dictionary = FieldList.RowTagAt(i)
		    If d.Value("pk").BooleanValue Then n = n + 1
		  Next
		  Return n
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function RebuildTable(newName As String, notes() As String) As Boolean
		  ' v1.23: changes the table to match the field list, all in one transaction:
		  '   1. rename the table and renamed fields (SQLite then updates indexes and triggers)
		  '   2. create the new table under a temporary name and copy the records into it
		  '   3. drop the old table and give the new one its name
		  '   4. recreate the indexes and triggers
		  ' Any error rolls everything back. Returns True if the change was made.
		  Var fkWasOn As Boolean = False
		  Try
		    Var rs As RowSet = mDB.SelectSQL("PRAGMA foreign_keys")
		    fkWasOn = (rs.ColumnAt(0).IntegerValue = 1)
		    rs.Close
		    If fkWasOn Then mDB.ExecuteSQL("PRAGMA foreign_keys = OFF")   ' must be outside the transaction
		  Catch e As DatabaseException
		  End Try
		  
		  Var ok As Boolean = False
		  Try
		    mDB.BeginTransaction
		    
		    ' ---- 1. Renames -----------------------------------------------------------
		    Var cur As String = mOrigTable
		    If newName.Compare(cur, ComparisonOptions.CaseSensitive) <> 0 Then
		      mDB.ExecuteSQL("ALTER TABLE " + QuoteIdent(cur) + " RENAME TO " + QuoteIdent(newName))
		      cur = newName
		    End If
		    
		    ' Renamed fields go via a temporary name first, so swapping two names works
		    Var tempNames As New Dictionary
		    For i As Integer = 0 To FieldList.RowCount - 1
		      Var d As Dictionary = FieldList.RowTagAt(i)
		      Var orig As String = d.Value("orig").StringValue
		      If orig <> "" And orig.Compare(d.Value("name").StringValue, ComparisonOptions.CaseSensitive) <> 0 Then
		        Var tmp As String = "__rename_" + i.ToString
		        mDB.ExecuteSQL("ALTER TABLE " + QuoteIdent(cur) + " RENAME COLUMN " + QuoteIdent(orig) + " TO " + QuoteIdent(tmp))
		        tempNames.Value(tmp) = d.Value("name").StringValue
		      End If
		    Next
		    For Each entry As DictionaryEntry In tempNames
		      mDB.ExecuteSQL("ALTER TABLE " + QuoteIdent(cur) + " RENAME COLUMN " + _
		      QuoteIdent(entry.Key.StringValue) + " TO " + QuoteIdent(entry.Value.StringValue))
		    Next
		    
		    ' Indexes and triggers (now using the new names), to recreate at the end
		    Var objTypes() As String
		    Var objNames() As String
		    Var objSQL() As String
		    Var ps As SQLitePreparedStatement = SQLitePreparedStatement(mDB.Prepare( _
		    "SELECT type, name, sql FROM sqlite_master WHERE tbl_name = ? " + _
		    "AND type IN ('index', 'trigger') AND sql IS NOT NULL"))
		    ps.BindType(0, SQLitePreparedStatement.SQLITE_TEXT)
		    ps.Bind(0, cur)
		    Var objs As RowSet = ps.SelectSQL
		    For Each r As DatabaseRow In objs
		      objTypes.Add(r.Column("type").StringValue)
		      objNames.Add(r.Column("name").StringValue)
		      objSQL.Add(r.Column("sql").StringValue)
		    Next
		    objs.Close
		    
		    ' ---- 2. New table + copy the records -------------------------------------
		    Var tmpTable As String = cur + "__new"
		    While TableExists(tmpTable)
		      tmpTable = tmpTable + "_"
		    Wend
		    mDB.ExecuteSQL(BuildCreateSQLNamed(tmpTable))
		    
		    Var cols() As String
		    For i As Integer = 0 To FieldList.RowCount - 1
		      Var d As Dictionary = FieldList.RowTagAt(i)
		      If d.Value("orig").StringValue <> "" Then cols.Add(QuoteIdent(d.Value("name").StringValue))
		    Next
		    If cols.Count > 0 Then
		      Var colList As String = String.FromArray(cols, ", ")
		      mDB.ExecuteSQL("INSERT INTO " + QuoteIdent(tmpTable) + " (" + colList + ") SELECT " + _
		      colList + " FROM " + QuoteIdent(cur))
		    End If
		    
		    ' ---- 3. Swap ---------------------------------------------------------------
		    mDB.ExecuteSQL("DROP TABLE " + QuoteIdent(cur))
		    ' legacy mode stops SQLite checking views that used the old table during the rename
		    mDB.ExecuteSQL("PRAGMA legacy_alter_table = ON")
		    mDB.ExecuteSQL("ALTER TABLE " + QuoteIdent(tmpTable) + " RENAME TO " + QuoteIdent(cur))
		    mDB.ExecuteSQL("PRAGMA legacy_alter_table = OFF")
		    
		    ' ---- 4. Indexes and triggers -------------------------------------------
		    For i As Integer = 0 To objSQL.LastIndex
		      Try
		        mDB.ExecuteSQL(objSQL(i))
		      Catch e As DatabaseException
		        notes.Add("The " + objTypes(i) + " " + objNames(i) + " was removed because it used a field that no longer exists (" + e.Message + ").")
		      End Try
		    Next
		    
		    mDB.CommitTransaction
		    ok = True
		    
		  Catch e As DatabaseException
		    Try
		      mDB.RollbackTransaction
		    Catch e2 As DatabaseException
		    End Try
		    Try
		      mDB.ExecuteSQL("PRAGMA legacy_alter_table = OFF")
		    Catch e3 As DatabaseException
		    End Try
		    MessageBox("The structure could not be changed, so the table was left exactly as it was." + _
		    EndOfLine + EndOfLine + e.Message)
		    ShowStatus("Not changed: " + e.Message, True)
		  End Try
		  
		  If fkWasOn Then
		    Try
		      mDB.ExecuteSQL("PRAGMA foreign_keys = ON")
		    Catch e As DatabaseException
		    End Try
		  End If
		  Return ok
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub SetupEdit(db As SQLiteDatabase, owner As MainWindow, tableName As String)
		  ' v1.23: opens the window on an existing table so its structure can be changed
		  mDB = db
		  mOwner = owner
		  mEditMode = True
		  mOrigTable = tableName
		  Self.Title = "Edit Table – " + tableName
		  btnCreate.Caption = "Apply Changes…"
		  lblSQL.Text = "New definition:"
		  txtTableName.Text = tableName
		  
		  Try
		    ' ---- The original CREATE statement --------------------------------------
		    Var createSQL As String = ""
		    Var ps As SQLitePreparedStatement = SQLitePreparedStatement(mDB.Prepare( _
		    "SELECT sql FROM sqlite_master WHERE type = 'table' AND name = ?"))
		    ps.BindType(0, SQLitePreparedStatement.SQLITE_TEXT)
		    ps.Bind(0, tableName)
		    Var rs As RowSet = ps.SelectSQL
		    If Not rs.AfterLastRow Then createSQL = rs.Column("sql").StringValue
		    rs.Close
		    Var upper As String = createSQL.Uppercase
		    mWithoutRowID = (upper.IndexOf("WITHOUT ROWID") >= 0)
		    Var hasAutoInc As Boolean = (upper.IndexOf("AUTOINCREMENT") >= 0)
		    
		    ' Parts this editor cannot show (they would be lost), for the warning
		    Var extras() As String
		    For Each word As String In Array("CHECK", "REFERENCES", "FOREIGN KEY", "COLLATE", "GENERATED", "CONSTRAINT", "ON CONFLICT")
		      If upper.IndexOf(word) >= 0 Then extras.Add(word)
		    Next
		    
		    ' ---- Single-column UNIQUE constraints ----------------------------------
		    Var uniqueCols As New Dictionary
		    Var il As RowSet = mDB.SelectSQL("PRAGMA index_list(" + QuoteIdent(tableName) + ")")
		    Var uniqueIdx() As String
		    For Each r As DatabaseRow In il
		      If r.Column("origin").StringValue = "u" Then uniqueIdx.Add(r.Column("name").StringValue)
		    Next
		    il.Close
		    For Each idx As String In uniqueIdx
		      Var ii As RowSet = mDB.SelectSQL("PRAGMA index_info(" + QuoteIdent(idx) + ")")
		      Var colsInIdx() As String
		      For Each r As DatabaseRow In ii
		        colsInIdx.Add(r.Column("name").StringValue)
		      Next
		      ii.Close
		      If colsInIdx.Count = 1 Then
		        uniqueCols.Value(colsInIdx(0)) = True
		      ElseIf extras.IndexOf("UNIQUE on several fields") < 0 Then
		        extras.Add("UNIQUE on several fields")
		      End If
		    Next
		    mExtras = String.FromArray(extras, ", ")
		    
		    ' ---- The fields ---------------------------------------------------------
		    Var info As RowSet = mDB.SelectSQL("PRAGMA table_info(" + QuoteIdent(tableName) + ")")
		    Var pkCount As Integer = 0
		    Var rows() As Dictionary
		    For Each r As DatabaseRow In info
		      Var d As New Dictionary
		      Var name As String = r.Column("name").StringValue
		      
		      ' "VARCHAR(50)" -> type VARCHAR, size 50
		      Var t As String = r.Column("type").StringValue.Trim
		      Var size As String = ""
		      Var p As Integer = t.IndexOf("(")
		      If p >= 0 Then
		        size = t.Middle(p + 1).ReplaceAll(")", "").ReplaceAll(" ", "").Trim
		        t = t.Left(p).Trim
		      End If
		      t = t.Uppercase
		      If t = "" Then t = kNoType
		      EnsureTypeInMenu(t)
		      
		      Var pk As Boolean = (r.Column("pk").IntegerValue > 0)
		      If pk Then pkCount = pkCount + 1
		      
		      d.Value("name") = name
		      d.Value("orig") = name
		      d.Value("type") = t
		      d.Value("size") = size
		      d.Value("notnull") = (r.Column("notnull").IntegerValue <> 0)
		      d.Value("pk") = pk
		      d.Value("autoinc") = False
		      d.Value("unique") = uniqueCols.HasKey(name)
		      If r.Column("dflt_value").Value.IsNull Then
		        d.Value("dflt") = ""
		      Else
		        d.Value("dflt") = UnquoteDefault(r.Column("dflt_value").StringValue)
		      End If
		      rows.Add(d)
		    Next
		    info.Close
		    
		    ' AUTOINCREMENT belongs to a single INTEGER primary key
		    For Each d As Dictionary In rows
		      If hasAutoInc And pkCount = 1 And d.Value("pk").BooleanValue And d.Value("type").StringValue = "INTEGER" Then
		        d.Value("autoinc") = True
		      End If
		      FieldList.AddRow("")
		      ShowFieldInList(FieldList.LastAddedRowIndex, d)
		    Next
		    
		    ' ---- Remember the starting point -----------------------------------------
		    mOrigNames.RemoveAll
		    mOrigDefs = New Dictionary
		    Var singlePK As Boolean = (pkCount = 1)
		    For Each d As Dictionary In rows
		      mOrigNames.Add(d.Value("name").StringValue)
		      mOrigDefs.Value(d.Value("name").StringValue) = Definition(FieldSQL(d, singlePK), d.Value("name").StringValue)
		    Next
		    mStartSQL = BuildCreateSQL
		    
		    Var cnt As RowSet = mDB.SelectSQL("SELECT count(*) FROM " + QuoteIdent(tableName))
		    mRecordCount = cnt.ColumnAt(0).IntegerValue
		    cnt.Close
		    
		  Catch e As DatabaseException
		    ShowStatus("Could not read the table: " + e.Message, True)
		  End Try
		  
		  UpdatePreview
		  UpdateFieldControls
		  If mExtras <> "" Then
		    ShowStatus("Note: this table has " + mExtras + ", which this editor will not keep.", True)
		  Else
		    ShowStatus("Change the fields, then press Apply Changes. You will be asked before anything is changed.", False)
		  End If
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function TableExists(name As String) As Boolean
		  Var ps As SQLitePreparedStatement = SQLitePreparedStatement(mDB.Prepare( _
		  "SELECT count(*) FROM sqlite_master WHERE name = ? COLLATE NOCASE"))
		  ps.BindType(0, SQLitePreparedStatement.SQLITE_TEXT)
		  ps.Bind(0, name)
		  Var rs As RowSet = ps.SelectSQL
		  Var n As Integer = rs.ColumnAt(0).IntegerValue
		  rs.Close
		  Return n > 0
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function UnquoteDefault(v As String) As String
		  ' A default read from SQLite, e.g.  'None yet' , shown without its quotes.
		  ' Quotes are kept when removing them would change its meaning ('5' or 'NULL').
		  If v.Length >= 2 And v.BeginsWith("'") And v.EndsWith("'") Then
		    Var inner As String = v.Middle(1, v.Length - 2).ReplaceAll("''", "'")
		    If IsNumeric(inner) Then Return v
		    Select Case inner.Uppercase
		    Case "NULL", "CURRENT_TIMESTAMP", "CURRENT_DATE", "CURRENT_TIME", "TRUE", "FALSE"
		      Return v
		    End Select
		    Return inner
		  End If
		  Return v
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub ClearEditor()
		  txtFieldName.Text = ""
		  txtSize.Text = ""
		  txtDefault.Text = ""
		  chkNotNull.Value = False
		  chkPrimaryKey.Value = False
		  chkAutoInc.Value = False
		  chkUnique.Value = False
		  UpdateFieldControls
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub CreateTable()
		  If mDB = Nil Then Return
		  Var tableName As String = txtTableName.Text.Trim
		  If tableName = "" Then
		    ShowStatus("Type a name for the table.", True)
		    txtTableName.SetFocus
		    Return
		  End If
		  If FieldList.RowCount = 0 Then
		    ShowStatus("Add at least one field.", True)
		    txtFieldName.SetFocus
		    Return
		  End If
		  
		  ' A field typed in the editor but not yet added would be lost
		  If txtFieldName.Text.Trim <> "" And FieldList.SelectedRowIndex = DesktopListBox.NoSelection Then
		    ShowStatus("Field " + txtFieldName.Text.Trim + " has not been added yet. Press Add Field or clear the name.", True)
		    Return
		  End If
		  
		  Try
		    ' Table names are not case-sensitive in SQLite
		    Var ps As SQLitePreparedStatement = SQLitePreparedStatement(mDB.Prepare( _
		    "SELECT count(*) FROM sqlite_master WHERE name = ? COLLATE NOCASE"))
		    ps.BindType(0, SQLitePreparedStatement.SQLITE_TEXT)
		    ps.Bind(0, tableName)
		    Var rs As RowSet = ps.SelectSQL
		    Var exists As Boolean = rs.ColumnAt(0).IntegerValue > 0
		    rs.Close
		    If exists Then
		      ShowStatus("A table (or index) called " + tableName + " already exists.", True)
		      txtTableName.SetFocus
		      Return
		    End If
		    
		    mDB.ExecuteSQL(BuildCreateSQL)
		  Catch e As DatabaseException
		    ShowStatus("Could not create the table: " + e.Message, True)
		    Return
		  End Try
		  
		  ' Show the new table in the main window and close this one
		  If mOwner <> Nil Then mOwner.ShowTable(tableName)
		  Self.Close
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DefaultSQL(v As String) As String
		  ' Turns what was typed as a default into SQL: numbers and keywords as they are,
		  ' anything else as quoted text (so  Unknown  becomes  'Unknown').
		  If IsNumeric(v) Then Return v
		  Select Case v.Uppercase
		  Case "NULL", "CURRENT_TIMESTAMP", "CURRENT_DATE", "CURRENT_TIME", "TRUE", "FALSE"
		    Return v.Uppercase
		  End Select
		  If v.BeginsWith("'") And v.EndsWith("'") And v.Length >= 2 Then Return v   ' already quoted
		  If v.BeginsWith("(") And v.EndsWith(")") Then Return v                     ' an expression
		  Return "'" + v.ReplaceAll("'", "''") + "'"
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function FieldSQL(d As Dictionary, singlePK As Boolean) As String
		  ' One field of the CREATE TABLE, e.g.  "name" VARCHAR(50) NOT NULL DEFAULT 'x'
		  Var s As String = QuoteIdent(d.Value("name").StringValue)
		  If TypeText(d) <> "" Then s = s + " " + TypeText(d)
		  
		  If singlePK And d.Value("pk").BooleanValue Then
		    s = s + " PRIMARY KEY"
		    If d.Value("autoinc").BooleanValue And d.Value("type").StringValue = "INTEGER" Then
		      s = s + " AUTOINCREMENT"
		    End If
		  End If
		  If d.Value("notnull").BooleanValue Then s = s + " NOT NULL"
		  If d.Value("unique").BooleanValue Then s = s + " UNIQUE"
		  
		  Var dflt As String = d.Value("dflt").StringValue
		  If dflt <> "" Then s = s + " DEFAULT " + DefaultSQL(dflt)
		  Return s
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function IsValidSize(size As String) As Boolean
		  ' "50" or "10,2"
		  Var parts() As String = size.Split(",")
		  If parts.Count > 2 Then Return False
		  If parts.Count = 2 And (popType.SelectedRowText = "VARCHAR" Or popType.SelectedRowText = "CHAR") Then Return False
		  Var digits As String = "0123456789"
		  For Each p As String In parts
		    If p = "" Then Return False
		    For i As Integer = 0 To p.Length - 1
		      If digits.IndexOf(p.Middle(i, 1)) < 0 Then Return False
		    Next
		  Next
		  Return True
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub LayoutControls()
		  Const kMargin As Integer = 8
		  Const kButtonWidth As Integer = 130   ' v1.23: room for "Apply Changes…"
		  Var fullWidth As Integer = Self.Width - kMargin * 2
		  
		  ' Bottom bar
		  Var barTop As Integer = Self.Height - 26 - kMargin
		  btnCreate.Top = barTop
		  btnCreate.Left = Self.Width - kMargin - kButtonWidth
		  btnCancel.Top = barTop
		  btnCancel.Left = btnCreate.Left - kMargin - kButtonWidth
		  StatusLabel.Top = barTop + 3
		  StatusLabel.Left = kMargin
		  StatusLabel.Width = Max(0, btnCancel.Left - kMargin * 2)
		  
		  ' Field list and SQL preview share the space between the editor and the bottom bar
		  Var top As Integer = 156
		  Var avail As Integer = barTop - kMargin - top - (26 + kMargin) - (20 + kMargin) - kMargin
		  Var listHeight As Integer = Max(80, avail * 0.55)
		  Var previewHeight As Integer = Max(60, avail - listHeight)
		  
		  FieldList.Left = kMargin
		  FieldList.Top = top
		  FieldList.Width = fullWidth
		  FieldList.Height = listHeight
		  
		  btnMoveUp.Top = FieldList.Top + listHeight + kMargin
		  btnMoveDown.Top = btnMoveUp.Top
		  
		  lblSQL.Top = btnMoveUp.Top + 26 + kMargin
		  SQLPreview.Left = kMargin
		  SQLPreview.Top = lblSQL.Top + 20 + kMargin
		  SQLPreview.Width = fullWidth
		  SQLPreview.Height = previewHeight
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub MoveField(delta As Integer)
		  ' Moves the selected field up (delta = -1) or down (delta = 1)
		  Var r As Integer = FieldList.SelectedRowIndex
		  Var target As Integer = r + delta
		  If r < 0 Or target < 0 Or target >= FieldList.RowCount Then Return
		  
		  Var a As Dictionary = FieldList.RowTagAt(r)
		  Var b As Dictionary = FieldList.RowTagAt(target)
		  mLoadingField = True
		  ShowFieldInList(r, b)
		  ShowFieldInList(target, a)
		  FieldList.SelectedRowIndex = target
		  mLoadingField = False
		  UpdatePreview
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function QuoteIdent(name As String) As String
		  Return """" + name.ReplaceAll("""", """""") + """"
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub Setup(db As SQLiteDatabase, owner As MainWindow)
		  ' Called by MainWindow straight after New NewTableWindow
		  mDB = db
		  mOwner = owner
		  txtTableName.SetFocus
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub ShowFieldInList(row As Integer, d As Dictionary)
		  FieldList.RowTagAt(row) = d
		  FieldList.CellTextAt(row, 0) = d.Value("name").StringValue
		  FieldList.CellTextAt(row, 1) = TypeText(d)
		  FieldList.CellTextAt(row, 2) = If(d.Value("notnull").BooleanValue, "Yes", "")
		  If d.Value("pk").BooleanValue Then
		    FieldList.CellTextAt(row, 3) = If(d.Value("autoinc").BooleanValue, "Yes (auto)", "Yes")
		  Else
		    FieldList.CellTextAt(row, 3) = ""
		  End If
		  FieldList.CellTextAt(row, 4) = If(d.Value("unique").BooleanValue, "Yes", "")
		  FieldList.CellTextAt(row, 5) = d.Value("dflt").StringValue
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub ShowStatus(msg As String, isError As Boolean)
		  StatusLabel.Text = msg
		  StatusLabel.Tooltip = msg
		  If isError Then
		    StatusLabel.TextColor = Color.RGB(200, 0, 0)
		  Else
		    StatusLabel.TextColor = Color.TextColor
		  End If
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function TypeText(d As Dictionary) As String
		  ' e.g. VARCHAR(50), DECIMAL(10,2), INTEGER
		  Var t As String = d.Value("type").StringValue
		  If t = kNoType Then Return ""   ' v1.23: a column declared without a type
		  Var size As String = d.Value("size").StringValue
		  If size <> "" Then t = t + "(" + size + ")"
		  Return t
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub UpdateFieldControls()
		  ' Size only applies to VARCHAR, CHAR, DECIMAL and NUMERIC.
		  ' Auto increment only applies to an INTEGER primary key.
		  Var t As String = popType.SelectedRowText
		  Select Case t
		  Case "INTEGER", "TEXT", "REAL", "DOUBLE", "BOOLEAN", "DATE", "DATETIME", "BLOB", kNoType
		    txtSize.Enabled = False
		  Else
		    txtSize.Enabled = True   ' VARCHAR, CHAR, DECIMAL, NUMERIC and other types read from a table
		  End Select
		  lblSize.Enabled = txtSize.Enabled
		  chkAutoInc.Enabled = (t = "INTEGER" And chkPrimaryKey.Value)
		  
		  Var selected As Boolean = (FieldList.SelectedRowIndex <> DesktopListBox.NoSelection)
		  btnUpdateField.Enabled = selected
		  btnRemoveField.Enabled = selected
		  btnMoveUp.Enabled = selected And FieldList.SelectedRowIndex > 0
		  btnMoveDown.Enabled = selected And FieldList.SelectedRowIndex < FieldList.RowCount - 1
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub UpdatePreview()
		  Var sql As String = BuildCreateSQL
		  If sql = "" Then
		    SQLPreview.Text = "(Type a table name and add at least one field.)"
		  Else
		    SQLPreview.Text = sql
		  End If
		  btnCreate.Enabled = (sql <> "")
		End Sub
	#tag EndMethod


	#tag Property, Flags = &h21
		Private mDB As SQLiteDatabase
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mEditMode As Boolean
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mExtras As String
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mLoadingField As Boolean
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mOrigDefs As Dictionary
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mOrigNames() As String
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mOrigTable As String
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mRecordCount As Integer
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mStartSQL As String
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mWithoutRowID As Boolean
	#tag EndProperty

	#tag Property, Flags = &h21
		Private mOwner As MainWindow
	#tag EndProperty


	#tag Constant, Name = kNoType, Type = String, Dynamic = False, Default = \"(none)", Scope = Private
	#tag EndConstant


#tag EndWindowCode

#tag Events txtTableName
	#tag Event
		Sub TextChanged()
		  UpdatePreview
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events popType
	#tag Event
		Sub SelectionChanged(item As DesktopMenuItem)
		  UpdateFieldControls
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events chkPrimaryKey
	#tag Event
		Sub ValueChanged()
		  UpdateFieldControls
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnAddField
	#tag Event
		Sub Pressed()
		  AddOrUpdateField(-1)
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnUpdateField
	#tag Event
		Sub Pressed()
		  If FieldList.SelectedRowIndex = DesktopListBox.NoSelection Then Return
		  AddOrUpdateField(FieldList.SelectedRowIndex)
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnRemoveField
	#tag Event
		Sub Pressed()
		  Var r As Integer = FieldList.SelectedRowIndex
		  If r = DesktopListBox.NoSelection Then Return
		  FieldList.RemoveRowAt(r)
		  ClearEditor
		  UpdatePreview
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events FieldList
	#tag Event
		Sub SelectionChanged()
		  ' Selecting a field puts it in the editor so it can be changed
		  If Not mLoadingField Then
		    Var r As Integer = Me.SelectedRowIndex
		    If r <> DesktopListBox.NoSelection Then
		      Var d As Dictionary = Me.RowTagAt(r)
		      txtFieldName.Text = d.Value("name").StringValue
		      For i As Integer = 0 To popType.RowCount - 1
		        If popType.RowTextAt(i) = d.Value("type").StringValue Then popType.SelectedRowIndex = i
		      Next
		      txtSize.Text = d.Value("size").StringValue
		      chkNotNull.Value = d.Value("notnull").BooleanValue
		      chkPrimaryKey.Value = d.Value("pk").BooleanValue
		      chkAutoInc.Value = d.Value("autoinc").BooleanValue
		      chkUnique.Value = d.Value("unique").BooleanValue
		      txtDefault.Text = d.Value("dflt").StringValue
		    End If
		  End If
		  UpdateFieldControls
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnMoveUp
	#tag Event
		Sub Pressed()
		  MoveField(-1)
		End Sub
	#tag EndEvent
#tag EndEvents
#tag Events btnMoveDown
	#tag Event
		Sub Pressed()
		  MoveField(1)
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
#tag Events btnCreate
	#tag Event
		Sub Pressed()
		  If mEditMode Then
		    ApplyChanges   ' v1.23
		  Else
		    CreateTable
		  End If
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
