#tag Class
Protected Class App
Inherits DesktopApplication
	#tag Event
		Sub Opening()
		  ' Quit when the last window closes (needed on macOS, harmless elsewhere)
		  AllowAutoQuit = True
		  
		  ' v1.32: the Help menu's About item uses the app's name
		  HelpAbout.Text = "About " + kAppName + "…"
		  
		  ' v1.31: splash screen with the "Made with Xojo" logo (required by Xojo's licence)
		  Var splash As New SplashWindow
		  splash.Show
		End Sub
	#tag EndEvent


	#tag MenuHandler
		Function HelpAbout() As Boolean Handles HelpAbout.Action
		  ' v1.31: Help ▸ About shows the About box (works from every window)
		  Var w As New AboutWindow
		  w.ShowModal
		  Return True
		End Function
	#tag EndMenuHandler


	#tag Constant, Name = kAppName, Type = String, Dynamic = False, Default = \"Simple Encrypted SQLite Editor", Scope = Public
	#tag EndConstant

	#tag Constant, Name = kCopyright, Type = String, Dynamic = False, Default = \"Copyright (c) 2026 EccySoftware", Scope = Public
	#tag EndConstant

	#tag Constant, Name = kEditClear, Type = String, Dynamic = False, Default = \"&Delete", Scope = Public
		#Tag Instance, Platform = Windows, Language = Default, Definition  = \"&Delete"
		#Tag Instance, Platform = Linux, Language = Default, Definition  = \"&Delete"
	#tag EndConstant

	#tag Constant, Name = kFileQuit, Type = String, Dynamic = False, Default = \"&Quit", Scope = Public
		#Tag Instance, Platform = Windows, Language = Default, Definition  = \"E&xit"
	#tag EndConstant

	#tag Constant, Name = kFileQuitShortcut, Type = String, Dynamic = False, Default = \"", Scope = Public
		#Tag Instance, Platform = Mac OS, Language = Default, Definition  = \"Cmd+Q"
		#Tag Instance, Platform = Linux, Language = Default, Definition  = \"Ctrl+Q"
	#tag EndConstant


	#tag Note, Name = Version History
		Version 1.34 (22 Dec 2026)
		- The splash screen now appears on its own first; the login window opens when it closes
		  (after 3 seconds, or when clicked). Before, both opened together and the login window
		  could cover the splash screen. LoginWindow starts hidden (Visible = False) and
		  SplashWindow.Closing shows it, once, and cancels the splash's timer.
		
		Version 1.33 (21 Dec 2026)
		- Main window columns now make room for their header as well as their data, so a column
		  with short values (e.g. "a") no longer shows its header as "…". The header alone can
		  widen a column to at most 150 pixels, so very long column names stay compact; the
		  data limits (200 for text and BLOB, 400 for others) are unchanged.
		  (ListSizer.FitColumns has a new optional headerMax parameter.)
		
		Version 1.32 (21 Dec 2026)
		- New name: Simple Encrypted SQLite Editor. It is set once, in App.kAppName, and used by the splash
		  screen, the About box, the Help menu's About item, the main window's title (which said
		  "Database Browser"), the SQL window's title and the header of SQL dumps.
		- The splash screen shrinks the name's font until it fits its 420-pixel width.
		- The About box shows "Copyright (c) 2026 EccySoftware" (App.kCopyright; Xojo will not load a constant containing ©).
		- Build settings: company EccySoftware, product name Simple Encrypted SQLite Editor, program file
		  SimpleEncryptedSQLiteEditor (was "database editor"), bundle ID com.eccysoftware.simpleencryptedsqliteeditor
		  (was com.mycompany.databaseeditor).
		
		Version 1.31 (18 Dec 2026)
		- "Made with Xojo" logo, as Xojo's licence requires for a developer tool (confirmed with
		  Xojo by the user): an About box (Help ▸ About Database Editor…) and a splash screen at
		  start-up, both with the official logo and a link to https://www.xojo.com. Clicking the
		  logo or the link opens the website. The splash screen closes after 3 seconds or when
		  clicked.
		- The logos are the official files from Xojo's mwx.zip, unchanged, embedded as base64 in
		  the new MWXLogo module (no image files to copy). In dark mode the white "Reverse" version
		  is used so the text stays readable.
		- New App constants kAppName ("Database Editor") and kCopyright (empty: when filled in it
		  is shown in the About box).
		- The Help menu is now visible (it holds the About item).
		
		Version 1.30 (13 Dec 2026)
		- Fixed: Ctrl-click and Shift-click opened the cell for editing instead of selecting rows
		  when the app runs natively on Wayland (e.g. Fedora). The check used only
		  Keyboard.AsyncShiftKey / AsyncControlKey, which always report False there. It now also
		  uses Keyboard.ShiftKey / ControlKey / CommandKey (new SelectionKeyDown method).
		- New right-click menu on the rows: Add This Row to Selection / Remove This Row from
		  Selection, Select All Rows, Clear Selection, Delete Selected Row(s)…. A right-click doesn't
		  edit the cell or change the selection, so rows can be selected without the keyboard.
		- The status bar hint now says "Ctrl/Shift-click or right-click to select rows".
		- Version numbering: 1.30 is MinorVersion 3, BugVersion 0.
		
		Version 1.29 (12 Dec 2026)
		- Database ▸ Export Table to JSON… writes every row of the selected table to a JSON file:
		  an array with one object per row ({"column": value, ...}, one row per line, UTF-8).
		  Integers and reals are JSON numbers, NULL is null, text is a string (quotes, \, line
		  breaks and control characters escaped; other characters kept as UTF-8) and BLOBs are
		  hex strings. CSVTools has a new JSONString function for the escaping.
		
		Version 1.28 (12 Dec 2026)
		- Database ▸ Export Table to CSV… writes every row of the selected table to a CSV file
		  (comma separated, column names in the first row, UTF-8, CRLF; NULL = empty field,
		  BLOBs as hex digits).
		- Database ▸ Import CSV… opens the new CSVImportWindow: preview of the first 50 rows,
		  separator (comma / semicolon / tab / |, guessed from the first line), "First row has
		  column names", and Import into a New table (column types INTEGER / REAL / TEXT worked
		  out from the values) or an existing table (columns matched by name, or by position).
		  Empty fields are stored as NULL; it is one transaction, so a failing row imports nothing.
		  The CSV parsing (quoted fields with separators, line breaks and "" inside) is in the new
		  CSVTools module.
		- Database ▸ Dump Database to SQL File… writes CREATE TABLE + INSERT statements for every
		  table (values exact, using SQLite's quote()), the AUTOINCREMENT counters, then views,
		  indexes and triggers, inside BEGIN/COMMIT.
		- Database ▸ Import SQL File… runs the commands in a .sql file (e.g. a dump) after asking,
		  with Back Up and Run. If the file has no BEGIN of its own it is run in a transaction, so
		  a failure changes nothing; if it has one, that transaction is rolled back on failure.
		- Open Database ▸ New… creates a new, empty database file and opens it (encrypted if a
		  password is typed), e.g. to load a dump into.
		
		Version 1.27 (12 Dec 2026)
		- Login tries both AES settings. If a password is typed, the setting of the checkbox
		  (now "Try AES-256 first (both are tried)") is tried first and, if that fails, the other
		  one. The error message now says both were tried. The messages after Encrypt / Change
		  Password only give the password and which encryption it uses.
		- Database ▸ Vacuum (Compact) Database… runs VACUUM after asking, then shows the file size
		  before and after. An encrypted database stays encrypted with the same password. The table
		  is reloaded afterwards, because VACUUM can renumber the hidden rowid that this window
		  uses for tables without an INTEGER PRIMARY KEY.
		- Database ▸ Check Integrity… runs PRAGMA integrity_check (first 100 problems) and
		  PRAGMA foreign_key_check, and shows "The database is OK" or the problems found (the first
		  15 of each kind), plus the file size and how much of it is unused space.
		
		Version 1.26 (12 Dec 2026)
		- New Database menu (in the main window) for the database's encryption:
		  Encrypt Database… (plain database only) asks for a password twice and AES-128 or
		  AES-256, then encrypts the file. Change Password… re-encrypts it with a new password
		  (and AES-128 / AES-256). Remove Encryption… decrypts the file so it needs no password.
		  Each one warns first, with Back Up and … (copies the file to name-backup-YYYYMMDD-HHMMSS
		  first) or Cancel, and says afterwards how to open the database next time.
		  Save Decrypted Copy… writes an unencrypted copy to a file you choose and leaves the open
		  database encrypted, so programs that only read plain or SQLCipher databases (DB Browser
		  for SQLite, SQLiteStudio…) can open the copy.
		- The window title shows "[encrypted, AES-128]" or "[encrypted, AES-256]".
		- New PasswordWindow (new password, confirm, AES-256 checkbox).
		- MainWindow now shows the menu bar (MainMenuBar).
		
		Version 1.25 (3 Dec 2026)
		- Fixed: after clicking OK in the "Save the change" dialog (having left the cell by
		  clicking another row), several rows became highlighted as the mouse moved. The
		  dialog appeared while the mouse button was still down and took the button release,
		  so the list kept drag-selecting. The dialog now appears after the button is released.
		
		Version 1.24 (3 Dec 2026)
		- Confirm before saving a cell. When you change a cell and leave it (Return, Tab or
		  clicking elsewhere), a dialog asks "Save the change to table.column (row n)?" and shows
		  the old and new value. OK saves it to the database. Cancel (or Escape) puts the
		  original value back and no cell is left open for editing; nothing is written.
		  Leaving a cell without changing it doesn't ask anything.
		
		Version 1.23 (28 Nov 2026)
		- Edit a table's structure: Structure… ▸ Edit Structure… opens the table editor filled in
		  with the table's fields. You can rename the table, and add, remove, rename, re-type or
		  reorder fields. Apply Changes… shows a warning first, listing every change (removed
		  fields lose their data) and the new definition, with Apply Changes, Back Up and Apply
		  (copies the database file to name-backup-YYYYMMDD-HHMMSS first) or Cancel.
		  The table is rebuilt in one transaction (new table, copy records, swap, recreate
		  indexes and triggers), so if anything fails nothing is changed.
		- Fixed: a stray "" showed over the Structure button in the IDE designer. It was the
		  status label's design-time text; the bottom-bar controls are now laid out in the designer
		  as they appear when running.
		
		Version 1.22 (28 Nov 2026)
		- New Table window (New Table… button). Type a table name, then add fields one at a time:
		  field name, Type from a drop-down (INTEGER, TEXT, VARCHAR, CHAR, REAL, DOUBLE, NUMERIC,
		  DECIMAL, BOOLEAN, DATE, DATETIME, BLOB), Size (for VARCHAR/CHAR/DECIMAL/NUMERIC),
		  Not null, Primary key, Auto increment (INTEGER primary key only), Unique and Default.
		  Select a field in the list to change, remove or move it. The CREATE TABLE SQL is shown
		  as you go; Create Table runs it and the new table is selected in the main window.
		- The Table List opens about 5% wider again (137 instead of 130 pixels).
		- MainWindow minimum width is now 830 so the five buttons fit.
		
		Version 1.21 (28 Nov 2026)
		- New SQL window (SQL… button). Type any SQL command in the box at the top and press Run
		  or Ctrl+Enter. If some text is selected, only that part is run. A SELECT or PRAGMA shows
		  its rows in the list underneath (up to 10,000 rows). Other commands (UPDATE, INSERT,
		  CREATE ...) show how many rows were changed, and the main window then reloads its tables.
		  Errors are shown in red.
		- New Table Structure window (Structure… button). It shows each column of a table:
		  position, name, declared type (e.g. VARCHAR(50), DOUBLE, BLOB), how SQLite stores it
		  (INTEGER / REAL / TEXT / BLOB / NUMERIC), Not null, Default and Primary key, plus the
		  CREATE statements for the table, its indexes and triggers. It follows the table that is
		  selected in the main window, or you can pick another table from its menu.
		- The Table List now opens about 15% wider (130 instead of 112 pixels).
		- DataList columns are now as wide as their data (the header is no longer measured).
		  Text and BLOB columns are at most 200 wide, other columns at most 400.
		  The width code is now in the ListSizer module and is shared by all three lists.
		- MainWindow minimum width is now 700 so the four buttons fit.
		
		Version 1.2 (25 Nov 2026)
		- Click a DataList column header to sort by that column; click again to reverse.
		
		Version 1.1 (25 Nov 2026)
		- Resizable DataList columns that open at a width that fits the data.
	#tag EndNote


	#tag ViewBehavior
		#tag ViewProperty
			Name="Name"
			Visible=false
			Group="ID"
			InitialValue=""
			Type="String"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="Index"
			Visible=false
			Group="ID"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="Super"
			Visible=false
			Group="ID"
			InitialValue=""
			Type="String"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="Left"
			Visible=false
			Group="Position"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="Top"
			Visible=false
			Group="Position"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="AllowAutoQuit"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="Boolean"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="AllowHiDPI"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="Boolean"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="BugVersion"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="Copyright"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="String"
			EditorType="MultiLineEditor"
		#tag EndViewProperty
		#tag ViewProperty
			Name="Description"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="String"
			EditorType="MultiLineEditor"
		#tag EndViewProperty
		#tag ViewProperty
			Name="LastWindowIndex"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="MajorVersion"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="MinorVersion"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="NonReleaseVersion"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="RegionCode"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="StageCode"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="Version"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="string"
			EditorType="MultiLineEditor"
		#tag EndViewProperty
		#tag ViewProperty
			Name="_CurrentEventTime"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="ProcessID"
			Visible=false
			Group="Behavior"
			InitialValue=""
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
	#tag EndViewBehavior
End Class
#tag EndClass
