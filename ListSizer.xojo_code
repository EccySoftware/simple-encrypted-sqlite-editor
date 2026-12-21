#tag Module
Protected Module ListSizer
	#tag Method, Flags = &h0
		Sub FitColumns(lb As DesktopListBox, maxWidths() As Integer, includeHeader As Boolean, headerMax As Integer = 0)
		  ' v1.21: sizes each column of a list to the width of its data.
		  ' maxWidths(c) is the widest column c may be (0 = no limit).
		  ' includeHeader = True also makes room for the header text.
		  ' v1.33: headerMax > 0 limits how wide the header alone can make a column.
		  Const kMinWidth As Integer = 30       ' never narrower than this, so a column stays visible
		  Const kCellPadding As Integer = 12    ' room either side of the text
		  Const kHeaderPadding As Integer = 24  ' room for the sort arrow
		  Const kRowsToCheck As Integer = 200   ' only measure the first rows (speed)
		  Const kMaxChars As Integer = 200      ' only measure the start of long values

		  If lb = Nil Or lb.ColumnCount = 0 Then Return

		  ' Measure text with the same font the list uses
		  Var p As New Picture(1, 1)
		  Var g As Graphics = p.Graphics
		  g.FontName = lb.FontName
		  g.FontSize = lb.FontSize
		  g.FontUnit = lb.FontUnit

		  Var lastRow As Integer = Min(lb.RowCount, kRowsToCheck) - 1
		  Var widths() As String

		  For c As Integer = 0 To lb.ColumnCount - 1
		    Var w As Double = 0

		    If includeHeader Then
		      g.Bold = True
		      w = g.TextWidth(lb.HeaderAt(c)) + kHeaderPadding
		      If headerMax > 0 Then w = Min(w, headerMax)
		    End If
		    g.Bold = lb.Bold

		    Var hasData As Boolean = False
		    For r As Integer = 0 To lastRow
		      Var s As String = lb.CellTextAt(r, c)
		      s = s.ReplaceLineEndings(Chr(10)).NthField(Chr(10), 1)   ' first line only
		      If s.Length > kMaxChars Then s = s.Left(kMaxChars)
		      If s <> "" Then hasData = True
		      w = Max(w, g.TextWidth(s) + kCellPadding)
		    Next
		    
		    ' v1.22: a column with no data (e.g. a new, empty table) is sized to its header
		    If Not hasData And Not includeHeader Then
		      g.Bold = True
		      w = g.TextWidth(lb.HeaderAt(c)) + kHeaderPadding
		      g.Bold = lb.Bold
		    End If

		    Var limit As Integer = 0
		    If c <= maxWidths.LastIndex Then limit = maxWidths(c)
		    If limit > 0 Then w = Min(w, limit)
		    w = Max(w, kMinWidth)

		    Var wi As Integer = Ceiling(w)
		    widths.Add(wi.ToString)
		  Next

		  lb.ColumnWidths = String.FromArray(widths, ",")
		End Sub
	#tag EndMethod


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
			Name="Index"
			Visible=true
			Group="ID"
			InitialValue="-2147483648"
			Type="Integer"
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
			Name="Left"
			Visible=true
			Group="Position"
			InitialValue="0"
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="Top"
			Visible=true
			Group="Position"
			InitialValue="0"
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
	#tag EndViewBehavior
End Module
#tag EndModule
