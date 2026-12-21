#tag Module
Protected Module CSVTools
	#tag Method, Flags = &h0
		Function CSVField(value As String, sep As String) As String
		  ' v1.28: one CSV field. It is put in double quotes (with " doubled) if it contains the
		  ' separator, a quote, a line break, or starts/ends with a space.
		  Var needsQuotes As Boolean = value.IndexOf(sep) >= 0 Or value.IndexOf("""") >= 0 _
		  Or value.IndexOf(Chr(10)) >= 0 Or value.IndexOf(Chr(13)) >= 0
		  If Not needsQuotes And value <> "" Then
		    needsQuotes = (value.Left(1) = " " Or value.Right(1) = " ")
		  End If
		  If Not needsQuotes Then Return value
		  Return """" + value.ReplaceAll("""", """""") + """"
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function DetectSeparator(text As String) As String
		  ' v1.28: guesses the separator from the first line: comma, semicolon, tab or |
		  Var firstLine As String = text.NthField(Chr(10), 1)
		  Var best As String = ","
		  Var bestCount As Integer = 0
		  For Each s As String In Array(",", ";", Chr(9), "|")
		    Var n As Integer = firstLine.CountFields(s) - 1
		    If n > bestCount Then
		      bestCount = n
		      best = s
		    End If
		  Next
		  Return best
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function JSONString(value As String) As String
		  ' v1.29: a JSON string literal: "text" with \ " and control characters escaped.
		  ' Other characters (é, €, emoji...) are kept as UTF-8, which JSON allows.
		  Var s As String = value.ReplaceAll("\", "\\").ReplaceAll("""", "\""")
		  
		  Static controls As RegEx
		  If controls = Nil Then
		    controls = New RegEx
		    controls.SearchPattern = "[\x00-\x1F]"
		  End If
		  If controls.Search(s) <> Nil Then
		    s = s.ReplaceAll(Chr(13) + Chr(10), "\r\n")
		    s = s.ReplaceAll(Chr(10), "\n").ReplaceAll(Chr(13), "\r").ReplaceAll(Chr(9), "\t")
		    s = s.ReplaceAll(Chr(8), "\b").ReplaceAll(Chr(12), "\f")
		    For c As Integer = 0 To 31
		      Var ch As String = Chr(c)
		      If s.IndexOf(ch) >= 0 Then
		        Var hexCode As String = "000" + Hex(c)
		        s = s.ReplaceAll(ch, "\u" + hexCode.Right(4))
		      End If
		    Next
		  End If
		  Return """" + s + """"
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function NewRow() As String()
		  ' A new, empty array for the next row
		  Var r() As String
		  Return r
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function ParseCSV(text As String, sep As String, maxRows As Integer = -1) As Variant()
		  ' v1.28: splits CSV text into rows. Each element is a String() of the row's fields.
		  ' Handles "quoted" fields with separators, line breaks and doubled quotes inside,
		  ' CRLF / LF / CR line endings and a UTF-8 byte order mark. Blank lines are skipped.
		  ' maxRows >= 0 stops after that many rows (used for the preview).
		  ' Works on the bytes, which is fast; the separator must be a single ASCII character.
		  Var rows() As Variant
		  If text = "" Then Return rows
		  
		  Var mb As MemoryBlock = text.ConvertEncoding(Encodings.UTF8)
		  Var n As Integer = mb.Size
		  Var sepByte As Integer = sep.Asc
		  Var i As Integer = 0
		  If n >= 3 Then
		    If mb.Byte(0) = &hEF And mb.Byte(1) = &hBB And mb.Byte(2) = &hBF Then i = 3
		  End If
		  
		  Var fields() As String = NewRow
		  While i < n
		    Var field As String
		    If mb.Byte(i) = 34 Then
		      ' "Quoted field"
		      i = i + 1
		      Var start As Integer = i
		      Var hasDoubled As Boolean = False
		      While i < n
		        If mb.Byte(i) = 34 Then
		          If i + 1 < n And mb.Byte(i + 1) = 34 Then
		            hasDoubled = True
		            i = i + 2
		            Continue
		          End If
		          Exit While
		        End If
		        i = i + 1
		      Wend
		      field = mb.StringValue(start, i - start).DefineEncoding(Encodings.UTF8)
		      If hasDoubled Then field = field.ReplaceAll("""""", """")
		      i = i + 1   ' the closing quote
		      ' Ignore anything between the closing quote and the next separator / line end
		      While i < n
		        Var b As Integer = mb.Byte(i)
		        If b = sepByte Or b = 10 Or b = 13 Then Exit While
		        i = i + 1
		      Wend
		    Else
		      Var start As Integer = i
		      While i < n
		        Var b As Integer = mb.Byte(i)
		        If b = sepByte Or b = 10 Or b = 13 Then Exit While
		        i = i + 1
		      Wend
		      field = mb.StringValue(start, i - start).DefineEncoding(Encodings.UTF8)
		    End If
		    fields.Add(field)
		    
		    If i >= n Then Exit While
		    
		    If mb.Byte(i) = sepByte Then
		      i = i + 1
		      If i >= n Then fields.Add("")   ' a separator at the very end: one more empty field
		    Else
		      ' End of the row
		      If mb.Byte(i) = 13 And i + 1 < n Then
		        If mb.Byte(i + 1) = 10 Then i = i + 1
		      End If
		      i = i + 1
		      If Not (fields.Count = 1 And fields(0) = "") Then
		        rows.Add(fields)
		        If maxRows >= 0 And rows.Count >= maxRows Then Return rows
		      End If
		      fields = NewRow
		    End If
		  Wend
		  
		  If fields.Count > 0 And Not (fields.Count = 1 And fields(0) = "") Then rows.Add(fields)
		  Return rows
		End Function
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
