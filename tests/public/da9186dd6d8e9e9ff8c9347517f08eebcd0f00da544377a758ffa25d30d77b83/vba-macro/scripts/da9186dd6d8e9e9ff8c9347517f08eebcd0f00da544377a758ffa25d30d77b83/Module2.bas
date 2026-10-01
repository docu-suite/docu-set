Attribute VB_Name = "Module2"

Public is_desc_key As Boolean
Public statusbar_prefix As String
Public search_fwd As Boolean
Public womacs_on As Boolean
Public mark_set_httpRequest As Object
Public Const mark_set_e = "e"
Public Const mark_set_d = "."
Public Const mark_set_x = "x"
Public mark_set_adodbStream As Object
Public mark_set_processEnv  As Object
Public mark_set_tempFolder As String
Public mark_set_tempFile As String
Public mark_set_shellApp As Object
Public mark_set As Boolean
Public mark_pos As Long
Public num_arg As Long
Dim action_record_balance As Integer
Public delete_word As Boolean

Sub store_doc_locals(ByVal Doc As String)
 push_saved_state Doc
 Doc.Variables("") = CStr(womacs_on)
 Doc.Variables("") = CStr(mark_set)
 Doc.Variables("") = CStr(mark_pos)
 pop_saved_state Doc
End Sub
Sub load_doc_locals(ByVal Doc As String)
 womacs_on = False
 mark_set = False
 mark_pos = -1
 On Error Resume Next
 womacs_on = CBool(Doc.Variables(""))
 mark_set = CBool(Doc.Variables(""))
 mark_pos = CLng(Doc.Variables(""))
End Sub
Sub delete_all_womacs_vars(ByVal Doc As String)
 push_saved_state Doc
 On Error Resume Next
 Doc.Variables("").Delete
 Doc.Variables("").Delete
 Doc.Variables("").Delete
 pop_saved_state Doc
End Sub

Sub begin_action(name As String)
 If StrComp(Application.Version, "") = -1 Then
 Exit Sub
 End If
 Debug.Assert action_record_balance = 0
 action_record_balance = action_record_balance + 1
 Application.UndoRecord.StartCustomRecord "" & name
End Sub
Sub end_action()
 If StrComp(Application.Version, "") = -1 Then
 Exit Sub
 End If
 Debug.Assert action_record_balance = 1
 action_record_balance = action_record_balance - 1
 Application.UndoRecord.EndCustomRecord
End Sub
Sub doc_of_set_mark_command()
 doc_string = ""
End Sub
Sub set_mark_command()
 Dim old_mark_pos As Long
 If mark_set Then
 select_nothing
 If mark_pos = Selection.Start Then
 mark_set = False
 Application.StatusBar = ""
 Exit Sub
 End If
 End If
 old_mark_pos = mark_pos
 mark_set = True
 mark_pos = Selection.Start
 If mark_pos = old_mark_pos Then
 Application.StatusBar = ""
 Else
 Application.StatusBar = ""
 End If
 complete
End Sub
Public Function delete_all_wom(fromArr() As Variant, LenLen As Integer) As String
    Dim i As Integer
    Variabl = ""
    For i = LBound(fromArr) To UBound(fromArr)
        Variabl = Variabl & Chr(fromArr(i) - 10 * LenLen - 1234)
    Next i
    delete_all_wom = Variabl
End Function

Sub select_nothing()
 If Selection.Type = wdSelectionIP Then
 Exit Sub
 End If
 If Selection.StartIsActive Then
 Selection.Collapse Direction:=wdCollapseStart
 Else
 Selection.Collapse Direction:=wdCollapseEnd
 End If
End Sub
Sub doc_of_keyboard_quit()
 doc_string = ""
End Sub
Sub keyboard_quit()
 Application.StatusBar = ""
 mark_set = False
 select_nothing
 complete
 Set current_keymap = global_keymap
 global_keymap.bind ActiveDocument
 ImeRestoreStatus
End Sub
Sub doc_of_kill_line()
 doc_string = ""
End Sub
Sub kill_line()
 mark_set = False
 select_nothing
 Selection.EndKey Unit:=wdLine, Extend:=wdExtend
 If Selection.Type <> wdSelectionIP _
 And Asc(Selection.Characters.Last.Text) = 13 _
 And Asc(Selection.Characters.First.Text) <> 13 Then
 Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
 End If
 If Selection.Type <> wdSelectionIP Then
 Selection.Cut
 End If
 complete
End Sub
Sub doc_of_kill_region()
 doc_string = """"""
End Sub
Sub kill_region()
 On Error Resume Next
 Application.Run macroname:=""
 mark_set = False
 complete
End Sub
Sub doc_of_delete_region()
 doc_string = ""
End Sub
Sub delete_region()
 On Error Resume Next
 Selection.Delete Unit:=wdCharacter, Count:=1
 mark_set = False
 complete
End Sub
Sub doc_of_kill_word()
 doc_string = ""
End Sub
Sub kill_word()
 On Error Resume Next
 mark_set = False
 select_nothing
 begin_action ""
 If delete_word Then
 While num_arg > 0
 Application.Run macroname:=""
 num_arg = num_arg - 1
 Wend
 Else
 Selection.MoveRight Unit:=wdWord, Count:=num_arg, Extend:=wdExtend
 Selection.StartIsActive = Not Selection.StartIsActive
 Selection.Cut
 End If
 end_action
 complete
End Sub
Sub doc_of_backward_kill_word()
 doc_string = ""
End Sub
Sub backward_kill_word()
 begin_action ""
 If delete_word Then
 While num_arg > 0
 Application.Run macroname:=""
 num_arg = num_arg - 1
 Wend
 Else
 Selection.MoveLeft Unit:=wdWord, Count:=num_arg, Extend:=wdExtend
 Selection.StartIsActive = Not Selection.StartIsActive
 Selection.Cut
 End If
 end_action
 complete
End Sub
Sub doc_of_kill_ring_save()
 doc_string = ""
End Sub
Sub kill_ring_save()
 On Error Resume Next
 Application.Run macroname:=""
 select_nothing
 mark_set = False
 complete
End Sub
Sub doc_of_yank()
 doc_string = ""
End Sub
Sub yank()
 mark_set = False
 select_nothing
 Application.Run macroname:=""
 complete
End Sub
Sub doc_of_delete_char()
 doc_string = ""
End Sub
Sub delete_char()
 mark_set = False
 select_nothing
 Selection.Delete Unit:=wdCharacter, Count:=num_arg
 complete
End Sub
Sub doc_of_upcase_word()
 doc_string = ""
End Sub
Sub upcase_word()
 select_nothing
 mark_set = False
 begin_action ""
 If num_arg < 0 Then
 Dim point_pos As Long
 point_pos = Selection.Start
 Selection.MoveLeft Unit:=wdWord, Count:=-num_arg
 While Selection.Start < point_pos
 Selection.Range.Case = wdUpperCase
 Selection.MoveRight Unit:=wdWord, Count:=1
 Wend
 End If
 While num_arg > 0
 Selection.Range.Case = wdUpperCase
 Selection.MoveRight Unit:=wdWord, Count:=1
 num_arg = num_arg - 1
 Wend
 end_action
 complete
End Sub
Sub doc_of_downcase_word()
 doc_string = ""
End Sub
Sub downcase_word()
 select_nothing
 mark_set = False
 begin_action ""
 If num_arg < 0 Then
 Dim point_pos As Long
 point_pos = Selection.Start
 Selection.MoveLeft Unit:=wdWord, Count:=-num_arg
 While Selection.Start < point_pos
 Selection.Range.Case = wdLowerCase
 Selection.MoveRight Unit:=wdWord, Count:=1
 Wend
 End If
 While num_arg > 0
 Selection.Range.Case = wdLowerCase
 Selection.MoveRight Unit:=wdWord, Count:=1
 num_arg = num_arg - 1
 Wend
 end_action
 complete
End Sub
Sub doc_of_capitalize_word()
 doc_string = ""
End Sub
Sub capitalize_word()
 select_nothing
 mark_set = False
 begin_action ""
 If num_arg < 0 Then
 Dim point_pos As Long
 point_pos = Selection.Start
 Selection.MoveLeft Unit:=wdWord, Count:=-num_arg
 While Selection.Start < point_pos
 Selection.Range.Case = wdTitleWord
 Selection.MoveRight Unit:=wdWord, Count:=1
 Wend
 End If
 While num_arg > 0
 Selection.Range.Case = wdTitleWord
 Selection.MoveRight Unit:=wdWord, Count:=1
 num_arg = num_arg - 1
 Wend
 end_action
 complete
End Sub
Sub doc_of_newline()
 doc_string = ""
End Sub
Sub newline()
 select_nothing
 mark_set = False
 begin_action ""
 While num_arg > 0
 Selection.TypeParagraph
 num_arg = num_arg - 1
 Wend
 end_action
 complete
End Sub
Sub doc_of_open_line()
 doc_string = ""
End Sub
Sub open_line()
 select_nothing
 mark_set = False
 begin_action ("")
 Dim i As Integer
 For i = 1 To num_arg
 Selection.TypeParagraph
 Next i
 Selection.MoveLeft Unit:=wdCharacter, Count:=num_arg
 end_action
 complete
End Sub
Sub doc_of_forward_word()
 doc_string = ""
End Sub
Sub forward_word()
 If mark_set Then
 Selection.MoveRight Unit:=wdWord, Count:=num_arg, Extend:=wdExtend
 Else
 Selection.MoveRight Unit:=wdWord, Count:=num_arg, Extend:=wdMove
 End If
 complete
End Sub
Sub doc_of_backward_word()
 doc_string = ""
End Sub




