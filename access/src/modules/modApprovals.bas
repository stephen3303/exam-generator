Option Compare Database
Option Explicit

' Exam Generator (Access edition) - question approvals (build phase 6): the
' approval chain, who may act at each step, approving, rejecting, and the
' text the Approvals page shows.
'
' A submitted question waits at one step of the chain at a time
' (tblQuestions.CurrentStepRoleID): the SMEs of its topic, then the DH, the
' XO and the SM, in tblRoles.ChainOrder. The SME step is only for a question
' submitted by someone who isn't an SME on its topic, while the topic has an
' SME who can review it (modQuestions.FirstStepRoleID); others start at the
' DH. Each approver's queue is the questions in review whose step is a role
' they hold, and for the SME step, in a topic they are an SME on
' (StepHolderSql). Approve moves the question to the next
' step; the last step's approval makes it Approved and current, and, for a
' new version, retires the version it replaces, in one transaction, so the
' bank never has two current versions of a question or none. Reject sends
' it back to its author with a reason (required): Rejected, no step. Its
' author, or an SME on its topic, changes it and submits it again, and it
' starts again: at its topic's SMEs unless the submitter is one or none can
' review it, then the DH (modQuestions.FirstStepRoleID).
'
' Who may approve or reject is checked in the data file at the moment of the
' write (RequireApprover), not from the roles read at sign-in: an active
' person who holds the step's role now (at the SME step, an SME on the
' question's topic) and may still use the app, and who did not write or
' change this version of the question. One person may hold
' the DH, XO and SM roles and approve every step. Every approval, rejection
' and retirement writes an audit row (modQuestions.AddAudit); the reason
' for a rejection is its Comments.
'
' Owner: question approvals (build phase 6). Depends on: modAdmin,
' modErrors, modGlobals, modQuestions, modSignIn; the kit's modKitLocks,
' modPersonnel.

Public Const AU_APPROVED As String = "Approved"
Public Const AU_REJECTED As String = "Rejected"
Public Const AU_MOVED_ON As String = "Moved on"        ' no SME on its topic could review it, so on to the DH

Public Const MAX_REASON As Long = 2000          ' longest rejection reason
Private Const MOVED_ON_Q As String = "Someone else approved or sent back this question a moment ago. The list now shows where it stands."

' ---------------------------------------------------------------------------
' The chain
' ---------------------------------------------------------------------------

' The step after role stepRoleID in the chain (tblRoles.ChainOrder), or 0
' when stepRoleID is the last step.
Public Function NextStepRoleID(ByVal stepRoleID As Long) As Long
    Dim ord As Variant, nxt As Variant
    ord = DLookup("ChainOrder", "tblRoles", "RoleID=" & stepRoleID)
    If IsNull(ord) Then Exit Function
    nxt = DMin("ChainOrder", "tblRoles", "ChainOrder>" & ord)
    If IsNull(nxt) Then Exit Function
    NextStepRoleID = Nz(DLookup("RoleID", "tblRoles", "ChainOrder=" & nxt), 0)
End Function

' The step's place in the chain, 1 for the SME: the Approvals page's
' Stepper (SME, DH, XO, SM) shows it.
Public Function StepNumber(ByVal stepRoleID As Long) As Long
    StepNumber = Nz(DLookup("ChainOrder", "tblRoles", "RoleID=" & stepRoleID), 0)
End Function

Public Function RoleCodeOf(ByVal roleId As Variant) As String
    If IsNull(roleId) Then Exit Function
    RoleCodeOf = Nz(DLookup("RoleCode", "tblRoles", "RoleID=" & CLng(roleId)), "")
End Function

' ---------------------------------------------------------------------------
' Who may approve (checked at the write)
' ---------------------------------------------------------------------------

' Why the signed-in person may not approve or reject question qid now, or
' "" when they may. Reads the data file, so a role taken away since sign-in,
' or a step someone else moved on, counts at once. expectStep, when given,
' is the step the person saw: one moved on since counts as acted on.
Public Function ApproveProblem(ByVal qid As Long, Optional ByVal expectStep As Long = 0) As String
    Dim rs As DAO.Recordset, pid As Long, st As String, stepId As Long, code As String, author As Long, topicId As Long
    If Not DataLinked() Then ApproveProblem = "This copy has no data file.": Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT StatusID, CurrentStepRoleID, AuthorPersonID, TopicID FROM tblQuestions WHERE QuestionID=" & qid, _
        dbOpenSnapshot)
    If rs.EOF Then
        rs.Close
        ApproveProblem = "This question was deleted."
        Exit Function
    End If
    st = QStatusName(Nz(rs!StatusID, 0))
    stepId = Nz(rs!CurrentStepRoleID, 0)
    author = Nz(rs!AuthorPersonID, 0)
    topicId = Nz(rs!TopicID, 0)
    rs.Close
    If st <> QS_REVIEW Or stepId = 0 Then
        ApproveProblem = "It is " & LCase$(st) & " now, so it isn't waiting for an approval."
        Exit Function
    End If
    If expectStep <> 0 And stepId <> expectStep Then ApproveProblem = MOVED_ON_Q: Exit Function
    code = RoleCodeOf(stepId)
    pid = SignedInPersonID()
    If pid = 0 Or Not Nz(DLookup("IsActive", "tblPeople", "PersonID=" & pid), False) Or Not PersonHasRole(pid, code) Then
        ApproveProblem = "It is waiting on the " & code & ", and you aren't the " & code & " now. Your role may have been " & _
            "changed since you signed in."
        Exit Function
    End If
    If Not PersonCanUse(pid, APP_CODE) Then
        ApproveProblem = "Your access to the Exam Generator has been turned off in Personnel."
        Exit Function
    End If
    If code = "SME" And Not TopicSMEOf(pid, topicId) Then
        ApproveProblem = "It is waiting on the SMEs of " & Nz(DLookup("TopicName", "tblTopics", "TopicID=" & topicId), "its topic") & _
            ", and you aren't one of them now."
        Exit Function
    End If
    If pid = author Then
        ApproveProblem = "You wrote this question, so another " & code & " has to approve or reject it."
    ElseIf EditedVersion(qid, pid) Then
        ApproveProblem = "You changed this version of the question, so another " & code & " has to approve or reject it."
    End If
End Function

' True when person pid wrote or changed question version qid (an Authored,
' Edited or New version audit row): an SME who reworked a rejected question
' may not approve their own changes.
' Errors: the engine's.
Private Function EditedVersion(ByVal qid As Long, ByVal pid As Long) As Boolean
    EditedVersion = DCount("*", "tblAuditTrail", "ItemType=" & Q(ITEM_QUESTION) & " AND ItemID=" & qid & _
        " AND PersonID=" & pid & " AND ActionType IN (" & Q(AU_AUTHORED) & ", " & Q(AU_EDITED) & ", " & Q(AU_NEWVERSION) & ")") > 0
End Function

' EditedVersion as SQL, for the queues, the Dashboard and the emails, so they
' never send someone a question ApproveProblem would refuse: a condition that
' is True when person pidExpr did not write or change question idExpr. Both
' are SQL expressions, such as "q.QuestionID" and "pr.PersonID".
' Builds the SQL only.
Public Function NotEditorSql(ByVal idExpr As String, ByVal pidExpr As String) As String
    NotEditorSql = "NOT EXISTS (SELECT * FROM tblAuditTrail AS ap WHERE ap.ItemType=" & Q(ITEM_QUESTION) & _
        " AND ap.ItemID=" & idExpr & " AND ap.PersonID=" & pidExpr & " AND ap.ActionType IN (" & Q(AU_AUTHORED) & ", " & _
        Q(AU_EDITED) & ", " & Q(AU_NEWVERSION) & "))"
End Function

' A condition, as SQL, that is True when question qa (an alias, such as
' "q", or a table name) waits at a step person pidExpr holds: a role they
' have, and for the SME step, in a topic they are an SME on. For the
' queues, the Dashboard and the emails, so they match ApproveProblem.
' Builds the SQL only (it reads the SME role's id).
Public Function StepHolderSql(ByVal qa As String, ByVal pidExpr As String) As String
    StepHolderSql = qa & ".CurrentStepRoleID IN (SELECT RoleID FROM tblPersonRoles WHERE PersonID=" & pidExpr & ") AND (" & _
        qa & ".CurrentStepRoleID<>" & RoleID("SME") & " OR " & qa & ".TopicID IN (SELECT TopicID FROM tblTopicSMEs WHERE PersonID=" & _
        pidExpr & "))"
End Function

' Raise ERR_NOT_ALLOWED unless the signed-in person may approve or reject
' question qid now (ApproveProblem). Called first by ApproveQuestion and
' RejectQuestion. No side effects.
Public Sub RequireApprover(ByVal qid As Long, Optional ByVal expectStep As Long = 0)
    Dim problem As String
    problem = ApproveProblem(qid, expectStep)
    If Len(problem) > 0 Then Err.Raise ERR_NOT_ALLOWED, "modApprovals.RequireApprover", problem
End Sub

' True when the signed-in person may approve or reject question qid now:
' for the page, to grey out what they can't do.
Public Function CanApprove(ByVal qid As Long) As Boolean
    CanApprove = (Len(ApproveProblem(qid)) = 0)
End Function

' ---------------------------------------------------------------------------
' Approve and reject
' ---------------------------------------------------------------------------

' Approve question qid at its step, as the signed-in person. Before the last
' step it moves on to the next approver; at the last it becomes Approved and
' current, and any other current version of it is retired (Retired,
' RetiredOn, not current), all in one transaction. Returns "" and what
' happened, for the toast, in doneText; or why it can't be approved now
' (someone else acted on it first).
' expectStep is the step the person saw (0: as it stands); moved on since,
' it returns why instead.
' Errors: ERR_NOT_ALLOWED when the person may not approve it (RequireApprover).
Public Function ApproveQuestion(ByVal qid As Long, ByRef doneText As String, Optional ByVal expectStep As Long = 0) As String
    Dim ws As DAO.Workspace, rs As DAO.Recordset, inTrans As Boolean, stepId As Long, nextId As Long
    Dim key As Long, ver As Long, n As Long, oldVers As String, num As Long, desc As String, src As String
    doneText = ""
    ' One step for the rights check and the guarded write: the one shown.
    stepId = Nz(DLookup("CurrentStepRoleID", "tblQuestions", "QuestionID=" & qid), 0)
    If expectStep <> 0 And stepId <> expectStep Then ApproveQuestion = MOVED_ON_Q: Exit Function
    RequireApprover qid, stepId
    nextId = NextStepRoleID(stepId)
    key = Nz(DLookup("QuestionKey", "tblQuestions", "QuestionID=" & qid), 0)
    ver = Nz(DLookup("VersionNo", "tblQuestions", "QuestionID=" & qid), 0)
    Set ws = DBEngine.Workspaces(0)
    On Error GoTo Fail
    ws.BeginTrans: inTrans = True
    ' Only while it still waits at this step: someone may have acted on it since.
    If nextId <> 0 Then
        n = KitExecute("UPDATE tblQuestions SET CurrentStepRoleID=" & nextId & StillAtStep(qid, stepId))
    Else
        n = KitExecute("UPDATE tblQuestions SET StatusID=" & QStatusID(QS_APPROVED) & ", CurrentStepRoleID=Null, IsCurrent=True" & _
            StillAtStep(qid, stepId))
    End If
    If n = 0 Then
        ws.Rollback: inTrans = False
        ApproveQuestion = "Someone else approved or rejected it a moment ago. The list now shows where it stands."
        Exit Function
    End If
    AddAudit ITEM_QUESTION, qid, ver, AU_APPROVED, stepId
    If nextId = 0 Then
        ' The version it replaces stops being drawn now, not before.
        Set rs = CurrentDb.OpenRecordset("SELECT QuestionID, VersionNo FROM tblQuestions WHERE QuestionKey=" & key & _
            " AND IsCurrent AND QuestionID<>" & qid & " ORDER BY VersionNo", dbOpenSnapshot)
        Do While Not rs.EOF
            KitExecute "UPDATE tblQuestions SET IsCurrent=False, StatusID=" & QStatusID(QS_RETIRED) & ", RetiredOn=Now() " & _
                "WHERE QuestionID=" & rs!QuestionID
            AddAudit ITEM_QUESTION, rs!QuestionID, rs!VersionNo, AU_RETIRED, , "Replaced by version " & ver
            oldVers = oldVers & IIf(Len(oldVers) > 0, ", ", "") & "v" & rs!VersionNo
            rs.MoveNext
        Loop
        rs.Close
    End If
    ws.CommitTrans: inTrans = False
    If nextId <> 0 Then
        NoticeQuestionAtStep qid            ' queues the next step's emails; never raises
        doneText = "Approved. " & QuestionRef(key, ver) & " goes to the " & RoleCodeOf(nextId) & " next."
    ElseIf Len(oldVers) > 0 Then
        doneText = "Approved. " & QuestionRef(key, ver) & " is in use now; " & oldVers & " is retired."
    Else
        doneText = "Approved. " & QuestionRef(key, ver) & " is in the bank and can be drawn for exams."
    End If
    Exit Function
Fail:
    num = Err.Number: desc = Err.Description: src = Err.Source
    If inTrans Then ws.Rollback
    Err.Number = num: Err.Description = desc: Err.Source = src
    RaiseAgain "modApprovals.ApproveQuestion", qid
End Function

' Reject question qid at its step, as the signed-in person, with reason (in
' the audit row). It goes back to its author: Rejected, at no step. Returns
' "" or why it can't be rejected now (no reason, or someone else acted on it
' first).
' expectStep is the step the person saw (0: as it stands); moved on since,
' it returns why instead.
' Errors: ERR_NOT_ALLOWED when the person may not reject it (RequireApprover).
Public Function RejectQuestion(ByVal qid As Long, ByVal reason As Variant, Optional ByVal expectStep As Long = 0) As String
    Dim ws As DAO.Workspace, inTrans As Boolean, stepId As Long, ver As Long, n As Long, r As String
    Dim num As Long, desc As String, src As String
    ' One step for the rights check and the guarded write: the one shown.
    stepId = Nz(DLookup("CurrentStepRoleID", "tblQuestions", "QuestionID=" & qid), 0)
    If expectStep <> 0 And stepId <> expectStep Then RejectQuestion = MOVED_ON_Q: Exit Function
    RequireApprover qid, stepId
    RejectQuestion = ReasonProblem(reason)
    If Len(RejectQuestion) > 0 Then Exit Function
    r = CleanText(reason)
    ver = Nz(DLookup("VersionNo", "tblQuestions", "QuestionID=" & qid), 0)
    Set ws = DBEngine.Workspaces(0)
    On Error GoTo Fail
    ws.BeginTrans: inTrans = True
    n = KitExecute("UPDATE tblQuestions SET StatusID=" & QStatusID(QS_REJECTED) & ", CurrentStepRoleID=Null" & StillAtStep(qid, stepId))
    If n = 0 Then
        ws.Rollback: inTrans = False
        RejectQuestion = "Someone else approved or rejected it a moment ago, so it wasn't rejected."
        Exit Function
    End If
    AddAudit ITEM_QUESTION, qid, ver, AU_REJECTED, stepId, r
    ws.CommitTrans: inTrans = False
    NoticeQuestionReturned qid              ' queues the author's email; never raises
    Exit Function
Fail:
    num = Err.Number: desc = Err.Description: src = Err.Source
    If inTrans Then ws.Rollback
    Err.Number = num: Err.Description = desc: Err.Source = src
    RaiseAgain "modApprovals.RejectQuestion", qid
End Function

' What is wrong with a rejection's reason ("" when fine): it is required,
' and at most MAX_REASON characters once tidied.
Public Function ReasonProblem(ByVal reason As Variant, Optional ByVal who As String = "its author knows") As String
    Dim r As String
    r = Nz(CleanText(reason), "")
    If Len(r) = 0 Then
        ReasonProblem = "Give the reason, so " & who & " what to change."
    ElseIf Len(r) > MAX_REASON Then
        ReasonProblem = "The reason can be at most " & MAX_REASON & " characters; it is " & Len(r) & "."
    End If
End Function

' Questions waiting at the SME step that no SME on their topic can review
' now (modQuestions.TopicReviewerCount is 0: the admin took the SMEs off the
' topic or took their SME role away, or their access was turned off, here
' or in Personnel) go on to the DH, as a topic with no SME does at submit,
' with a Moved on audit row, so none is left where no one can act on it.
' It queues the DH's emails: the caller sends them (SendNoticesWithToast,
' or a page's Form_Timer after an opening sweep). Called when the Dashboard
' and Approvals open and after the admin changes a topic's SMEs or a person.
' Returns how many it moved on. Never raises: a failure is logged and the
' sweep goes on with the next question.
Public Function MoveOnStrandedSMESteps() As Long
    Dim rs As DAO.Recordset, ids As Collection, v As Variant, sme As Long, dh As Long, n As Long
    On Error GoTo Fail
    If Not DataLinked() Then Exit Function
    DBEngine.Idle dbRefreshCache            ' see changes other copies made just now
    sme = RoleID("SME"): dh = RoleID("DH")
    Set ids = New Collection
    Set rs = CurrentDb.OpenRecordset("SELECT QuestionID FROM tblQuestions WHERE StatusID=" & QStatusID(QS_REVIEW) & _
        " AND CurrentStepRoleID=" & sme, dbOpenSnapshot)
    Do While Not rs.EOF
        ids.Add CLng(rs!QuestionID)
        rs.MoveNext
    Loop
    rs.Close
    For Each v In ids
        If MoveOnIfStranded(CLng(v), sme, dh) Then n = n + 1
    Next
    MoveOnStrandedSMESteps = n
    Exit Function
Fail:
    LogError "modApprovals.MoveOnStrandedSMESteps"
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    MoveOnStrandedSMESteps = n
End Function

' For a toast after an admin change: " 2 questions waiting on no SME now went
' on to the DH." (with a leading space), or "" for none.
Public Function MovedOnNote(ByVal n As Long) As String
    If n <= 0 Then Exit Function
    MovedOnNote = " " & n & IIf(n = 1, " question", " questions") & " waiting on no SME now went on to the DH."
End Function

' MoveOnStrandedSMESteps for one question: True when it moved qid on.
' Never raises: a failure is logged.
Private Function MoveOnIfStranded(ByVal qid As Long, ByVal sme As Long, ByVal dh As Long) As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean
    On Error GoTo Fail
    If TopicReviewerCount(qid) > 0 Then Exit Function
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans: inTrans = True
    ' Only while it still waits at the SME step: an SME may have acted on it since.
    If KitExecute("UPDATE tblQuestions SET CurrentStepRoleID=" & dh & StillAtStep(qid, sme)) > 0 Then
        AddAudit ITEM_QUESTION, qid, DLookup("VersionNo", "tblQuestions", "QuestionID=" & qid), AU_MOVED_ON, sme, _
            "Moved on by the app: no SME on its topic can review it now."
        ws.CommitTrans: inTrans = False
        NoticeQuestionAtStep qid            ' queues the DH's emails; never raises
        MoveOnIfStranded = True
    Else
        ws.Rollback: inTrans = False
    End If
    Exit Function
Fail:
    If inTrans Then ws.Rollback
    LogError "modApprovals.MoveOnIfStranded", "question " & qid
End Function

' " WHERE" for an update that only touches question qid while it is still
' in review at step stepId.
Private Function StillAtStep(ByVal qid As Long, ByVal stepId As Long) As String
    StillAtStep = " WHERE QuestionID=" & qid & " AND StatusID=" & QStatusID(QS_REVIEW) & " AND CurrentStepRoleID=" & stepId
End Function

' ---------------------------------------------------------------------------
' What the pages show
' ---------------------------------------------------------------------------

' The questions waiting for the signed-in person: in review at a step whose
' role they hold now, the longest waiting first. Columns: id, QuestionKey,
' ref, QuestionText, qsort, TopicName, author, kind (New or New version),
' step, since (when it was last submitted or moved on), AuthorPersonID.
' search keeps those whose text, topic or Q number has it.
Public Function ApprovalQueueSql(ByVal search As String) As String
    Dim where As String, t As String
    where = "q.StatusID=" & QStatusID(QS_REVIEW) & " AND " & StepHolderSql("q", CStr(SignedInPersonID()))
    If Len(search) > 0 Then
        t = Q("*" & LikeLiteral(search) & "*")
        where = where & " AND (q.QuestionText LIKE " & t & " OR tp.TopicName LIKE " & t & " OR ('Q' & q.QuestionKey) LIKE " & t & ")"
    End If
    ApprovalQueueSql = "SELECT x.* FROM (SELECT q.QuestionID AS id, q.QuestionKey, 'Q' & q.QuestionKey & ' v' & q.VersionNo AS ref, " & _
        "Replace(Replace(Nz(q.QuestionText,''),Chr(13),' '),Chr(10),'') AS QuestionText, Left(Nz(q.QuestionText,''),255) AS qsort, " & _
        "tp.TopicName, " & PersonNameSql() & " AS author, IIf(Nz(q.ReplacesQuestionID,0)=0,'New','New version') AS kind, " & _
        "r.RoleCode AS step, q.AuthorPersonID, (SELECT Max(a.ActionOn) FROM tblAuditTrail AS a WHERE a.ItemType='" & ITEM_QUESTION & _
        "' AND a.ItemID=q.QuestionID) AS since " & _
        "FROM ((tblQuestions AS q LEFT JOIN tblTopics AS tp ON q.TopicID=tp.TopicID) " & _
        "LEFT JOIN " & PERSON_TABLE & " AS p ON q.AuthorPersonID=p.person_id) " & _
        "LEFT JOIN tblRoles AS r ON q.CurrentStepRoleID=r.RoleID WHERE " & where & ") AS x ORDER BY x.since, x.id"
End Function

' How many questions wait for the signed-in person (the Questions tab's count).
Public Function ApprovalCount() As Long
    If Not DataLinked() Then Exit Function
    ApprovalCount = DCount("*", "tblQuestions", "StatusID=" & QStatusID(QS_REVIEW) & " AND " & _
        StepHolderSql("tblQuestions", CStr(SignedInPersonID())))
End Function

' A person's name as the pickers show it, "" when they aren't listed.
Public Function PersonName(ByVal pid As Variant) As String
    Dim rs As DAO.Recordset
    If Nz(pid, 0) = 0 Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT " & PersonNameSql() & " AS nm FROM " & PERSON_TABLE & " AS p WHERE p.person_id=" & _
        CLng(pid), dbOpenSnapshot)
    If Not rs.EOF Then PersonName = Nz(rs!nm, "")
    rs.Close
End Function

' Who a rejected question goes back to, for the reject dialog: its author,
' and the SMEs on its topic, who may change it too.
Public Function ReturnsToText(ByVal qid As Long) As String
    Dim author As String, topic As String
    author = PersonName(DLookup("AuthorPersonID", "tblQuestions", "QuestionID=" & qid))
    topic = Nz(DLookup("TopicName", "tblTopics", "TopicID=" & Nz(DLookup("TopicID", "tblQuestions", "QuestionID=" & qid), 0)), "")
    ReturnsToText = IIf(Len(author) > 0, author & ", who wrote it", "Its author") & ". The SMEs on " & _
        IIf(Len(topic) > 0, topic, "its topic") & " can also change it and submit it again; it then starts again at the topic's SMEs, or at the DH if an SME on it resubmits it or none can review it."
End Function

' Why question qid was last sent back, for its author: "The XO sent it back
' (Smith, J. at 14:05 on 27 Oct): <reason>". "" unless it is rejected now.
Public Function RejectionText(ByVal qid As Long) As String
    Dim id As Long, rs As DAO.Recordset
    If QStatusName(Nz(DLookup("StatusID", "tblQuestions", "QuestionID=" & qid), 0)) <> QS_REJECTED Then Exit Function
    id = Nz(DMax("AuditID", "tblAuditTrail", "ItemType='" & ITEM_QUESTION & "' AND ItemID=" & qid & " AND ActionType=" & Q(AU_REJECTED)), 0)
    If id = 0 Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT StepRoleID, Comments FROM tblAuditTrail WHERE AuditID=" & id, dbOpenSnapshot)
    If Not rs.EOF Then
        RejectionText = "The " & IIf(Len(RoleCodeOf(rs!StepRoleID)) > 0, RoleCodeOf(rs!StepRoleID), "approver") & " sent it back (" & _
            AuditWho(id) & "): " & Nz(rs!comments, "no reason given") & IIf(Right$(Nz(rs!comments, ""), 1) Like "[.!?]", "", ".")
    End If
    rs.Close
End Function

' Question qid as plain text for the approver to read: its text, parts with
' points and markings, answer options with the correct one marked, the
' reference answers and the references it cites.
Public Function QuestionPreview(ByVal qid As Long) As String
    Dim rs As DAO.Recordset, s As String, ans As String
    Set rs = CurrentDb.OpenRecordset("SELECT q.QuestionText, q.TotalPoints, q.ReferenceAnswer, c.Marking FROM tblQuestions AS q " & _
        "LEFT JOIN tblClassLevels AS c ON q.ClassLevelID=c.ClassLevelID WHERE q.QuestionID=" & qid, dbOpenSnapshot)
    If rs.EOF Then rs.Close: Exit Function
    s = Nz(rs!QuestionText, "") & vbCrLf & "(" & PointsText(rs!TotalPoints) & IIf(IsNull(rs!Marking), "", ", " & rs!Marking) & ")"
    ans = Nz(rs!ReferenceAnswer, "")
    rs.Close
    s = s & OptionsText(qid, 0)
    Set rs = CurrentDb.OpenRecordset("SELECT p.PartID, p.PartLabel, p.PartText, p.Points, p.ReferenceAnswer, c.Marking " & _
        "FROM tblQuestionParts AS p LEFT JOIN tblClassLevels AS c ON p.ClassLevelID=c.ClassLevelID WHERE p.QuestionID=" & qid & _
        " ORDER BY p.SortOrder", dbOpenSnapshot)
    Do While Not rs.EOF
        s = s & vbCrLf & vbCrLf & rs!PartLabel & ". " & Nz(rs!PartText, "") & vbCrLf & "(" & PointsText(rs!Points) & _
            IIf(IsNull(rs!Marking), "", ", " & rs!Marking) & ")" & OptionsText(qid, rs!PartID)
        If Len(Nz(rs!ReferenceAnswer, "")) > 0 Then s = s & vbCrLf & "Reference answer: " & rs!ReferenceAnswer
        rs.MoveNext
    Loop
    rs.Close
    If Len(ans) > 0 Then s = s & vbCrLf & vbCrLf & "Reference answer: " & ans
    Set rs = CurrentDb.OpenRecordset("SELECT RefID, Paragraph FROM tblQuestionRefs WHERE QuestionID=" & qid, dbOpenSnapshot)
    If Not rs.EOF Then s = s & vbCrLf & vbCrLf & "References:"
    Do While Not rs.EOF
        s = s & vbCrLf & "- " & RefText(rs!RefID) & IIf(IsNull(rs!Paragraph), "", ", para " & rs!Paragraph)
        rs.MoveNext
    Loop
    rs.Close
    QuestionPreview = s
End Function

' The answer options of question qid's part partId (0: of the question
' itself), one a line, the correct one marked; "" when it has none.
Private Function OptionsText(ByVal qid As Long, ByVal partId As Long) As String
    Dim rs As DAO.Recordset, s As String
    Set rs = CurrentDb.OpenRecordset("SELECT OptionLabel, OptionText, IsCorrect FROM tblMCOptions WHERE QuestionID=" & qid & _
        IIf(partId = 0, " AND PartID Is Null", " AND PartID=" & partId) & " ORDER BY SortOrder", dbOpenSnapshot)
    Do While Not rs.EOF
        s = s & vbCrLf & "   " & rs!OptionLabel & ") " & Nz(rs!OptionText, "") & IIf(Nz(rs!IsCorrect, False), "   [correct]", "")
        rs.MoveNext
    Loop
    rs.Close
    OptionsText = s
End Function
