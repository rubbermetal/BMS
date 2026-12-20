' A stand-in for the EBI page: every field the scripts use, plus helpers to set
' conditions and run the real OnUpdate/OnLoad. Joined into one script by run.sh / run.cmd.
Class FakePoint
	Public value
	Public linecolor
End Class

Dim ahu1MA : Set ahu1MA = New FakePoint
Dim ahu2MA : Set ahu2MA = New FakePoint
Dim ahu1MAa : Set ahu1MAa = New FakePoint
Dim ahu2MAa : Set ahu2MAa = New FakePoint
Dim ahu1DA : Set ahu1DA = New FakePoint
Dim ahu2DA : Set ahu2DA = New FakePoint
Dim ahu1RAtemp : Set ahu1RAtemp = New FakePoint
Dim ahu2RAtemp : Set ahu2RAtemp = New FakePoint
Dim ahu1RH : Set ahu1RH = New FakePoint
Dim ahu2RH : Set ahu2RH = New FakePoint
Dim HtgDsch1 : Set HtgDsch1 = New FakePoint
Dim HtgDsch2 : Set HtgDsch2 = New FakePoint
Dim ahu1BlowerSpeed : Set ahu1BlowerSpeed = New FakePoint
Dim ahu2BlowerSpeed : Set ahu2BlowerSpeed = New FakePoint
Dim outsideTemp : Set outsideTemp = New FakePoint
Dim chillerStatus : Set chillerStatus = New FakePoint
Dim copilot : Set copilot = New FakePoint
Dim spMaintain : Set spMaintain = New FakePoint
Dim currentShift : Set currentShift = New FakePoint
Dim dataWindow : Set dataWindow = New FakePoint
Dim DewPoint : Set DewPoint = New FakePoint
Dim loadcalc : Set loadcalc = New FakePoint
Dim maEnth : Set maEnth = New FakePoint
Dim timeNow : Set timeNow = New FakePoint
Dim eastBuldingStatic : Set eastBuldingStatic = New FakePoint
Dim alphanum3 : Set alphanum3 = New FakePoint
Dim alphanum10 : Set alphanum10 = New FakePoint
Dim alphanum11 : Set alphanum11 = New FakePoint
Dim alphanum21 : Set alphanum21 = New FakePoint
Dim alphanum100 : Set alphanum100 = New FakePoint
Dim hv4Alarm : Set hv4Alarm = New FakePoint
Dim ahu1Alarm : Set ahu1Alarm = New FakePoint
Dim ahu2Alarm : Set ahu2Alarm = New FakePoint
Dim alarmSilence : Set alarmSilence = New FakePoint
Dim ahu1OAdamper : Set ahu1OAdamper = New FakePoint
Dim ahu1OAdamperMode : Set ahu1OAdamperMode = New FakePoint
Dim ahu2OAdamper : Set ahu2OAdamper = New FakePoint
Dim ahu2OAdamperMode : Set ahu2OAdamperMode = New FakePoint
Dim ahu1RAdamper : Set ahu1RAdamper = New FakePoint
Dim ahu1RAdamperMode : Set ahu1RAdamperMode = New FakePoint
Dim ahu2RAdamper : Set ahu2RAdamper = New FakePoint
Dim ahu2RAdamperMode : Set ahu2RAdamperMode = New FakePoint
Dim ahu1BlowerControl : Set ahu1BlowerControl = New FakePoint
Dim ahu1BlowerMode : Set ahu1BlowerMode = New FakePoint
Dim ahu2BlowerControl : Set ahu2BlowerControl = New FakePoint
Dim ahu2BlowerMode : Set ahu2BlowerMode = New FakePoint
Dim hv4MAdamper : Set hv4MAdamper = New FakePoint
Dim hv4DamperMode : Set hv4DamperMode = New FakePoint
Dim ahu1RhSp : Set ahu1RhSp = New FakePoint
Dim ahu1RhSpMode : Set ahu1RhSpMode = New FakePoint
Dim ahu2RhSp : Set ahu2RhSp = New FakePoint
Dim ahu2RhSpMode : Set ahu2RhSpMode = New FakePoint
Dim ahu1ClgSp : Set ahu1ClgSp = New FakePoint
Dim ahu1ClgSpMode : Set ahu1ClgSpMode = New FakePoint
Dim ahu2ClgSp : Set ahu2ClgSp = New FakePoint
Dim ahu2ClgSpMode : Set ahu2ClgSpMode = New FakePoint
Dim ahu1HtgSp : Set ahu1HtgSp = New FakePoint
Dim ahu1HtgSpMode : Set ahu1HtgSpMode = New FakePoint
Dim ahu2HtgSp : Set ahu2HtgSp = New FakePoint
Dim ahu2HtgSpMode : Set ahu2HtgSpMode = New FakePoint
Dim pgAll
pgAll = Array( _
	ahu1MA, ahu2MA, ahu1MAa, ahu2MAa, ahu1DA, ahu2DA, ahu1RAtemp, ahu2RAtemp, _
	ahu1RH, ahu2RH, HtgDsch1, HtgDsch2, ahu1BlowerSpeed, ahu2BlowerSpeed, outsideTemp, chillerStatus, _
	copilot, spMaintain, currentShift, dataWindow, DewPoint, loadcalc, maEnth, timeNow, _
	eastBuldingStatic, alphanum3, alphanum10, alphanum11, alphanum21, alphanum100, hv4Alarm, ahu1Alarm, _
	ahu2Alarm, alarmSilence, ahu1OAdamper, ahu1OAdamperMode, ahu2OAdamper, ahu2OAdamperMode, ahu1RAdamper, ahu1RAdamperMode, _
	ahu2RAdamper, ahu2RAdamperMode, ahu1BlowerControl, ahu1BlowerMode, ahu2BlowerControl, ahu2BlowerMode, hv4MAdamper, hv4DamperMode, _
	ahu1RhSp, ahu1RhSpMode, ahu2RhSp, ahu2RhSpMode, ahu1ClgSp, ahu1ClgSpMode, ahu2ClgSp, ahu2ClgSpMode, _
	ahu1HtgSp, ahu1HtgSpMode, ahu2HtgSp, ahu2HtgSpMode)
alphanum11.value = 9      ' general reads this while it loads

' Back to a quiet page: copilot on, dampers 60/60, both waits expired.
Sub pgReset()
	Dim p
	For Each p In pgAll
		p.value = 0
	Next
	copilot.value = True
	spMaintain.value = False
	ahu1RAtemp.value = 70 : ahu2RAtemp.value = 70
	ahu1RH.value = 35 : ahu2RH.value = 35
	HtgDsch1.value = 55 : HtgDsch2.value = 55
	ahu1BlowerSpeed.value = 82 : ahu2BlowerSpeed.value = 82
	alphanum3.value = 75 : alphanum11.value = 9
	hv4Alarm.value = 3 : ahu1Alarm.value = 3 : ahu2Alarm.value = 3
	chillerStatus.value = "OFF"
	pgDampers 60, 60
	pgWaitOver
End Sub

Sub pgDampers(oa, ra)
	ahu1OAdamper.value = numPad(oa) : ahu2OAdamper.value = numPad(oa)
	ahu1RAdamper.value = numPad(ra) : ahu2RAdamper.value = numPad(ra)
End Sub

Sub pgWaitOver()
	lastMixMove1 = Empty
	lastMixMove2 = Empty
End Sub

' Corrected mixed air for each AHU (OnUpdate takes 1.8 and 5.5 off the raw points).
Sub pgMixed(ma1, ma2)
	ahu1MA.value = ma1 + 1.8
	ahu2MA.value = ma2 + 5.5
End Sub

' One set of conditions. The chiller is on when mixed air is over 5 F above discharge.
Sub pgSet(oat, ma, chillerOn)
	outsideTemp.value = oat
	pgMixed ma, ma
	If chillerOn Then
		ahu1DA.value = ma - 12 : ahu2DA.value = ma - 12
	Else
		ahu1DA.value = ma + 3 : ahu2DA.value = ma + 3
	End If
End Sub

Function pgOut(point)
	pgOut = CDbl(point.value)
End Function

' Everything the scripts command, as one line of text.
Function pgState()
	Dim p, s
	s = ""
	For Each p In Array(ahu1OAdamper, ahu2OAdamper, ahu1RAdamper, ahu2RAdamper, ahu1BlowerControl, ahu2BlowerControl, _
		hv4MAdamper, ahu1RhSp, ahu2RhSp, ahu1ClgSp, ahu2ClgSp, ahu1HtgSp, ahu2HtgSp, dataWindow, chillerStatus)
		s = s & CStr(p.value) & " | "
	Next
	pgState = s
End Function
