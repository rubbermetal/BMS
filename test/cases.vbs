
' Tests for general.vbs, outsideTemp_OnLoad.vbs and outsideTemp_OnUpdate.vbs.
' They run the real scripts against a fake page (page.vbs). Nothing touches the BMS.
'
'   On Windows:  test\run.cmd                      (Microsoft's own VBScript)
'   On Linux:    test/run.sh                       (Wine's, in Docker)
'   Add a file name to test another copy of general, e.g. one saved off the page.
'
' Targets and limits are read from the settings at the top of general, so tuning
' those does not break the tests. The cooling schedule is written out in full below.
Dim tPass, tFail, cOat, cN, cRow, cRows, cS, cT, cMoves
tPass = 0 : tFail = 0

Sub check(what, ok)
	If ok Then
		tPass = tPass + 1
	Else
		tFail = tFail + 1
		WScript.Echo "FAIL  " & what
	End If
End Sub
Sub checkEq(what, got, want)
	check what & ": got " & CStr(got) & ", want " & CStr(want), (CStr(got) = CStr(want))
End Sub
Sub checkBoth(what, point1, point2, want)
	checkEq what & ", AHU-1", pgOut(point1), want
	checkEq what & ", AHU-2", pgOut(point2), want
End Sub
Sub section(name)
	WScript.Echo "-- " & name
End Sub

section "settings make sense together"
check "the cold-weather target is not above the normal heating target", MIX_TARGET_HEAT_COLD <= MIX_TARGET_HEAT
check "the fast-close limit (MIX_LOW_MA) is below the cold-weather target and its deadband", MIX_LOW_MA < MIX_TARGET_HEAT_COLD - MIX_DEADBAND
check "the OA floor is never under 35 % (the building goes negative)", MIX_OA_MIN >= 35
check "the OA ceilings are between the floor and 100 %", MIX_OA_MAX > MIX_OA_MIN And MIX_OA_MAX <= 100 And MIX_FREE_OA_MAX > MIX_OA_MIN And MIX_FREE_OA_MAX <= 100
check "the targets are between 35 and 60 F", MIX_TARGET_HEAT_COLD >= 35 And MIX_TARGET_HEAT <= 60 And MIX_TARGET_FREE >= 35 And MIX_TARGET_FREE <= 60
check "the hot-day margin is over 0 and small enough that normal return air can meet it", MIX_HOT_MARGIN > 0 And MIX_HOT_MARGIN <= 10
check "the hot-day OA limit is between the floor and the free cooling ceiling", MIX_HOT_OA_MAX >= MIX_OA_MIN And MIX_HOT_OA_MAX <= MIX_FREE_OA_MAX
check "the hot-day RA limit is between the least and the most the RA closes", MIX_HOT_RA_MAX >= MIX_FREE_RA_MIN And MIX_HOT_RA_MAX <= 95

section "heating target follows the outside temp"
checkEq "just below the split", mixHeatTarget(MIX_COLD_BELOW - 0.1), MIX_TARGET_HEAT_COLD
checkEq "exactly at the split", mixHeatTarget(MIX_COLD_BELOW), MIX_TARGET_HEAT
checkEq "just above the split", mixHeatTarget(MIX_COLD_BELOW + 0.1), MIX_TARGET_HEAT
checkEq "below zero", mixHeatTarget(-10), MIX_TARGET_HEAT_COLD

' Runs one update from dampers at 60/60 and says which way each AHU's OA damper went.
Function oaMove(oat, ma, chillerOn)
	pgReset
	pgSet oat, ma, chillerOn
	outsideTemp_OnUpdate
	oaMove = Sgn(pgOut(ahu1OAdamper) - 60)
	If Sgn(pgOut(ahu2OAdamper) - 60) <> oaMove Then oaMove = "AHUs differ"
End Function
Sub checkHolds(what, oat, target)
	checkEq what & ", mixed air 2 F over the target: OA opens", oaMove(oat, target + MIX_DEADBAND + 1, False), 1
	checkEq what & ", mixed air 2 F under the target: OA closes", oaMove(oat, target - MIX_DEADBAND - 1, False), -1
	checkEq what & ", mixed air on the target: OA stays", oaMove(oat, target, False), 0
	checkEq what & ", mixed air at the top of the deadband: OA stays", oaMove(oat, target + MIX_DEADBAND, False), 0
	checkEq what & ", mixed air at the bottom of the deadband: OA stays", oaMove(oat, target - MIX_DEADBAND, False), 0
End Sub

section "the running script holds the right target"
For Each cOat In Array(-5, 0, 5, 12, 18, 22, 28, MIX_COLD_BELOW - 0.5)
	checkHolds "heating, " & cOat & " F outside", cOat, MIX_TARGET_HEAT_COLD
Next
For Each cOat In Array(MIX_COLD_BELOW, 33, 38, 43, 45, 48, 50)
	checkHolds "heating, " & cOat & " F outside", cOat, MIX_TARGET_HEAT
Next
For Each cOat In Array(50.1, 53, 55, 56, 60, 62, 65, 72)
	checkHolds "free cooling, " & cOat & " F outside", cOat, MIX_TARGET_FREE
Next

section "chiller off: never the scheduled dampers, however high the sensor reads"
For Each cOat In Array(72.1, 73, 76, 80, 83, 85, 88, 90, 92, 95, 105)
	checkHolds "free cooling, " & cOat & " F on the sensor", cOat, MIX_TARGET_FREE
	pgReset
	pgSet cOat, MIX_TARGET_FREE, False
	outsideTemp_OnUpdate
	checkEq cOat & " F: label", dataWindow.value, "Free Cooling Mode"
	checkEq cOat & " F: AHU-1 blower", pgOut(ahu1BlowerControl), 82
	checkEq cOat & " F: AHU-2 blower", pgOut(ahu2BlowerControl), 82
	checkEq cOat & " F: HV-4 damper", pgOut(hv4MAdamper), 40
	checkEq cOat & " F: RA dampers stay put on target", pgOut(ahu1RAdamper) & "/" & pgOut(ahu2RAdamper), "60/60"
Next

section "chiller on: the cooling schedule, row by row"
' sensor, RA % closed, OA % open, blowers, HV-4, RH setpoint, discharge (return RH 55+), discharge (below 55)
cRows = Array( _
	Array(105, 40, 45, 98, 50, 55, 55, 55), Array(92, 40, 45, 98, 50, 55, 55, 55), Array(91, 41, 46, 98, 50, 55, 55, 55), _
	Array(90, 42, 47, 98, 50, 55, 55, 55), Array(89, 43, 48, 98, 50, 55, 55, 55), Array(88, 44, 49, 98, 50, 55, 55, 55), _
	Array(87, 45, 50, 98, 50, 55, 55, 55), Array(86, 44, 51, 98, 50, 55, 55, 55), Array(85, 43, 52, 98, 50, 55, 55, 55), _
	Array(84, 42, 53, 98, 50, 55, 55, 55), Array(83, 41, 54, 98, 50, 55, 55, 55), Array(82.9, 40, 55, 98, 50, 55, 55, 55), _
	Array(80, 40, 55, 98, 50, 55, 55, 55), Array(79.9, 45, 55, 98, 50, 55, 55, 55), Array(75.1, 45, 55, 98, 50, 55, 55, 55), _
	Array(75, 45, 55, 98, 100, 55, 55, 55), Array(72.1, 45, 55, 98, 100, 55, 55, 55), Array(72, 50, 50, 98, 100, 55, 55, 53), _
	Array(62.1, 50, 50, 98, 100, 55, 55, 53), Array(62, 45, 45, 98, 100, 55, 53, 50), Array(55.1, 45, 45, 98, 100, 55, 53, 50), _
	Array(55, 40, 40, 98, 50, 50, 55, 50), Array(50.1, 40, 40, 98, 50, 50, 55, 50), Array(50, 40, 40, 95, 50, 50, 55, 50), _
	Array(45, 40, 40, 95, 50, 50, 55, 50))
For Each cRow In cRows
	For cN = 0 To 1     ' 0: return air under 55 % RH, 1: at 55 %
		pgReset
		pgSet cRow(0), 70, True
		If cN = 0 Then ahu2RH.value = 54 Else ahu2RH.value = 55
		outsideTemp_OnUpdate
		cS = "chiller on, " & cRow(0) & " F: "
		checkEq cS & "status", chillerStatus.value, "ON"
		checkBoth cS & "RA", ahu1RAdamper, ahu2RAdamper, cRow(1)
		checkBoth cS & "OA", ahu1OAdamper, ahu2OAdamper, cRow(2)
		checkBoth cS & "blower", ahu1BlowerControl, ahu2BlowerControl, cRow(3)
		checkEq cS & "HV-4", pgOut(hv4MAdamper), cRow(4)
		checkBoth cS & "RH setpoint", ahu1RhSp, ahu2RhSp, cRow(5)
		checkBoth cS & "cooling setpoint", ahu1ClgSp, ahu2ClgSp, cRow(7 - cN)
		checkBoth cS & "heating setpoint", ahu1HtgSp, ahu2HtgSp, cRow(7 - cN)
		checkEq cS & "label", Left(dataWindow.value, 10), "Cooling - "
	Next
Next
For Each cOat In Array(44.9, 35, 20)
	pgReset
	pgSet cOat, 60, True
	outsideTemp_OnUpdate
	checkEq "chiller reads on at " & cOat & " F: still the heating side", dataWindow.value, "Normal Heating Mode"
	check "chiller reads on at " & cOat & " F: the OA damper moves one step, no jump", Abs(pgOut(ahu1OAdamper) - 60) <= MIX_STEP
Next

section "chiller status"
pgReset : pgSet 60, 60, False : ahu1DA.value = 55 : ahu2DA.value = 55
outsideTemp_OnUpdate
checkEq "mixed air exactly 5 F over discharge", chillerStatus.value, "OFF"
pgReset : pgSet 60, 60, False : ahu1DA.value = 54.5 : ahu2DA.value = 54.5
outsideTemp_OnUpdate
checkEq "mixed air 5.5 F over discharge", chillerStatus.value, "ON"
pgReset : pgSet 80, 62, True
outsideTemp_OnUpdate
pgSet 80, 62, False
pgWaitOver
outsideTemp_OnUpdate
checkEq "chiller goes off at 80 F: free cooling takes over", dataWindow.value, "Free Cooling Mode"
checkEq "chiller goes off at 80 F: OA steps on from the schedule's 55, no jump", pgOut(ahu1OAdamper), 55 + MIX_STEP
pgSet 80, 62, True
outsideTemp_OnUpdate
checkEq "chiller comes back on: the schedule takes over at once", pgOut(ahu1OAdamper) & "/" & pgOut(ahu1RAdamper), "55/40"

section "copilot off: hands off"
For Each cOat In Array(20, 48, 60, 80)
	pgReset
	pgSet cOat, 65, False
	copilot.value = False
	cS = pgState()
	outsideTemp_OnUpdate
	checkEq "nothing commanded at " & cOat & " F", pgState(), cS
Next

section "one move, then wait"
For Each cOat In Array(25, 60, 80)
	pgReset
	pgSet cOat, 65, False
	outsideTemp_OnUpdate
	cS = pgOut(ahu1OAdamper) & "/" & pgOut(ahu1RAdamper)
	check "the first pass moves at " & cOat & " F", pgOut(ahu1OAdamper) > 60
	outsideTemp_OnUpdate
	checkEq "a second pass right away does not at " & cOat & " F", pgOut(ahu1OAdamper) & "/" & pgOut(ahu1RAdamper), cS
Next
check "no move yet: ready", mixWaitDone(Empty)
check "just moved: not ready", Not mixWaitDone(Timer)
check "moved before midnight, now after it: ready", mixWaitDone(Timer + 1000)

section "each AHU answers to its own mixed air"
For Each cOat In Array(25, 38, 60, 80)
	pgReset
	pgSet cOat, 50, False
	pgMixed 58, 36
	ahu1DA.value = 60 : ahu2DA.value = 60
	outsideTemp_OnUpdate
	check cOat & " F: AHU-1 too warm, opens", pgOut(ahu1OAdamper) > 60
	check cOat & " F: AHU-2 too cold, closes", pgOut(ahu2OAdamper) < 60
Next

section "damper limits"
' Pushes one way for 120 moves; the OA and RA must stop at the limits.
Sub checkLimits(what, oat, ma, wantOa, wantRa)
	Dim k, oa, big
	big = 0
	pgReset
	pgSet oat, ma, False
	For k = 1 To 120
		oa = pgOut(ahu1OAdamper)
		pgWaitOver
		outsideTemp_OnUpdate
		If Abs(pgOut(ahu1OAdamper) - oa) > big Then big = Abs(pgOut(ahu1OAdamper) - oa)
	Next
	checkEq what & ": OA stops at", pgOut(ahu1OAdamper), wantOa
	checkEq what & ": RA stops at", pgOut(ahu1RAdamper), wantRa
	check what & ": no move over " & MIX_STEP_FAST & " %", big <= MIX_STEP_FAST And big > 0
End Sub
checkLimits "heating, warm mixed air", 35, 65, MIX_OA_MAX, MIX_RA_MAX
checkLimits "heating, cold mixed air", 20, 33, MIX_OA_MIN, MIX_OA_MIN
checkLimits "free cooling 50 to 55 F, warm mixed air", 53, 65, MIX_FREE_OA_MAX, 85
checkLimits "free cooling over 55 F, warm mixed air", 60, 65, MIX_FREE_OA_MAX, 95
checkLimits "free cooling over 72 F, warm mixed air", 78, 65, MIX_FREE_OA_MAX, 95
checkLimits "free cooling, cold mixed air", 60, 40, MIX_OA_MIN, MIX_FREE_RA_MIN

section "hot day, chiller off: the dampers hold back"
' One pass from a starting position. cooler = how far mixed air is below return air.
' The AHUs get different return temps, so each has to use its own.
Sub hotPass(oat, cooler1, cooler2, oa, ra)
	pgReset
	pgDampers oa, ra
	pgSet oat, 60, False
	ahu1RAtemp.value = 76 : ahu2RAtemp.value = 69
	pgMixed 76 - cooler1, 69 - cooler2
	ahu1DA.value = 78 : ahu2DA.value = 78
	outsideTemp_OnUpdate
End Sub
Sub checkDampers(what, oa, ra)
	checkBoth what & ": OA", ahu1OAdamper, ahu2OAdamper, oa
	checkBoth what & ": RA", ahu1RAdamper, ahu2RAdamper, ra
End Sub
Dim hOa, hRa, hM
hOa = MIX_HOT_OA_MAX : hRa = MIX_HOT_RA_MAX : hM = MIX_HOT_MARGIN
For Each cOat In Array(51, 60, 72, 73, 90)     ' the outside sensor must not matter
	cS = "sensor " & cOat & " F, "
	hotPass cOat, -5, -5, hOa, hRa
	checkDampers cS & "mixed air warmer than return, at the limits: they stay", hOa, hRa
	checkEq cS & "label", dataWindow.value, "Free Cooling Mode"
	hotPass cOat, hM - 0.1, hM - 0.1, hOa, hRa
	checkDampers cS & "just short of the margin: holds", hOa, hRa
	hotPass cOat, hM, hM, hOa, hRa
	checkDampers cS & "exactly the margin: keeps cooling", hOa + MIX_STEP, hRa + MIX_STEP
	hotPass cOat, 0, 0, hOa + 10, hRa + 10
	checkDampers cS & "past the limits: they walk back one step", hOa + 10 - MIX_STEP, hRa + 10 - MIX_STEP
	hotPass cOat, 0, 0, hOa - 1, hRa - 1
	checkDampers cS & "just under the limits: they stop at the limits", hOa, hRa
Next
hotPass 80, 0, hM + 3, hOa, hRa
checkEq "only AHU-1 is not cooling: AHU-1 holds", pgOut(ahu1OAdamper), hOa
checkEq "only AHU-1 is not cooling: AHU-2 opens", pgOut(ahu2OAdamper), hOa + MIX_STEP
hotPass 80, hM + 3, 0, hOa, hRa
checkEq "only AHU-2 is not cooling: AHU-1 opens", pgOut(ahu1OAdamper), hOa + MIX_STEP
checkEq "only AHU-2 is not cooling: AHU-2 holds", pgOut(ahu2OAdamper), hOa
For Each cRow In Array("-----", 0, 200)         ' dead return sensor: counts as 70 F
	ahu1RAtemp.value = cRow
	check "return sensor reads " & cRow & ", mixed air 80: holds", mixTooHot(80, ahu1RAtemp)
	check "return sensor reads " & cRow & ", mixed air 55: keeps cooling", Not mixTooHot(55, ahu1RAtemp)
Next
checkLimits "hot day, 120 moves", 85, 78, MIX_HOT_OA_MAX, MIX_HOT_RA_MAX
pgReset : pgSet 40, 70, False : outsideTemp_OnUpdate
checkEq "the heating side is not held back", pgOut(ahu1OAdamper), 60 + MIX_STEP

section "a dead mixed air sensor moves nothing"
pgReset : pgSet 25, 60, False
ahu1MAa.value = "-----"
mixAirControl ahu1MAa, ahu1OAdamperMode, ahu1OAdamper, ahu1RAdamperMode, ahu1RAdamper, lastMixMove1
checkEq "heating", pgOut(ahu1OAdamper), 60
mixFreeControl ahu1MAa, ahu1RAtemp, ahu1OAdamperMode, ahu1OAdamper, ahu1RAdamperMode, ahu1RAdamper, 95, lastMixMove1
checkEq "free cooling", pgOut(ahu1OAdamper), 60

' A simple building: return air at simReturn, mixed with outside air in proportion to the dampers.
Dim simReturn
simReturn = 70
Function simMixed(realOat)
	Dim oa, raOpen
	oa = pgOut(ahu1OAdamper)
	raOpen = 100 - pgOut(ahu1RAdamper)
	simMixed = Round(simReturn - (oa / (oa + raOpen)) * (simReturn - realOat), 1)
End Function
' Runs it for a number of damper moves; cMoves counts OA moves in the last 20.
Sub simRun(realOat, sensor, passes)
	Dim k, oa
	cMoves = 0
	For k = 1 To passes
		pgSet sensor, simMixed(realOat), False
		ahu1RAtemp.value = simReturn : ahu2RAtemp.value = simReturn
		pgWaitOver
		oa = pgOut(ahu1OAdamper)
		outsideTemp_OnUpdate
		If k > passes - 20 And pgOut(ahu1OAdamper) <> oa Then cMoves = cMoves + 1
	Next
End Sub
Sub checkSettled(what, realOat, target)
	check what & ": mixed air settles at " & target & " (got " & simMixed(realOat) & ")", Abs(simMixed(realOat) - target) <= MIX_DEADBAND + 0.05
	checkEq what & ": the dampers are not hunting, moves", cMoves, 0
End Sub

section "simulated days"
For Each cOat In Array(0, 10, 20, 28)
	pgReset : simRun cOat, cOat, 150
	checkSettled "a " & cOat & " F day", cOat, MIX_TARGET_HEAT_COLD
Next
For Each cOat In Array(31, 35, 38)
	pgReset : simRun cOat, cOat, 150
	checkSettled "a " & cOat & " F day", cOat, MIX_TARGET_HEAT
Next
pgReset : simRun 38, 38, 150
simRun 38, 76, 150
checkSettled "sun on the sensor: 76 F shown, really 38 F", 38, MIX_TARGET_FREE
checkEq "sun on the sensor: label", dataWindow.value, "Free Cooling Mode"
simRun 38, 38, 150
checkSettled "the sun goes down again", 38, MIX_TARGET_HEAT

simReturn = 74
pgReset : simRun 85, 88, 150
checkDampers "a real 85 F day, chiller off", MIX_HOT_OA_MAX, MIX_HOT_RA_MAX
checkEq "a real 85 F day: not hunting, moves", cMoves, 0
pgReset : simRun 60, 64, 150
checkDampers "a 60 F morning, wide open", MIX_FREE_OA_MAX, 95
simRun 90, 93, 150
checkDampers "it warms up to 90 F: they walk back", MIX_HOT_OA_MAX, MIX_HOT_RA_MAX
simRun 60, 64, 150
checkDampers "it cools off again: wide open again", MIX_FREE_OA_MAX, 95
pgReset : simRun 60, 86, 150
checkDampers "sun on the sensor, 86 F shown, really 60 F: free cooling is not held back", MIX_FREE_OA_MAX, 95
pgReset : simRun 85, 60, 150
checkDampers "the sensor reads 60 F but it is really 85 F: still holds", MIX_HOT_OA_MAX, MIX_HOT_RA_MAX
simReturn = 80
pgReset : simRun 68, 71, 150
checkDampers "a warm 80 F building, 68 F outside: free cooling is not held back", MIX_FREE_OA_MAX, 95
cT = 0
For cOat = 40 To 100
	For Each cN In Array(67, 71, 74, 77)
		simReturn = cN
		pgReset : simRun cOat, 88, 90
		If cMoves = 0 Then cT = cT + 1 Else check "sensor at 88 F, really " & cOat & " F, return " & cN & " F: hunting", False
	Next
Next
checkEq "outside and return temps that settle without hunting", cT, 244
simReturn = 70

section "OnLoad does the same as OnUpdate, with no script error at any temp"
cT = 0
For cOat = -20 To 110
	For cN = 0 To 1
		pgReset : pgSet cOat, 55, (cN = 1) : outsideTemp_OnUpdate : cS = pgState()
		pgReset : pgSet cOat, 55, (cN = 1) : outsideTemp_OnLoad
		If pgState() = cS Then cT = cT + 1 Else check "OnLoad differs at " & cOat & " F", False
	Next
Next
checkEq "temps that match", cT, 262
pgReset : pgSet "76.4", 55, False : outsideTemp_OnUpdate
checkEq "an outside temp that arrives as text", dataWindow.value, "Free Cooling Mode"

WScript.Echo ""
WScript.Echo "DONE: " & tPass & " passed, " & tFail & " failed"
If tFail > 0 Then WScript.Quit 1
WScript.Quit 0
