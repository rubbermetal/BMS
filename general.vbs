Class ControlField
	Public value
End Class

Dim control, status, steamPressure
' ===== Mixed air damper control (tune here) =====
' OA = outside damper, % open. RA = return damper, % closed (0 = fully open).
' Temperatures are deg F. Mixed air is the corrected reading (ahu1MAa / ahu2MAa).

' Mixed air targets: the dampers move to bring mixed air to these.
Const MIX_TARGET_HEAT = 45       ' heating, when it is MIX_COLD_BELOW or warmer outside
Const MIX_TARGET_HEAT_COLD = 42  ' heating, when it is colder than MIX_COLD_BELOW outside
Const MIX_COLD_BELOW = 30        ' outside temp that switches between the two heating targets
Const MIX_TARGET_FREE = 50       ' free cooling (above 50 outside with the chiller off)
Const MIX_DEADBAND = 1           ' dampers rest while mixed air is within this many degrees of the target

' Damper limits: how far the dampers may travel.
Const MIX_OA_MIN = 35            ' least the OA opens, always. Below this the building goes negative
Const MIX_OA_MAX = 90            ' most the OA opens in heating (keeps building static down)
Const MIX_RA_MAX = 90            ' most the RA closes in heating
Const MIX_FREE_OA_MAX = 100      ' most the OA opens in free cooling
Const MIX_FREE_RA_MIN = 35       ' least the RA closes in free cooling (condE and condG set the most)

' Hot day, chiller off: free cooling only. If outside air is not cooling the building,
' hold the dampers back. Each AHU compares its mixed air with its own return air, so sun
' on the outside sensor does not matter.
Const MIX_HOT_MARGIN = 4         ' hold back unless mixed air is at least this many degrees below return air
Const MIX_HOT_OA_MAX = 55        ' most the OA opens while holding back
Const MIX_HOT_RA_MAX = 45        ' most the RA closes while holding back

' Damper speed: how often and how far the dampers move.
Const MIX_WAIT_SEC = 60          ' seconds between moves, so mixed air can respond
Const MIX_STEP = 2               ' normal move, %
Const MIX_STEP_SLOW = 1          ' smaller OA opening move in cold weather, % (heating)
Const MIX_COLD_OAT = 32          ' use MIX_STEP_SLOW at or below this outside temp (heating)
Const MIX_STEP_FAST = 5          ' bigger OA closing move when mixed air is too cold, % (heating). Also the most the RA moves at once
Const MIX_LOW_MA = 40            ' use MIX_STEP_FAST to close the OA below this mixed air temp (heating)

' ===== Heating humidity (tune here) =====
Const RH_DEW_POINT = 40          ' dew point to hold, deg F. Each AHU's RH setpoint is worked out from this and its return temp
Const RH_MIN_CHANGE = 1          ' leave the RH setpoint alone until it would change by this much, % RH
Dim lastMixMove1, lastMixMove2
steamPressure = alphanum11.value - 1

Function timeFetch ( )
	
	currentTime = Time
	timeNow.value = currentTime

End Function

Function dp ( )
	a = 17.27
	b = 237.7
	avgRaTemp = (((CDbl(Abs(ahu2RAtemp.value)) + CDbl(Abs(ahu1RAtemp.value))) / 2) - 32)  *  5 / 9
	avgRaRh = (CDbl(ahu1RH.value) + CDbl(ahu2RH.value)) / 2
	avgRaRhFormatted = avgRaRh / 100

	dp =  RoundToOneDecimal(((avgRaTemp  -  ((100 - avgRaRh) / 5)) * 1.8) + 32) 
End Function
Function chillerMode(  )
	Dim ra, sa, diff
	ra = (CDbl(ahu1MAa.value) + CDbl(ahu2MAa.value)) / 2
	sa = (CDbl(ahu1DA.value) + CDbl(ahu2DA.value)) / 2
	diff = CDbl(ra - sa)
	If diff > 5 Then
		If chillerStatus.value <> "ON" Then
			chillerStatus.value = "ON"
			chillerStatus.linecolor = RGB(0,255,0)
		End If
	Else 
		If chillerStatus.value <> "OFF" Then
			chillerStatus.value = "OFF"
			chillerStatus.linecolor = RGB(255,0,0)
		End If
	End If
End Function
Function StaticPressureEast(timeCheck )
	Dim spSp, minSpeed, maxSpeed
	minSpeed = "83.0"
	maxSpeed = "99.0"
	If timeCheck = 30 Or timeCheck = 0 Then
			If alphanum10.value > eastBuldingStatic.value And ahu1BlowerControl.value < maxSpeed Then
				speed1 = ahu1BlowerControl.value + 1
			ElseIf alphanum10.value < eastBuldingStatic.value And ahu1BlowerControl.value > minSpeed Then
				speed1 = ahu1BlowerControl.value  - 1
			Else
				speed1 = ahu1BlowerControl.value
			End If
	Else
		speed1 = ahu1BlowerControl.value
	End If
	changeControl ahu1BlowerMode, ahu1BlowerControl, speed1, "manual"
End Function

Function StaticPressureWest(timeCheck )
	Dim spSp, minSpeed, maxSpeed
	minSpeed = "83.0"
	maxSpeed = "99.0"
	If timeCheck = 30 Or timeCheck = 0 Then
			If alphanum100.value > alphanum21.value And ahu2BlowerControl.value < maxSpeed Then
				speed2 = ahu2BlowerControl.value + 1
			ElseIf alphanum100.value < alphanum21.value And ahu2BlowerControl.value > minSpeed Then
				speed2 = ahu2BlowerControl.value  - 1
			Else
				speed2 = ahu2BlowerControl.value
			End If
	Else
		speed2 = ahu2BlowerControl.value
	End If
	changeControl ahu2BlowerMode, ahu2BlowerControl, speed2, "manual"
End Function

' RH that puts air at return temperature tempF on dew point dpF.
Function rhForDewPoint(dpF, tempF)
	Dim wDp, wT
	wDp = satW(dpF)
	wT = satW(tempF)
	rhForDewPoint = 100 * (wDp / (0.621945 + wDp)) / (wT / (0.621945 + wT))
End Function
' Heat-side RH setpoint for one air handler, from its own return air temperature.
' A failed return sensor falls back to 70 F so it cannot command a wild setpoint.
Function humiditySp(raField, spField)
	Dim ra, n
	ra = 0
	If IsNumeric(raField.value) Then ra = CDbl(Abs(raField.value))
	If ra < 55 Or ra > 90 Then ra = 70
	n = Round(rhForDewPoint(RH_DEW_POINT, ra), 1)
	If IsNumeric(spField.value) Then
		If Abs(n - CDbl(spField.value)) < RH_MIN_CHANGE Then n = CDbl(spField.value)
	End If
	humiditySp = n
End Function

Function AlarmStatus(  )
 	Dim player
	Dim IsPlaying
	
	
	' hv4Alarm.value = 3 is normal, no alarm
	If hv4Alarm.value <> 3  And alarmSilence.value <> True Then
		Set player = CreateObject("WMPlayer.OCX")
		player.URL = "C:\Program Files\Honeywell\client\abstract\hv4-blower-alarm.mp3"
		player.Controls.play
		'MsgBox "HV4 is in alarm, blower is offline."
		Set player = Nothing
		alarmSilence.value = True
		Exit Function
	ElseIf ahu2Alarm.value <> 3 And alarmSilence.value <> True Then
		Set player = CreateObject("WMPlayer.OCX")
		player.URL = "C:\Program Files\Honeywell\client\abstract\ahu2-blower-alarm.mp3"
		player.Controls.play
		'MsgBox "AHU-2 is in alarm, blower is offline."
		Set player = Nothing
		alarmSilence.value = True
		Exit Function
	ElseIf ahu1Alarm.value <> 3 And alarmSilence.value <> True Then
		Set player = CreateObject("WMPlayer.OCX")
		player.URL = "C:\Program Files\Honeywell\client\abstract\ahu1-blower-alarm.mp3"
		player.Controls.play
		'MsgBox "AHU-1 is in alarm, blower is offline."
		Set player = Nothing
		alarmSilence.value = True
		Exit Function
	End If
End Function

Function dupControl( )
	Dim ahu2HtHi, ahu2HtLo, ahu2HtLoMode, ahu2HtHiMode, ahu1HtHi, ahu1HtLo, ahu1HtHiMode, ahu1HtLoMode

	ahu2HtHi = numPad(ahu2HtSpHi.value)
	ahu2HtLo = numPad(ahu2HtSpLo.value)
	ahu2HtHiMode = ahu2HtSpHiMode.value
	ahu2HtLoMode = ahu2HtSpLoMode.value

	ahu1HtHi = numPad(ahu1HtSpHi.value)
	ahu1HtLo = numPad(ahu1HtSpLo.value)
	ahu1HtHiMode = ahu1HtSpHiMode.value
	ahu1HtLoMode = ahu1HtSpLoMode.value

	' If ahu1 Heat Hi set point is in auto then put Ahu2 in auto
	If ahu1HtSpHiMode.value <> True And ahu2HtSpHiMode.value <> False Then
		ahu2HtSpHiMode.value = False
	End If
	' If ahu1 Heat Lo set point is in auto then put Ahu2 in auto
	If ahu1HtSpLoMode.value <> True And ahu2HtSpLoMode.value <> False Then
		ahu2HtSpLoMode.value = False
	End If
	' If ahu1 Heat Hi set point is in Manual then put Ahu2 in Manual
	If ahu1HtSpHiMode.value <> False And ahu2HtSpHiMode.value <> True Then
		ahu2HtSpHiMode.value = True
	End If
	' If ahu1 Heat Lo set point is in Manual then put Ahu2 in Manual
	If ahu1HtSpLoMode.value <> False And ahu2HtSpLoMode.value <> True Then
		ahu2HtSpLoMode.value = True
	End If
	' If ahu2 heat hi set pont doesn't match ahu1 then update it to match
	If ahu2HtHi <> ahu1HtHi And ahu2HtHiMode <> False Then
		ahu2HtSpHi.value = ahu1HtSpHi.value
	End If
	' If ahu2 heat lo set pont doesn't match ahu1 then update it to match
	If ahu2HtLo <> ahu1HtLo And ahu2HtLoMode <> False Then
		ahu2HtSpLo.value = ahu1HtSpLo.value
	End If
End Function

Function RoundToOneDecimal(number)
	RoundToOneDecimal = Int(number * 10 + 0.5) / 10
End Function

' Dew point (deg F) from dry-bulb (deg F) and RH (percent) via Magnus-Tetens.
Function calculateDP(T,H)
	Dim Tc, a, b, gamma, TdC
	a = 17.27
	b = 237.7
	If H < 1 Then H = 1
	Tc = (T - 32) * 5 / 9
	gamma = Log(H / 100) + (a * Tc) / (b + Tc)
	TdC = (b * gamma) / (a - gamma)
	calculateDP = RoundToOneDecimal((TdC * 1.8) + 32)
End Function

Function RoundUp(number)
	roundedValue = Int(number + 0.999999999)
	RoundUp = CStr(roundedValue) & ".0"
End Function

Function numPad(number)
	numPad = FormatNumber(number, 1)
End Function
' Discharge setpoint with return-RH reset.
' Returns lowSp when the average return RH is below 55%, otherwise highSp.
Function dischargeSp(highSp, lowSp)
	Dim avgRH
	avgRH = CDbl(ahu2RH.value)
	If avgRH < 55 Then
		dischargeSp = lowSp
	Else
		dischargeSp = highSp
	End If
End Function
' Moist-air enthalpy in Btu/lb dry air, from dry-bulb temp (deg F) and
' relative humidity (percent). ASHRAE IP correlations, sea-level pressure.
Function enthalpyIP(tempF, rhPercent)
	Dim Patm, tRankine, lnPws, Pws, Pw, W
	Patm = 14.696
	tRankine = tempF + 459.67
	lnPws = -1.0440397E4 / tRankine
	lnPws = lnPws - 1.1294650E1
	lnPws = lnPws - 2.7022355E-2 * tRankine
	lnPws = lnPws + 1.2890360E-5 * tRankine ^ 2
	lnPws = lnPws - 2.4780681E-9 * tRankine ^ 3
	lnPws = lnPws + 6.5459673E0 * Log(tRankine)
	Pws = Exp(lnPws)
	Pw = (rhPercent / 100) * Pws
	W = 0.621945 * Pw / (Patm - Pw)
	enthalpyIP = 0.240 * tempF + W * (1061 + 0.444 * tempF)
End Function
' Saturation humidity ratio (lb water / lb dry air) at a dry-bulb temp (deg F).
Function satW(tempF)
	Dim Patm, tRankine, lnPws, Pws
	Patm = 14.696
	tRankine = tempF + 459.67
	lnPws = -1.0440397E4 / tRankine
	lnPws = lnPws - 1.1294650E1
	lnPws = lnPws - 2.7022355E-2 * tRankine
	lnPws = lnPws + 1.2890360E-5 * tRankine ^ 2
	lnPws = lnPws - 2.4780681E-9 * tRankine ^ 3
	lnPws = lnPws + 6.5459673E0 * Log(tRankine)
	Pws = Exp(lnPws)
	satW = 0.621945 * Pws / (Patm - Pws)
End Function
' Leaving-air enthalpy (Btu/lb) across a coil. Wet (leaving ~91% RH) when the
' discharge temp is below the entering dew point (satW at discharge < Win);
' otherwise dry, so leaving humidity stays at the entering Win (sensible only).
Function leavingEnthalpy(daTemp, Win)
	If satW(daTemp) < Win Then
		leavingEnthalpy = enthalpyIP(daTemp, 91)
	Else
		leavingEnthalpy = 0.240 * daTemp + Win * (1061 + 0.444 * daTemp)
	End If
End Function
' Total airside heat load (Btu/hr), computed per air handler then summed.
' Each unit: entering enthalpy from its own HtgDsch temp + ahu2RH, leaving by
' its own discharge temp (wet/dry judged independently). Each AHU = 55,000 CFM.
Function calculateLoad()
	Dim s1, s2, da1, da2, t1, t2, rh
	Dim cfm1, cfm2, hIn1, hIn2, Win1, Win2, hOut1, hOut2, load1, load2

	' --- Read raw point values (text) ---
	s1  = ahu1BlowerSpeed.value
	s2  = ahu2BlowerSpeed.value
	da1 = ahu1DA.value
	da2 = ahu2DA.value
	t1  = ahu1MAa.value
	t2  = ahu2MAa.value
	rh  = ahu2RH.value

	' --- Bail out safely if any point is not a valid number ---
	If Not (IsNumeric(s1) And IsNumeric(s2) And IsNumeric(da1) And IsNumeric(da2) And IsNumeric(t1) And IsNumeric(t2) And IsNumeric(rh)) Then
		calculateLoad = 0
		Exit Function
	End If

	' --- Airflow per unit (55,000 CFM each at 100%) ---
	cfm1 = 51000 * (CDbl(s1) / 100)
	cfm2 = 51000 * (CDbl(s2) / 100)

	' --- AHU1: own entering enthalpy (HtgDsch1 + ahu2RH), own wet/dry ---
	hIn1 = enthalpyIP(CDbl(t1), CDbl(rh))
	Win1 = (hIn1 - 0.240 * CDbl(t1)) / (1061 + 0.444 * CDbl(t1))
	hOut1 = leavingEnthalpy(CDbl(da1), Win1)
	load1 = 4.5 * cfm1 * (hIn1 - hOut1)

	' --- AHU2: own entering enthalpy (HtgDsch2 + ahu2RH), own wet/dry ---
	hIn2 = enthalpyIP(CDbl(t2), CDbl(rh))
	Win2 = (hIn2 - 0.240 * CDbl(t2)) / (1061 + 0.444 * CDbl(t2))
	hOut2 = leavingEnthalpy(CDbl(da2), Win2)
	load2 = 4.5 * cfm2 * (hIn2 - hOut2)

	calculateLoad = Round(load1 + load2, 0)
End Function
' Cooling load as % of total (two-chiller, 500-ton) plant capacity.
' Derived from calculateLoad (actual leaving-air enthalpy and actual airflow).
' 500 tons = 6,000,000 Btu/hr, so % = load / 60000.
Function pctCapacity()
	pctCapacity = Round(calculateLoad() / 60000, 1)
End Function
' Mode + load descriptor for dataWindow, tiered by % of plant capacity.
Function coolingLabel()
	Dim pct
	pct = pctCapacity()
	If pct >= 65 Then
		coolingLabel = "Cooling - Extreme Load"
	ElseIf pct >= 55 Then
		coolingLabel = "Cooling - Heavy Load"
	ElseIf pct >= 40 Then
		coolingLabel = "Cooling - Normal Load"
	ElseIf pct >= 25 Then
		coolingLabel = "Cooling - Moderate Load"
	ElseIf pct >= 10 Then
		coolingLabel = "Cooling - Low Load"
	Else
		coolingLabel = "Cooling - Light Load"
	End If
End Function

' Function to change control settings\
' status is the override checkbox
' control is the name of the control
' sp is the setting to change to
' mode is what mode we want, auto or manual
Sub changeControl(status, control, sp, mode)
	Dim Setpoint
	Setpoint = numPad(sp)
	If mode = "manual" Then
		If status.value <> True Then
			status.value = True
			If control.value <> Setpoint Then
				control.value = Setpoint 
				control.linecolor = RGB(0,255,0)
			End If
		Else
			If control.value <> Setpoint Then
				control.value = Setpoint 
				control.linecolor = RGB(0,255,0)
			End If
		End If
	' If mode is "Auto", check to see if we are in "manual"
	' If we are in manual ,change to auto.
	Else 
		If status.value = True Then
			status.value = False
		End If
	End If
End Sub
' Cooling scenario A
Sub ScenarioA(raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp)
	changeControl ahu1RAdamperMode, ahu1RAdamper, raDamper1, "manual"
	changeControl ahu2RAdamperMode, ahu2RAdamper, raDamper2, "manual"
	changeControl ahu1OAdamperMode, ahu1OAdamper, oaDamper1, "manual"
	changeControl ahu2OAdamperMode, ahu2OAdamper, oaDamper2, "manual"
	If nosp = True Then
		changeControl ahu1BlowerMode, ahu1BlowerControl, blowerControl1, "manual"
		changeControl ahu2BlowerMode, ahu2BlowerControl, blowerControl2, "manual"
	End If
	changeControl hv4DamperMode, hv4MAdamper, hv4Damper, "manual"
	changeControl ahu1RhSpMode, ahu1RhSp, rhSp1, "manual"
	changeControl ahu2RhSpMode, ahu2RhSp, rhSp2, "manual"
	changeControl ahu1ClgSpMode, ahu1ClgSp, clgSp1, "manual"
	changeControl ahu2ClgSpMode, ahu2ClgSp, clgSp2, "manual"
	changeControl ahu1HtgSpMode, ahu1HtgSp, htgSp1, "manual"
	changeControl ahu2HtgSpMode, ahu2HtgSp, htgSp2, "manual"

End Sub
' Apply one cooling schedule row (replaces condA-condD and condF/H/J).
Sub applyCoolingRow(r)
	Dim hv4, sp
	If r(4) = -1 Then
		If outsideTemp.value > alphanum3.value Then
			hv4 = 50
		Else
			hv4 = 100
		End If
	Else
		hv4 = r(4)
	End If
	sp = dischargeSp(r(6), r(7))
	dataWindow.value = coolingLabel()
	ScenarioA r(1), r(1), r(2), r(2), r(3), r(3), hv4, r(5), r(5), sp, sp, sp, sp, True
End Sub
' Cooling schedule dispatch. Returns True if a row was applied. With the chiller
' OFF it always returns False, at any outside temp, so the caller holds mixed air.
' Row cols: lowBound, RAclosed, OAopen, fan, hv4 (-1 = condD rule:
' 50 if OAT>alphanum3 else 100), rhSp, dischHi, dischLo,
' inclLowEdge (True = temp >= lowBound, False = temp > lowBound).
Function dispatchCooling(oat)
	Dim clgSched(15), i, r, reached
	dispatchCooling = False
	If chillerStatus.value <> "ON" Then Exit Function
	If Not IsNumeric(oat) Then Exit Function
	oat = CDbl(oat)
	clgSched(0)  = Array(92, 40, 45, 98,  50, 55, 55, 55, True)
	clgSched(1)  = Array(91, 41, 46, 98,  50, 55, 55, 55, True)
	clgSched(2)  = Array(90, 42, 47, 98,  50, 55, 55, 55, True)
	clgSched(3)  = Array(89, 43, 48, 98,  50, 55, 55, 55, True)
	clgSched(4)  = Array(88, 44, 49, 98,  50, 55, 55, 55, True)
	clgSched(5)  = Array(87, 45, 50, 98,  50, 55, 55, 55, True)
	clgSched(6)  = Array(86, 44, 51, 98,  50, 55, 55, 55, True)
	clgSched(7)  = Array(85, 43, 52, 98,  50, 55, 55, 55, True)
	clgSched(8)  = Array(84, 42, 53, 98,  50, 55, 55, 55, True)
	clgSched(9)  = Array(83, 41, 54, 98,  50, 55, 55, 55, True)
	clgSched(10) = Array(80, 40, 55, 98,  50, 55, 55, 55, True)
	clgSched(11) = Array(72, 45, 55, 98,  -1, 55, 55, 55, False)
	clgSched(12) = Array(62, 50, 50, 98, 100, 55, 55, 53, False)
	clgSched(13) = Array(55, 45, 45, 98, 100, 55, 53, 50, False)
	clgSched(14) = Array(50, 40, 40, 98,  50, 50, 55, 50, False)
	clgSched(15) = Array(45, 40, 40, 95,  50, 50, 55, 50, True)
	For i = 0 To UBound(clgSched)
		r = clgSched(i)
		If r(8) Then
			reached = (oat >= r(0))
		Else
			reached = (oat > r(0))
		End If
		If reached Then
			applyCoolingRow r
			dispatchCooling = True
			Exit Function
		End If
	Next
End Function
Function mixWaitDone(lastMove)
	Dim elapsed
	If IsEmpty(lastMove) Then
		mixWaitDone = True
		Exit Function
	End If
	elapsed = Timer - lastMove
	If elapsed < 0 Then elapsed = elapsed + 86400   ' midnight rollover
	mixWaitDone = (elapsed >= MIX_WAIT_SEC)
End Function
' Heat side mixed air target for this outside temp.
Function mixHeatTarget(oat)
	If oat < MIX_COLD_BELOW Then
		mixHeatTarget = MIX_TARGET_HEAT_COLD
	Else
		mixHeatTarget = MIX_TARGET_HEAT
	End If
End Function
' Next outside damper position: one step only, never a jump.
Function mixNextOa(oa, ma, oat)
	Dim closeStep, openStep, n, target
	target = mixHeatTarget(oat)
	If ma < MIX_LOW_MA Then closeStep = MIX_STEP_FAST Else closeStep = MIX_STEP
	If oat <= MIX_COLD_OAT Then openStep = MIX_STEP_SLOW Else openStep = MIX_STEP

	If oa > MIX_OA_MAX Then                 ' arrived above the ceiling: walk down
		n = oa - closeStep
		If n < MIX_OA_MAX Then n = MIX_OA_MAX
	ElseIf oa < MIX_OA_MIN Then             ' arrived below the floor: walk up
		n = oa + openStep
		If n > MIX_OA_MIN Then n = MIX_OA_MIN
	Else
		n = oa
		If ma > target + MIX_DEADBAND Then
			n = oa + openStep
		ElseIf ma < target - MIX_DEADBAND Then
			n = oa - closeStep
		End If
		If n > MIX_OA_MAX Then n = MIX_OA_MAX
		If n < MIX_OA_MIN Then n = MIX_OA_MIN
	End If
	mixNextOa = n
End Function
' Return damper follows outside air (capped), limited to one step per pass.
Function mixNextRa(nextOa, ra)
	Dim target, n
	target = nextOa
	If target > MIX_RA_MAX Then target = MIX_RA_MAX
	n = target
	If n > ra + MIX_STEP_FAST Then n = ra + MIX_STEP_FAST
	If n < ra - MIX_STEP_FAST Then n = ra - MIX_STEP_FAST
	mixNextRa = n
End Function
Sub mixAirControl(maField, oaMode, oaCtl, raMode, raCtl, lastMove)
	Dim oa, ra, nextOa, nextRa
	If Not (IsNumeric(maField.value) And IsNumeric(oaCtl.value) And IsNumeric(raCtl.value) And IsNumeric(outsideTemp.value)) Then Exit Sub
	If Not mixWaitDone(lastMove) Then Exit Sub
	oa = CDbl(oaCtl.value)
	ra = CDbl(raCtl.value)
	nextOa = mixNextOa(oa, CDbl(maField.value), CDbl(outsideTemp.value))
	nextRa = mixNextRa(nextOa, ra)
	changeControl oaMode, oaCtl, nextOa, "manual"
	changeControl raMode, raCtl, nextRa, "manual"
	If nextOa <> oa Or nextRa <> ra Then lastMove = Timer
End Sub
' Heat side: same as ScenarioA, but mixed air control owns the dampers.
Sub ScenarioHeat(raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp)
	mixAirControl ahu1MAa, ahu1OAdamperMode, ahu1OAdamper, ahu1RAdamperMode, ahu1RAdamper, lastMixMove1
	mixAirControl ahu2MAa, ahu2OAdamperMode, ahu2OAdamper, ahu2RAdamperMode, ahu2RAdamper, lastMixMove2
	If nosp = True Then
		changeControl ahu1BlowerMode, ahu1BlowerControl, blowerControl1, "manual"
		changeControl ahu2BlowerMode, ahu2BlowerControl, blowerControl2, "manual"
	End If
	changeControl hv4DamperMode, hv4MAdamper, hv4Damper, "manual"
	changeControl ahu1RhSpMode, ahu1RhSp, rhSp1, "manual"
	changeControl ahu2RhSpMode, ahu2RhSp, rhSp2, "manual"
	changeControl ahu1ClgSpMode, ahu1ClgSp, clgSp1, "manual"
	changeControl ahu2ClgSpMode, ahu2ClgSp, clgSp2, "manual"
	changeControl ahu1HtgSpMode, ahu1HtgSp, htgSp1, "manual"
	changeControl ahu2HtgSpMode, ahu2HtgSp, htgSp2, "manual"
End Sub
' Free cooling: next damper position. Steps toward the limits while mixed air is
' above target, back off if it is below target, never a jump.
Function mixFreeNext(pos, ma, lo, hi)
	Dim n
	n = pos
	If pos > hi Then
		n = pos - MIX_STEP
		If n < hi Then n = hi
	ElseIf pos < lo Then
		n = pos + MIX_STEP
		If n > lo Then n = lo
	ElseIf ma > MIX_TARGET_FREE + MIX_DEADBAND Then
		n = pos + MIX_STEP
		If n > hi Then n = hi
	ElseIf ma < MIX_TARGET_FREE - MIX_DEADBAND Then
		n = pos - MIX_STEP
		If n < lo Then n = lo
	End If
	mixFreeNext = n
End Function
' True when outside air is not cooling: mixed air is not enough below return air.
' A failed return sensor counts as 70 F, the same as in humiditySp.
Function mixTooHot(ma, raTempField)
	Dim raTemp
	raTemp = 0
	If IsNumeric(raTempField.value) Then raTemp = CDbl(Abs(raTempField.value))
	If raTemp < 55 Or raTemp > 90 Then raTemp = 70
	mixTooHot = (ma > raTemp - MIX_HOT_MARGIN)
End Function
' Free cooling: chase the mixed air target. Outside opens and return closes (% closed)
' together; raMax is the most the return may close at this outside temperature.
' If outside air is not cooling both limits drop; dampers already past them walk back.
Sub mixFreeControl(maField, raTempField, oaMode, oaCtl, raMode, raCtl, raMax, lastMove)
	Dim oa, ra, ma, oaLimit, raLimit, nextOa, nextRa
	If Not (IsNumeric(maField.value) And IsNumeric(oaCtl.value) And IsNumeric(raCtl.value)) Then Exit Sub
	If Not mixWaitDone(lastMove) Then Exit Sub
	oa = CDbl(oaCtl.value)
	ra = CDbl(raCtl.value)
	ma = CDbl(maField.value)
	oaLimit = MIX_FREE_OA_MAX
	raLimit = raMax
	If mixTooHot(ma, raTempField) Then
		oaLimit = MIX_HOT_OA_MAX
		raLimit = MIX_HOT_RA_MAX
	End If
	nextOa = mixFreeNext(oa, ma, MIX_OA_MIN, oaLimit)
	nextRa = mixFreeNext(ra, ma, MIX_FREE_RA_MIN, raLimit)
	changeControl oaMode, oaCtl, nextOa, "manual"
	changeControl raMode, raCtl, nextRa, "manual"
	If nextOa <> oa Or nextRa <> ra Then lastMove = Timer
End Sub
' Free cooling: same as ScenarioA, but mixed air control owns the dampers.
' raDamper1/raDamper2 are the return damper closing limits from condE/condG.
Sub ScenarioFree(raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp)
	mixFreeControl ahu1MAa, ahu1RAtemp, ahu1OAdamperMode, ahu1OAdamper, ahu1RAdamperMode, ahu1RAdamper, raDamper1, lastMixMove1
	mixFreeControl ahu2MAa, ahu2RAtemp, ahu2OAdamperMode, ahu2OAdamper, ahu2RAdamperMode, ahu2RAdamper, raDamper2, lastMixMove2
	If nosp = True Then
		changeControl ahu1BlowerMode, ahu1BlowerControl, blowerControl1, "manual"
		changeControl ahu2BlowerMode, ahu2BlowerControl, blowerControl2, "manual"
	End If
	changeControl hv4DamperMode, hv4MAdamper, hv4Damper, "manual"
	changeControl ahu1RhSpMode, ahu1RhSp, rhSp1, "manual"
	changeControl ahu2RhSpMode, ahu2RhSp, rhSp2, "manual"
	changeControl ahu1ClgSpMode, ahu1ClgSp, clgSp1, "manual"
	changeControl ahu2ClgSpMode, ahu2ClgSp, clgSp2, "manual"
	changeControl ahu1HtgSpMode, ahu1HtgSp, htgSp1, "manual"
	changeControl ahu2HtgSpMode, ahu2HtgSp, htgSp2, "manual"
End Sub
Function condE ( )
				dataWindow.value = "Free Cooling Mode"
				raDamper1 = 95
				raDamper2 = 95
				oaDamper1 = 100
				oaDamper2 = 100
				blowerControl1 = 82
				blowerControl2 = 82
				hv4Damper = 40
				rhSp1 = 35
				rhSp2 = 35
				clgSp1 = 55
				clgSp2 = 55
				htgSp1 = 55
				htgSp2 = 55
				nosp = True
				ScenarioFree raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function
Function condG ( )
				dataWindow.value = "Free Cooling Mode"
				raDamper1 = 85
				raDamper2 = 85
				oaDamper1 = 100
				oaDamper2 = 100
				blowerControl1 = 82
				blowerControl2 = 82
				hv4Damper = 40
				rhSp1 = 35
				rhSp2 = 35
				clgSp1 = 55
				clgSp2 = 55
				htgSp1 = 55
				htgSp2 = 55
				nosp = True
				ScenarioFree raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function
' 45 to 50 F outside with the chiller off: free cooling now starts above 50 F,
' so this band runs the heat side (condK + mixed air damper control).
Function condI ( )
	dataWindow.value = "Normal Heating Mode"
	Call condK()
End Function
Function condK ( )
				raDamper1 = 50
				raDamper2 = 50
				oaDamper1 = 100
				oaDamper2 = 100
				If spMaintain.value = True Then
					Call StaticPressureEast(currentMinutes)
					Call StaticPressureWest(currentMinutes)
					nosp = False
				Else
					nosp = True
				End If
				blowerControl1 = 88
				blowerControl2 = 88
				hv4Damper = 50
				rhSp1 = humiditySp(ahu1RAtemp, ahu1RhSp)
				rhSp2 = humiditySp(ahu2RAtemp, ahu2RhSp)
				clgSp1 = 58
				clgSp2 = 58
				htgSp1 = 58
				htgSp2 = 58
				ScenarioHeat raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function
Function condL ( )
				raDamper1 = 50
				raDamper2 = 50
				oaDamper1 = 70
				oaDamper2 = 70
				If spMaintain.value = True Then
					Call StaticPressureEast(currentMinutes)
					Call StaticPressureWest(currentMinutes)
					nosp = False
				Else
					nosp = True
				End If
				blowerControl1 = 88
				blowerControl2 = 88
				hv4Damper = 50
				rhSp1 = humiditySp(ahu1RAtemp, ahu1RhSp)
				rhSp2 = humiditySp(ahu2RAtemp, ahu2RhSp)
				clgSp1 = 58
				clgSp2 = 58
				htgSp1 = 58
				htgSp2 = 58
				ScenarioHeat raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function
Function condM ( )
				raDamper1 = 50
				raDamper2 = 50
				oaDamper1 = 65
				oaDamper2 = 65
				If spMaintain.value = True Then
					Call StaticPressureEast(currentMinutes)
					Call StaticPressureWest(currentMinutes)
					nosp = False
				Else
					nosp = True
				End If
				blowerControl1 = 88
				blowerControl2 = 88
				hv4Damper = 50
				rhSp1 = humiditySp(ahu1RAtemp, ahu1RhSp)
				rhSp2 = humiditySp(ahu2RAtemp, ahu2RhSp)
				clgSp1 = 58
				clgSp2 = 58
				htgSp1 = 58
				htgSp2 = 58
				ScenarioHeat raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function
Function condN ( )
				raDamper1 = 50
				raDamper2 = 50
				oaDamper1 = 60
				oaDamper2 = 60
				If spMaintain.value = True Then
					Call StaticPressureEast(currentMinutes)
					Call StaticPressureWest(currentMinutes)
					nosp = False
				Else
					nosp = True
				End If
				blowerControl1 = 88
				blowerControl2 = 88
				hv4Damper = 50
				rhSp1 = humiditySp(ahu1RAtemp, ahu1RhSp)
				rhSp2 = humiditySp(ahu2RAtemp, ahu2RhSp)
				clgSp1 = 60
				clgSp2 = 60
				htgSp1 = 60
				htgSp2 = 60
				ScenarioHeat raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function
Function condO ( )
				raDamper1 = 50
				raDamper2 = 50
				oaDamper1 = 55
				oaDamper2 = 55
				If spMaintain.value = True Then
					Call StaticPressureEast(currentMinutes)
					Call StaticPressureWest(currentMinutes)
					nosp = False
				Else
					nosp = True
				End If
				blowerControl1 = 88
				blowerControl2 = 88
				hv4Damper = 50
				rhSp1 = humiditySp(ahu1RAtemp, ahu1RhSp)
				rhSp2 = humiditySp(ahu2RAtemp, ahu2RhSp)
				clgSp1 = 60
				clgSp2 = 60
				htgSp1 = 60
				htgSp2 = 60
				ScenarioHeat raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function
Function condP ( )
				raDamper1 = 50
				raDamper2 = 50
				oaDamper1 = 50
				oaDamper2 = 50
				If spMaintain.value = True Then
					Call StaticPressureEast(currentMinutes)
					Call StaticPressureWest(currentMinutes)
					nosp = False
				Else
					nosp = True
				End If
				blowerControl1 = 88
				blowerControl2 = 88
				hv4Damper = 50
				rhSp1 = humiditySp(ahu1RAtemp, ahu1RhSp)
				rhSp2 = humiditySp(ahu2RAtemp, ahu2RhSp)
				clgSp1 = 60
				clgSp2 = 60
				htgSp1 = 60
				htgSp2 = 60
				ScenarioHeat raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function
Function condQ ( )
				raDamper1 = 45
				raDamper2 =45
				oaDamper1 = 45
				oaDamper2 = 45
				If spMaintain.value = True Then
					Call StaticPressureEast(currentMinutes)
					Call StaticPressureWest(currentMinutes)
					nosp = False
				Else
					nosp = True
				End If
				blowerControl1 = 88
				blowerControl2 = 88
				hv4Damper = 50
				rhSp1 = humiditySp(ahu1RAtemp, ahu1RhSp)
				rhSp2 = humiditySp(ahu2RAtemp, ahu2RhSp)
				clgSp1 = 60
				clgSp2 = 60
				htgSp1 = 60
				htgSp2 = 60
				ScenarioHeat raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function
Function condR ( )
				raDamper1 = 45
				raDamper2 = 45
				oaDamper1 = 45
				oaDamper2 = 45
				If spMaintain.value = True Then
					Call StaticPressureEast(currentMinutes)
					Call StaticPressureWest(currentMinutes)
					nosp = False
				Else
					nosp = True
				End If
				blowerControl1 = 88
				blowerControl2 = 88
				hv4Damper = 50
				rhSp1 = humiditySp(ahu1RAtemp, ahu1RhSp)
				rhSp2 = humiditySp(ahu2RAtemp, ahu2RhSp)
				clgSp1 = 60
				clgSp2 = 60
				htgSp1 = 60
				htgSp2 = 60
				ScenarioHeat raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function
Function condS ( )
				raDamper1 = 45
				raDamper2 = 45
				oaDamper1 = 45
				oaDamper2 = 45
				If spMaintain.value = True Then
					Call StaticPressureEast(currentMinutes)
					Call StaticPressureWest(currentMinutes)
					nosp = False
				Else
					nosp = True
				End If
				blowerControl1 = 88
				blowerControl2 = 88
				hv4Damper = 50
				rhSp1 = humiditySp(ahu1RAtemp, ahu1RhSp)
				rhSp2 = humiditySp(ahu2RAtemp, ahu2RhSp)
				clgSp1 = 60
				clgSp2 = 60
				htgSp1 = 60
				htgSp2 = 60
				ScenarioHeat raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function
Function condT ( )
			raDamper1 = 45
			raDamper2 = 45
			oaDamper1 = 45
			oaDamper2 = 45
				If spMaintain.value = True Then
					Call StaticPressureEast(currentMinutes)
					Call StaticPressureWest(currentMinutes)
					nosp = False
				Else
					nosp = True
				End If
			blowerControl1 = 88
			blowerControl2 = 88
			hv4Damper = 50
			rhSp1 = humiditySp(ahu1RAtemp, ahu1RhSp)
			rhSp2 = humiditySp(ahu2RAtemp, ahu2RhSp)
			clgSp1 = 60
			clgSp2 = 60
			htgSp1 = 60
			htgSp2 = 60
			nosp = True
			ScenarioHeat raDamper1,raDamper2,oaDamper1,oaDamper2,blowerControl1,blowerControl2,hv4Damper,rhSp1,rhSp2,clgSp1,clgSp2,htgSp1,htgSp2,nosp
End Function