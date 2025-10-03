if application.version = "EXP2005.1_060615.00 2005.1" then
	application.gui.ProcessCommand 34083'"Circuit Move & Copy"
else
	application.gui.activemode = 4
	application.gui.ProcessCommand 59628'&Select By Area
end if
