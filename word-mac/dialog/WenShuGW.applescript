-- 文枢公文排版助手 — Word Mac VBA 调用原生对话框的桥
-- 安装位置：~/Library/Application Scripts/com.microsoft.Word/WenShuGW.applescript
-- Word 沙盒内 MacScript 无法 do shell script，必须经 AppleScriptTask 调用本文件。
-- 参数：mode & tab & base64(输入文本)；返回对话框 stdout + "__GWEXIT__<退出码>" 标记行。
-- 退出码：0 成功，2 用户取消，9 对话框程序未安装（GW_MISSING）。
on gwRun(paramString)
	set AppleScript's text item delimiters to tab
	set parts to text items of paramString
	set mode to item 1 of parts
	set b64 to ""
	if (count of parts) > 1 then set b64 to item 2 of parts
	set AppleScript's text item delimiters to ""
	set bin to (POSIX path of (path to home folder)) & "Library/Application Support/WenShuGW/WenShuDialog"
	try
		do shell script "test -x " & quoted form of bin
	on error
		return "GW_MISSING"
	end try
	if mode is "pdf2png" then
		set cmd to "printf %s " & quoted form of b64 & " | /usr/bin/base64 -D > /tmp/wenshu-args.txt; IFS=$(printf '\\t') read -r pdf out < /tmp/wenshu-args.txt; " & quoted form of bin & " pdf2png \"$pdf\" \"$out\"; ec=$?; rm -f \"$pdf\" /tmp/wenshu-args.txt; echo __GWEXIT__$ec"
	else
		set cmd to "printf %s " & quoted form of b64 & " | /usr/bin/base64 -D | " & quoted form of bin & " " & mode & "; echo __GWEXIT__$?"
	end if
	set r to do shell script cmd
	return r
end gwRun
