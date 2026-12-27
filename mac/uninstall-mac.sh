#!/bin/bash
for D in "$HOME/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons" \
         "$HOME/Library/Containers/com.kingsoft.wpsoffice.mac.global/Data/.kingsoft/wps/jsaddons" \
         "$HOME/Library/Application Support/Kingsoft/wps/jsaddons"; do
  rm -rf "$D"/WenShu_*/  # 所有版本目录一并清
  [ -f "$D/publish.xml" ] && python3 - "$D/publish.xml" <<'PY'
import sys,re
p=sys.argv[1]; s=open(p).read()
open(p,'w').write(re.sub(r'<jsplugin name="WenShu"[^>]*/>\n?','',s))
PY
done
echo "已卸载。完全退出 WPS（⌘Q）后重开生效。"
