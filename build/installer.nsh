; 只把 PolyRead 加進檔案總管的「開啟檔案」清單，不更改使用者的預設程式
!macro polyExt EXT
  WriteRegStr SHCTX "Software\Classes\.${EXT}\OpenWithProgids" "PolyRead.Document" ""
!macroend
!macro polyUnExt EXT
  DeleteRegValue SHCTX "Software\Classes\.${EXT}\OpenWithProgids" "PolyRead.Document"
!macroend
!macro customInstall
  WriteRegStr SHCTX "Software\Classes\PolyRead.Document" "" "PolyRead 文件"
  WriteRegStr SHCTX "Software\Classes\PolyRead.Document" "FriendlyTypeName" "PolyRead 文件"
  WriteRegStr SHCTX "Software\Classes\PolyRead.Document\Application" "ApplicationName" "PolyRead"
  WriteRegStr SHCTX "Software\Classes\PolyRead.Document\DefaultIcon" "" "$INSTDIR\${APP_EXECUTABLE_FILENAME},0"
  WriteRegStr SHCTX "Software\Classes\PolyRead.Document\shell\open\command" "" '"$INSTDIR\${APP_EXECUTABLE_FILENAME}" "%1"'
  !insertmacro polyExt "pdf"
  !insertmacro polyExt "docx"
  !insertmacro polyExt "doc"
  !insertmacro polyExt "xlsx"
  !insertmacro polyExt "xls"
  !insertmacro polyExt "pptx"
  !insertmacro polyExt "ppt"
!macroend
!macro customUnInstall
  !insertmacro polyUnExt "pdf"
  !insertmacro polyUnExt "docx"
  !insertmacro polyUnExt "doc"
  !insertmacro polyUnExt "xlsx"
  !insertmacro polyUnExt "xls"
  !insertmacro polyUnExt "pptx"
  !insertmacro polyUnExt "ppt"
  DeleteRegKey SHCTX "Software\Classes\PolyRead.Document"
!macroend
