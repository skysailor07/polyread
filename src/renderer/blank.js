import { JSZip } from './zip.js';

const X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relsXml = (list) => `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, t, target]) => `<Relationship Id="${id}" Type="${R}/${t}" Target="${target}"/>`).join('')}</Relationships>`;
const types = (over, def = '') => `${X}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${def}${over.map(([p, t]) => `<Override PartName="/${p}" ContentType="application/vnd.openxmlformats-officedocument.${t}+xml"/>`).join('')}</Types>`;
const gen = (z) => z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

const theme = `${X}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F3044"/></a:dk2><a:lt2><a:srgbClr val="E9ECEF"/></a:lt2><a:accent1><a:srgbClr val="2F5BD0"/></a:accent1><a:accent2><a:srgbClr val="C2541B"/></a:accent2><a:accent3><a:srgbClr val="1D7A46"/></a:accent3><a:accent4><a:srgbClr val="D9A400"/></a:accent4><a:accent5><a:srgbClr val="00838F"/></a:accent5><a:accent6><a:srgbClr val="7A3E9D"/></a:accent6><a:hlink><a:srgbClr val="1A56C4"/></a:hlink><a:folHlink><a:srgbClr val="7A3E9D"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft JhengHei"/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft JhengHei"/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${[6350, 12700, 19050].map((w) => `<a:ln w="${w}"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>`).join('')}</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

/** Adds every part of a Word document around the given body XML. */
export function docxParts(z, body, extraRels = '') {
  const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const head = (n, sz) => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="${360 - n * 60}" w:after="80"/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${sz}"/></w:rPr></w:style>`;
  z.file('[Content_Types].xml', types([['word/document.xml', 'wordprocessingml.document.main'], ['word/styles.xml', 'wordprocessingml.styles'], ['word/theme/theme1.xml', 'theme']], '<Default Extension="jpg" ContentType="image/jpeg"/>'));
  z.file('_rels/.rels', relsXml([['rId1', 'officeDocument', 'word/document.xml']]));
  z.file('word/_rels/document.xml.rels', relsXml([['rId1', 'styles', 'styles.xml'], ['rId2', 'theme', 'theme/theme1.xml']]).replace('</Relationships>', `${extraRels}</Relationships>`));
  z.file('word/theme/theme1.xml', theme);
  z.file('word/styles.xml', `${X}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft JhengHei" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:eastAsia="zh-TW"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="160"/></w:pPr><w:rPr><w:sz w:val="52"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:rPr><w:color w:val="595959"/><w:sz w:val="28"/></w:rPr></w:style>${head(1, 36)}${head(2, 30)}${head(3, 26)}<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`);
  z.file('word/document.xml', `${X}<w:document ${NS} xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>${body}</w:body></w:document>`);
}
export function newDocx() {
  const z = new JSZip();
  docxParts(z, '<w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="850" w:footer="850" w:gutter="0"/></w:sectPr>');
  return gen(z);
}

export function newXlsx() {
  const z = new JSZip(), NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  z.file('[Content_Types].xml', types([['xl/workbook.xml', 'spreadsheetml.sheet.main'], ['xl/worksheets/sheet1.xml', 'spreadsheetml.worksheet'], ['xl/styles.xml', 'spreadsheetml.styles'], ['xl/theme/theme1.xml', 'theme']]));
  z.file('_rels/.rels', relsXml([['rId1', 'officeDocument', 'xl/workbook.xml']]));
  z.file('xl/_rels/workbook.xml.rels', relsXml([['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'styles', 'styles.xml'], ['rId3', 'theme', 'theme/theme1.xml']]));
  z.file('xl/theme/theme1.xml', theme);
  z.file('xl/workbook.xml', `${X}<workbook ${NS} xmlns:r="${R}"><sheets><sheet name="工作表1" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  z.file('xl/worksheets/sheet1.xml', `${X}<worksheet ${NS}><sheetData/></worksheet>`);
  z.file('xl/styles.xml', `${X}<styleSheet ${NS}><fonts count="1"><font><sz val="12"/><color theme="1"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  return gen(z);
}

export function newPptx() {
  const z = new JSZip();
  const NS = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${R}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
  const tree = (s) => `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${s}</p:spTree>`;
  const sp = (id, name, ph, box, text, body = '<a:bodyPr/>') => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr>${box ? `<a:xfrm><a:off x="${box[0]}" y="${box[1]}"/><a:ext cx="${box[2]}" cy="${box[3]}"/></a:xfrm>` : ''}</p:spPr><p:txBody>${body}<a:lstStyle/>${text ? `<a:p><a:r><a:rPr lang="zh-TW"/><a:t>${text}</a:t></a:r></a:p>` : '<a:p><a:endParaRPr lang="zh-TW"/></a:p>'}</p:txBody></p:sp>`;
  const lvl = (n, sz, mar) => `<a:lvl${n}pPr marL="${mar}" indent="-285750" algn="l"><a:spcBef><a:spcPts val="800"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/><a:defRPr sz="${sz}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:defRPr></a:lvl${n}pPr>`;
  const layout = (type, name, s) => `${X}<p:sldLayout ${NS} type="${type}"><p:cSld name="${name}">${tree(s)}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
  z.file('[Content_Types].xml', types([['ppt/presentation.xml', 'presentationml.presentation.main'], ['ppt/slideMasters/slideMaster1.xml', 'presentationml.slideMaster'], ['ppt/slideLayouts/slideLayout1.xml', 'presentationml.slideLayout'], ['ppt/slideLayouts/slideLayout2.xml', 'presentationml.slideLayout'], ['ppt/slides/slide1.xml', 'presentationml.slide'], ['ppt/theme/theme1.xml', 'theme']]));
  z.file('_rels/.rels', relsXml([['rId1', 'officeDocument', 'ppt/presentation.xml']]));
  z.file('ppt/presentation.xml', `${X}<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  z.file('ppt/_rels/presentation.xml.rels', relsXml([['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'], ['rId2', 'slide', 'slides/slide1.xml'], ['rId3', 'theme', 'theme/theme1.xml']]));
  z.file('ppt/theme/theme1.xml', theme);
  z.file('ppt/slideMasters/slideMaster1.xml', `${X}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>${tree(sp(2, '標題', 'type="title"', [838200, 365125, 10515600, 1325563], '按一下以編輯標題', '<a:bodyPr anchor="ctr"><a:normAutofit/></a:bodyPr>') + sp(3, '內文', 'type="body" idx="1"', [838200, 1825625, 10515600, 4351338], '按一下以編輯文字', '<a:bodyPr><a:normAutofit/></a:bodyPr>'))}</p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:buNone/><a:defRPr sz="4000" b="1"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/></a:defRPr></a:lvl1pPr></p:titleStyle><p:bodyStyle>${lvl(1, 2400, 285750)}${lvl(2, 2000, 742950)}${lvl(3, 1800, 1200150)}</p:bodyStyle><p:otherStyle/></p:txStyles></p:sldMaster>`);
  z.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', relsXml([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'slideLayout', '../slideLayouts/slideLayout2.xml'], ['rId3', 'theme', '../theme/theme1.xml']]));
  z.file('ppt/slideLayouts/slideLayout1.xml', layout('title', '標題投影片', sp(2, '標題', 'type="ctrTitle"', [1524000, 1700000, 9144000, 1800000], '按一下以編輯標題', '<a:bodyPr anchor="b"/>').replace('<a:lstStyle/>', '<a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="5400"/></a:lvl1pPr></a:lstStyle>') + sp(3, '副標題', 'type="subTitle" idx="1"', [1524000, 3650000, 9144000, 1200000], '按一下以編輯副標題').replace('<a:lstStyle/>', '<a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/><a:defRPr sz="2400"/></a:lvl1pPr></a:lstStyle>')));
  z.file('ppt/slideLayouts/slideLayout2.xml', layout('obj', '標題及內容', sp(2, '標題', 'type="title"', null, '按一下以編輯標題') + sp(3, '內容', 'idx="1"', null, '按一下以編輯文字')));
  for (const n of [1, 2]) z.file(`ppt/slideLayouts/_rels/slideLayout${n}.xml.rels`, relsXml([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]));
  z.file('ppt/slides/slide1.xml', `${X}<p:sld ${NS}><p:cSld>${tree(sp(2, '標題 1', 'type="ctrTitle"', null, '') + sp(3, '副標題 2', 'type="subTitle" idx="1"', null, ''))}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  z.file('ppt/slides/_rels/slide1.xml.rels', relsXml([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]));
  return gen(z);
}
