/* Excel practice — ribbon (all tabs) */
"use strict";
const T=(t,k,d)=>[t,k||'',d||''].join('|');
const notHere=(what,why)=>()=>toast(`<b>${what}</b> — ${why}`);
let RB={};
function I(id,icon,label,tip,o){return Object.assign({id,icon,label,tip},o||{});}

const TABS={
 Home:[
  {name:'Clipboard',layout:[{big:I('hPaste','📋','Paste',T('Paste','Ctrl+V','Paste what you copied. Click ▾ for Paste Values, Transpose and more.'),{act:()=>paste('all'),menu:pasteMenuItems})},
    {stack:[I('hCut','✂','Cut',T('Cut','Ctrl+X','Remove the selection and put it on the clipboard so you can move it.'),{act:cutSel}),I('hCopy','⧉','Copy',T('Copy','Ctrl+C','Copy the selection so you can paste it somewhere else.'),{act:copySel}),I('hPaint','🖌','Format Painter',T('Format Painter','','Copy the look of one cell (colours, borders, number format) and “paint” it onto other cells.'),{act:startPainter,on:()=>!!S.painter})]}]},
  {name:'Font',layout:[{rows:[[{html:'<select class="rsel" id="hFontF" style="width:118px" data-tip="Font||Choose a typeface."><option value="">Calibri</option><option>Arial</option><option>Times New Roman</option><option>Georgia</option><option>Consolas</option></select>'},{html:'<select class="rsel" id="hFontS" style="width:48px" data-tip="Font Size||Make the text bigger or smaller.">'+[9,10,11,12,13,14,16,18,20,24,28].map(s=>`<option>${s}</option>`).join('')+'</select>'},I('hGrow','A⁺','',T('Increase Font Size','','Make the text a bit bigger.'),{act:()=>growFont(1)}),I('hShrink','A⁻','',T('Decrease Font Size','','Make the text a bit smaller.'),{act:()=>growFont(-1)})],
    [I('hBold','<b>B</b>','',T('Bold','Ctrl+B','Make the text bold.'),{act:()=>toggleProp('b'),on:()=>!!activeCell().b}),I('hItal','<i style="font-family:Georgia">I</i>','',T('Italic','Ctrl+I','Italicise the text.'),{act:()=>toggleProp('i'),on:()=>!!activeCell().i}),I('hUnd','<u>U</u>','',T('Underline','Ctrl+U','Underline the text.'),{act:()=>toggleProp('u'),on:()=>!!activeCell().u}),
     I('hBorder','⊞','▾',T('Borders','','Add lines around cells — including the accounting double-underline for totals.'),{menu:BORDER_ITEMS}),
     I('hFill','🪣','▾',T('Fill Color','','Colour the background of the cells.'),{act:()=>forSel(c=>{c.fill=S.fillColor;}),menu:()=>palette(true)}),
     I('hFontC','<b style="font-family:Georgia;border-bottom:3px solid #c00000">A</b>','▾',T('Font Color','','Change the colour of the text.'),{act:()=>forSel(c=>{c.color=S.fontColor;}),menu:()=>palette(false)})]]}]},
  {name:'Alignment',layout:[{rows:[[I('hL','⫷','',T('Align Left','','Line text up on the left.'),{act:()=>setAlign('left'),on:()=>activeCell().align==='left'}),I('hC','☰','',T('Center','','Centre the text.'),{act:()=>setAlign('center'),on:()=>activeCell().align==='center'}),I('hR','⫸','',T('Align Right','','Line text up on the right.'),{act:()=>setAlign('right'),on:()=>activeCell().align==='right'})],
    [I('hWrap','↵','Wrap Text',T('Wrap Text','','Show long text on several lines inside the cell.'),{act:toggleWrap,on:()=>!!activeCell().wrap}),I('hMerge','⇔','Merge & Center',T('Merge & Center','','Join the selected cells into one big cell and centre the text — often used for titles.'),{act:()=>mergeCells(true),menu:()=>[{label:'Merge & Center',act:()=>mergeCells(true)},{label:'Merge Across',act:()=>mergeCells(false,true)},{label:'Merge Cells',act:()=>mergeCells(false)},{label:'Unmerge Cells',act:unmerge}]})]]}]},
  {name:'Number',layout:[{rows:[[{html:'<select class="rsel" id="hFmt" style="width:136px" data-tip="Number Format||Choose how numbers look: money, %, dates…"><option value="general">General</option><option value="number">Number</option><option value="currency">Currency</option><option value="accounting">Accounting</option><option value="date">Short Date</option><option value="percent">Percentage</option><option value="text">Text</option></select>'}],
    [I('hAcct','<b>RM</b>','▾',T('Accounting Number Format','','Money format used in financial statements: RM lined up, negatives in brackets, zero as a dash.'),{act:()=>setFmt('accounting'),menu:()=>[{label:'RM Accounting',act:()=>setFmt('accounting')},{label:'RM Currency',act:()=>setFmt('currency')},{label:'No symbol (Comma Style)',act:()=>setFmt('accounting',{sym:false})},'-',{label:'More Number Formats…',act:formatCellsDlg}]}),
     I('hPct','%','',T('Percent Style','Ctrl+Shift+%','Show as a percentage: 0.24 → 24%.'),{act:()=>setFmt('percent')}),I('hComma',',','',T('Comma Style','','Thousands separator and 2 decimals, no currency symbol.'),{act:()=>setFmt('accounting',{sym:false})}),
     I('hDecUp','.0→','',T('Increase Decimal','','Show more decimal places.'),{act:()=>decimals(1)}),I('hDecDn','←.0','',T('Decrease Decimal','','Show fewer decimal places (the value itself does not change).'),{act:()=>decimals(-1)})]]}]},
  {name:'Styles',layout:[{stack:[I('hCF','▤','Conditional Formatting ▾',T('Conditional Formatting','','Colour cells automatically based on their value — e.g. highlight losses or big amounts.'),{menu:CF_ITEMS}),I('hTable','▦','Format as Table ▾',T('Format as Table','Ctrl+T','Turn a list into a styled table with filter buttons.'),{menu:()=>[{label:'Green',icon:'🟩',act:()=>formatAsTable('#217346')},{label:'Blue',icon:'🟦',act:()=>formatAsTable('#4472c4')},{label:'Orange',icon:'🟧',act:()=>formatAsTable('#ed7d31')},{label:'Grey',icon:'⬜',act:()=>formatAsTable('#7f7f7f')}]}),I('hStyles','🅰','Cell Styles ▾',T('Cell Styles','','Ready-made looks: Input, Calculation, Total, Good/Bad, Headings.'),{menu:()=>CELLSTYLES.map(it=>it.act?Object.assign({},it,{act:()=>{S.flags.style=true;it.act();}}):it)})]}]},
  {name:'Cells',layout:[{stack:[I('hIns','➕','Insert ▾',T('Insert','','Insert rows, columns or a new sheet.'),{menu:()=>[{label:'Insert Sheet Rows',act:()=>structural('r',true)},{label:'Insert Sheet Columns',act:()=>structural('c',true)},'-',{label:'Insert Sheet',act:addSheet}]}),I('hDel','➖','Delete ▾',T('Delete','','Delete rows, columns or this sheet.'),{menu:()=>[{label:'Delete Sheet Rows',act:()=>structural('r',false)},{label:'Delete Sheet Columns',act:()=>structural('c',false)},'-',{label:'Delete Sheet',act:deleteSheet}]}),I('hFormat','⚙','Format ▾',T('Format','','Column width, AutoFit, rename or protect the sheet.'),{menu:()=>[{hdr:'Cell Size'},{label:'Column Width…',act:colWidthDlg},{label:'AutoFit Column Width',act:autoFitSel},{label:'Default Width',act:()=>{if(!mut())return;const R=rect();for(let c=R.c1;c<=R.c2;c++)sh().colW[c]=88;fullRender();}},{hdr:'Organise Sheets'},{label:'Rename Sheet',act:()=>renameSheetInline($('sheettabs').querySelector('.stab.on'))},{hdr:'Protection'},{label:sh().protect?'Unprotect Sheet…':'Protect Sheet…',act:toggleProtect},'-',{label:'Format Cells…',key:'Ctrl+1',act:formatCellsDlg}]})]}]},
  {name:'Editing',layout:[{stack:[I('hSum','<span style="font-family:Georgia">Σ</span>','AutoSum ▾',T('AutoSum','Alt+=','Add up the numbers above (or to the left) automatically. ▾ for Average, Count, Max, Min.'),{act:()=>autoSum('SUM'),menu:()=>[{label:'Sum',act:()=>autoSum('SUM')},{label:'Average',act:()=>autoSum('AVERAGE')},{label:'Count Numbers',act:()=>autoSum('COUNT')},{label:'Max',act:()=>autoSum('MAX')},{label:'Min',act:()=>autoSum('MIN')},'-',{label:'More Functions…',act:insertFunctionDlg}]}),
    I('hFillD','⬇','Fill ▾',T('Fill','','Copy the top cell down (Ctrl+D) or the left cell right (Ctrl+R).'),{menu:()=>[{label:'Down',key:'Ctrl+D',act:()=>fillDir('down')},{label:'Right',key:'Ctrl+R',act:()=>fillDir('right')}]}),
    I('hClear','⌫','Clear ▾',T('Clear','','Delete contents, formats, notes — or everything.'),{menu:()=>[{label:'Clear All',act:()=>clearSel('all')},{label:'Clear Formats',act:()=>clearSel('formats')},{label:'Clear Contents',key:'Delete',act:()=>clearSel('contents')},{label:'Clear Notes',act:()=>clearSel('notes')}]})]},
    {stack:[I('hSort','⇅','Sort & Filter ▾',T('Sort & Filter','','Put data in order or show only the rows you want.'),{menu:()=>[{label:'Sort A to Z',icon:'↑',act:()=>sortQuick(false)},{label:'Sort Z to A',icon:'↓',act:()=>sortQuick(true)},{label:'Custom Sort…',act:sortDlg},'-',{label:'Filter',key:'Ctrl+Shift+L',check:!!sh().filter,act:toggleFilter},{label:'Clear',act:clearFilter},{label:'Reapply',act:render}]}),
     I('hFind','🔍','Find & Select ▾',T('Find & Select','Ctrl+F','Find or replace text, jump to a cell, or select all formulas.'),{menu:()=>[{label:'Find…',key:'Ctrl+F',act:()=>findDlg('find')},{label:'Replace…',key:'Ctrl+H',act:()=>findDlg('replace')},{label:'Go To…',key:'F5',act:gotoDlg},'-',{label:'Formulas',desc:'Highlight every cell with a formula',act:()=>goSpecial('formulas')},{label:'Constants',desc:'Highlight typed-in values',act:()=>goSpecial('constants')},{label:'Notes',act:()=>goSpecial('notes')}]})]}]}
 ],
 Insert:[
  {name:'Tables',layout:[{big:I('iPivot','🧮','PivotTable',T('PivotTable','','Summarise a long list (e.g. total sales by region) in a new sheet — no formulas needed.'),{act:pivotDlg})},{big:I('iRecPivot','💡','Recommended PivotTables',T('Recommended PivotTables','','Excel suggests summaries for your data.'),{act:pivotDlg})},{big:I('iTable','▦','Table',T('Table','Ctrl+T','Turn the list into a table with banded rows and filter buttons.'),{act:()=>formatAsTable()})}]},
  {name:'Illustrations',layout:[{stack:[I('iPic','🖼','Pictures',T('Pictures','','Insert an image.'),{act:notHere('Pictures','add logos or photos. Not used in this practice.')}),I('iShape','⬠','Shapes',T('Shapes','','Draw arrows, boxes and callouts.'),{act:notHere('Shapes','draw arrows and boxes on top of the sheet. Not used in this practice.')}),I('iIcons','★','Icons',T('Icons','',''),{act:notHere('Icons','insert simple icons.')})]}]},
  {name:'Charts',layout:[{big:I('iRecCh','📊','Recommended Charts',T('Recommended Charts','','Excel picks a good chart for the selected data.'),{act:()=>insertChart('column')})},{rows:[[I('iCol','📊','Column ▾',T('Insert Column or Bar Chart','','Compare amounts across categories.'),{menu:()=>[{label:'Clustered Column',act:()=>insertChart('column')},{label:'Clustered Bar',act:()=>insertChart('bar')}]}),I('iLine','📈','Line',T('Insert Line Chart','','Show a trend over time (months, years).'),{act:()=>insertChart('line')})],[I('iPie','🥧','Pie',T('Insert Pie Chart','','Show parts of a whole (use with few categories).'),{act:()=>insertChart('pie')}),I('iBar','📶','Bar',T('Insert Bar Chart','','Horizontal bars — good with long labels.'),{act:()=>insertChart('bar')})]]}]},
  {name:'Sparklines',layout:[{stack:[I('iSpk','〰','Line',T('Sparklines','','Tiny charts inside a cell.'),{act:notHere('Sparklines','tiny in-cell trend charts. Not in this practice.')})]}]},
  {name:'Filters',layout:[{stack:[I('iSlicer','🔘','Slicer',T('Slicer','','Clickable filter buttons for tables and PivotTables.'),{act:notHere('Slicer','big clickable filter buttons. Use the filter ▾ buttons here instead.')})]}]},
  {name:'Comments',layout:[{big:I('iComment','💬','Comment',T('New Comment','','Leave a note on a cell for someone else.'),{act:noteDlg})}]},
  {name:'Text',layout:[{stack:[I('iText','🅃','Text Box',T('Text Box','',''),{act:notHere('Text Box','floating text on the sheet.')}),I('iHF','▭','Header & Footer',T('Header & Footer','','Text printed at the top/bottom of every page.'),{act:notHere('Header & Footer','page titles and page numbers for printing.')})]}]},
  {name:'Symbols',layout:[{big:I('iSym','Ω','Symbol',T('Symbol','','Insert a special character.'),{menu:()=>['±','×','÷','≈','≠','≤','≥','€','£','¥','%','°','✓'].map(s=>({label:s,keepEdit:true,act:()=>{if(S.editing)insertPoint(s,S.lastInput||editor);else startEdit(s,'enter');}}))})}]}
 ],
 Draw:[{info:'✏️|The <b>Draw</b> tab is for pens and highlighters on touch screens — handy for marking up a sheet in a tutorial, but not needed for finance work. Skip it for now.'}],
 'Page Layout':[
  {name:'Themes',layout:[{big:I('pTheme','🎨','Themes',T('Themes','','Change the colours and fonts used across the whole workbook.'),{act:notHere('Themes','change the colour scheme of the whole workbook.')})}]},
  {name:'Page Setup',layout:[{big:I('pMarg','▢','Margins',T('Margins','','The white space around the printed page.'),{menu:()=>['normal','wide','narrow'].map(m=>({label:m[0].toUpperCase()+m.slice(1),check:(sh().margins||'normal')===m,act:()=>{sh().margins=m;save();toast('Margins: '+m);}}))})},
    {big:I('pOrient','🗎','Orientation',T('Orientation','','Portrait (tall) or Landscape (wide). Wide statements usually print best in Landscape.'),{menu:()=>[{label:'Portrait',check:sh().orient!=='landscape',act:()=>{sh().orient='portrait';save();toast('Portrait');}},{label:'Landscape',check:sh().orient==='landscape',act:()=>{sh().orient='landscape';save();toast('Landscape');}}]})},
    {big:I('pSize','📄','Size',T('Size','','Paper size.'),{menu:()=>[{label:'A4',check:true,act:()=>{}},{label:'Letter',act:()=>toast('Malaysia uses A4')}]})},
    {big:I('pArea','⬚','Print Area',T('Print Area','','Choose exactly which cells get printed.'),{menu:()=>[{label:'Set Print Area',act:()=>{sh().printArea=rectStr();save();toast('Print area set to '+rectStr());}},{label:'Clear Print Area',act:()=>{sh().printArea=null;save();toast('Print area cleared');}}]})},
    {big:I('pPrev','🔍','Print Preview',T('Print Preview','Ctrl+F2','See how the sheet will look on paper.'),{act:printPreview})}]},
  {name:'Scale to Fit',layout:[{stack:[I('pFit','⤢','Fit to 1 page',T('Scale to Fit','','Shrink the printout so it fits on one page.'),{act:()=>{sh().fit=!sh().fit;save();toast(sh().fit?'Will shrink to fit one page':'Normal scaling');},on:()=>!!sh().fit})]}]},
  {name:'Sheet Options',layout:[{html:'<div style="display:grid;grid-template-columns:auto auto auto;gap:2px 10px;font-size:12px;padding-top:2px"><b>Gridlines</b><b>Headings</b><span></span><label class="chk"><input type="checkbox" id="pGV"> View</label><label class="chk"><input type="checkbox" id="pHV"> View</label><span></span><label class="chk"><input type="checkbox" id="pGP"> Print</label><label class="chk"><input type="checkbox" id="pHP"> Print</label></div>'}]}
 ],
 Formulas:[
  {name:'Function Library',layout:[{big:I('fIns','<i style="font-family:Georgia">fx</i>','Insert Function',T('Insert Function','Shift+F3','Browse all functions with plain-English help for each part.'),{act:insertFunctionDlg})},
    {stack:[I('fSum','Σ','AutoSum ▾',T('AutoSum','Alt+=','Quick Sum, Average, Count, Max, Min.'),{act:()=>autoSum('SUM'),menu:()=>[{label:'Sum',act:()=>autoSum('SUM')},{label:'Average',act:()=>autoSum('AVERAGE')},{label:'Count Numbers',act:()=>autoSum('COUNT')},{label:'Max',act:()=>autoSum('MAX')},{label:'Min',act:()=>autoSum('MIN')}]}),I('fRecent','★','Recently Used ▾',T('Recently Used','','Functions you used recently.'),{menu:()=>S.recentFns.map(n=>({label:n,act:()=>funcArgsDlg(n)}))}),I('fFin','💰','Financial ▾',T('Financial','','Loans, investments and depreciation: PMT, NPV, IRR, FV, SLN…'),{menu:()=>fnMenu('Financial')})]},
    {stack:[I('fLog','❓','Logical ▾',T('Logical','','IF, AND, OR, IFERROR — make decisions in formulas.'),{menu:()=>fnMenu('Logical')}),I('fText','A','Text ▾',T('Text','','Work with words: LEFT, UPPER, CONCAT, TRIM…'),{menu:()=>fnMenu('Text')}),I('fDate','📅','Date & Time ▾',T('Date & Time','','TODAY, DATE, EOMONTH…'),{menu:()=>fnMenu('Date & Time')})]},
    {stack:[I('fLook','🔎','Lookup & Reference ▾',T('Lookup & Reference','','VLOOKUP, XLOOKUP, INDEX, MATCH — find values in tables.'),{menu:()=>fnMenu('Lookup & Reference')}),I('fMath','θ','Math & Trig ▾',T('Math & Trig','','SUM, ROUND, SUMIF, SUMPRODUCT…'),{menu:()=>fnMenu('Math & Trig')}),I('fMore','⋯','More Functions ▾',T('More Functions','','Statistical: AVERAGE, COUNTIF, MEDIAN…'),{menu:()=>[{label:'Statistical',sub:fnMenu('Statistical')}]})]}]},
  {name:'Defined Names',layout:[{big:I('fNM','🏷','Name Manager',T('Name Manager','Ctrl+F3','See, create and delete named cells.'),{act:nameManagerDlg})},{stack:[I('fDef','🏷','Define Name',T('Define Name','','Give a cell a friendly name like TaxRate to use in formulas.'),{act:defineNameDlg}),I('fUse','↳','Use in Formula ▾',T('Use in Formula','','Insert a defined name into your formula.'),{menuBtn:useInFormulaMenu}),I('fCreate','⊞','Create from Selection',T('Create from Selection','','Make names automatically from labels in the left column.'),{act:createFromSelection})]}]},
  {name:'Formula Auditing',layout:[{stack:[I('fTP','↦','Trace Precedents',T('Trace Precedents','','Draw arrows FROM the cells that this formula uses.'),{act:tracePrecedents}),I('fTD','↤','Trace Dependents',T('Trace Dependents','','Draw arrows TO the formulas that use this cell.'),{act:traceDependents}),I('fRA','✕','Remove Arrows',T('Remove Arrows','','Clear the tracing arrows.'),{act:removeArrows})]},
    {stack:[I('fSF','📝','Show Formulas',T('Show Formulas','Ctrl+`','Show the formulas in every cell instead of the results — great for checking work.'),{act:toggleShowFormulas,on:()=>S.showFormulas}),I('fErr','⚠','Error Checking',T('Error Checking','','Find cells with errors like #DIV/0! and explain them.'),{act:errorCheckDlg}),I('fEval','🔬','Evaluate Formula',T('Evaluate Formula','','See a formula with the real numbers filled in.'),{act:evaluateDlg})]}]},
  {name:'Calculation',layout:[{big:I('fCalcO','🧮','Calculation Options',T('Calculation Options','','Automatic means Excel recalculates every time something changes.'),{menu:()=>[{label:'Automatic',check:true,act:()=>{}},{label:'Manual',act:()=>toast('Manual calculation is for huge models. Leave it on Automatic.')}]})},{stack:[I('fCalcN','⟳','Calculate Now',T('Calculate Now','F9','Recalculate everything.'),{act:()=>{render();toast('Calculated');}})]}]}
 ],
 Data:[
  {name:'Get & Transform Data',layout:[{big:I('dGet','🗄','Get Data',T('Get Data','','Bring in data from files, databases or the web.'),{menu:()=>[{label:'From Text/CSV…',act:importCsvDlg},{label:'From Web',dis:true},{label:'From Database',dis:true}]})},{stack:[I('dCsv','📃','From Text/CSV',T('From Text/CSV','','Import a CSV file — e.g. a bank statement.'),{act:importCsvDlg})]}]},
  {name:'Queries & Connections',layout:[{big:I('dRef','⟳','Refresh All',T('Refresh All','Ctrl+Alt+F5','Update PivotTables and imported data.'),{act:refreshAll})}]},
  {name:'Sort & Filter',layout:[{rows:[[I('dAZ','A→Z','',T('Sort A to Z','','Smallest to largest / A to Z.'),{act:()=>sortQuick(false)})],[I('dZA','Z→A','',T('Sort Z to A','','Largest to smallest / Z to A.'),{act:()=>sortQuick(true)})]]},{big:I('dSort','⇅','Sort',T('Sort','','Sort by one or more columns.'),{act:sortDlg})},{big:I('dFilt','⏷','Filter',T('Filter','Ctrl+Shift+L','Add ▾ buttons to the header row to show only the rows you want.'),{act:toggleFilter,on:()=>!!sh().filter})},{stack:[I('dClr','⊘','Clear',T('Clear','','Show all rows again.'),{act:clearFilter}),I('dReap','↻','Reapply',T('Reapply','','Re-run the filter after data changes.'),{act:render})]}]},
  {name:'Data Tools',layout:[{big:I('dT2C','⫼','Text to Columns',T('Text to Columns','','Split “a,b,c” in one cell into separate columns.'),{act:textToColumns})},{stack:[I('dFF','⚡','Flash Fill',T('Flash Fill','Ctrl+E','Excel spots a pattern and fills the rest.'),{act:notHere('Flash Fill','spots patterns (e.g. first names) and fills them in. Not in this practice.')}),I('dDup','⧉','Remove Duplicates',T('Remove Duplicates','','Delete rows that are repeated.'),{act:removeDuplicates}),I('dDV','✔','Data Validation ▾',T('Data Validation','','Limit what can be typed in a cell — e.g. a drop-down list.'),{act:dataValidationDlg,menu:()=>[{label:'Data Validation…',act:dataValidationDlg},{label:'Circle Invalid Data',act:circleInvalid},{label:'Clear Validation Circles',act:()=>{S.highlight=[];renderSel();}}]})]}]},
  {name:'Forecast',layout:[{big:I('dWhat','❔','What-If Analysis',T('What-If Analysis','','Goal Seek: find the input that gives the answer you want.'),{menu:()=>[{label:'Scenario Manager…',act:notHere('Scenario Manager','saves best/worst-case sets of inputs. Not in this practice.')},{label:'Goal Seek…',act:goalSeekDlg},{label:'Data Table…',act:notHere('Data Table','shows results for many inputs at once. Not in this practice.')}]})},{big:I('dFore','📈','Forecast Sheet',T('Forecast Sheet','','Predict future values from past data.'),{act:notHere('Forecast Sheet','creates a forecast chart from a time series.')})}]},
  {name:'Outline',layout:[{stack:[I('dGrp','⊐','Group',T('Group','','Collapse rows/columns.'),{act:notHere('Group','lets you collapse detail rows behind a + button.')}),I('dSub','Σ','Subtotal',T('Subtotal','','Insert subtotal rows automatically.'),{act:notHere('Subtotal','adds subtotal rows for each group. Try =SUBTOTAL(9,…) instead.')})]}]}
 ],
 Review:[
  {name:'Proofing',layout:[{big:I('rSpell','ABC✓','Spelling',T('Spelling','F7','Check spelling.'),{act:()=>toast('Spell check complete. You\'re good to go! ✓')})}]},
  {name:'Accessibility',layout:[{big:I('rAcc','♿','Check Accessibility',T('Check Accessibility','','Make sure everyone can read your workbook.'),{act:()=>toast('Tip: give every sheet a clear name and avoid relying on colour alone.')})}]},
  {name:'Comments',layout:[{big:I('rCom','💬','New Comment',T('New Comment','','Start a conversation on a cell.'),{act:noteDlg})}]},
  {name:'Notes',layout:[{stack:[I('rNote','🗒','New / Edit Note',T('New Note','Shift+F2','Stick a note on a cell, e.g. where a number came from.'),{act:noteDlg}),I('rPrev','◀','Previous Note',T('Previous Note','',''),{act:()=>stepNote(-1)}),I('rNext','▶','Next Note',T('Next Note','',''),{act:()=>stepNote(1)})]},{stack:[I('rShow','👁','Show All Notes',T('Show All Notes','','Keep every note visible on screen.'),{act:()=>{S.showAllNotes=!S.showAllNotes;renderSel();},on:()=>S.showAllNotes}),I('rDelN','🗑','Delete Note',T('Delete Note','',''),{act:deleteNote})]}]},
  {name:'Protect',layout:[{big:I('rProt','🔒','Protect Sheet',T('Protect Sheet','','Stop cells from being changed by accident.'),{act:toggleProtect,on:()=>sh().protect,label:()=>sh().protect?'Unprotect Sheet':'Protect Sheet'})},{big:I('rProtW','📒','Protect Workbook',T('Protect Workbook','','Stop sheets being added, deleted or renamed.'),{act:toggleProtectWb,on:()=>!!S.wb.protectWb})}]}
 ],
 View:[
  {name:'Workbook Views',layout:[{big:I('vNorm','▦','Normal',T('Normal','','The regular grid view.'),{act:()=>toast('You are in Normal view'),on:()=>true})},{big:I('vPB','🗎','Page Break Preview',T('Page Break Preview','','See where pages break when printing.'),{act:printPreview})},{big:I('vPL','📄','Page Layout',T('Page Layout','','See the sheet as printed pages.'),{act:printPreview})}]},
  {name:'Show',layout:[{html:'<div style="display:flex;flex-direction:column;gap:1px"><label class="chk"><input type="checkbox" disabled> Ruler</label><label class="chk"><input type="checkbox" id="vGrid"> Gridlines</label></div><div style="display:flex;flex-direction:column;gap:1px"><label class="chk"><input type="checkbox" id="vFB"> Formula Bar</label><label class="chk"><input type="checkbox" id="vHead"> Headings</label></div>'}]},
  {name:'Zoom',layout:[{big:I('vZoom','🔍','Zoom',T('Zoom','','Make everything bigger or smaller (doesn’t change printing).'),{menu:()=>[50,75,100,125,150,200].map(z=>({label:z+'%',check:S.zoom===z,act:()=>setZoom(z)}))})},{big:I('v100','100','100%',T('100%','','Back to normal size.'),{act:()=>setZoom(100)})},{big:I('vZS','⤢','Zoom to Selection',T('Zoom to Selection','','Zoom so the selected cells fill the window.'),{act:()=>{const b=box(rect().r1,rect().c1,rect().r2,rect().c2);const w=$('gridwrap');setZoom(Math.min(200,Math.max(50,Math.floor(Math.min(w.clientWidth/(b.width+60),w.clientHeight/(b.height+40))*10)*10)));scrollTo(rect().r1,rect().c1);}})}]},
  {name:'Window',layout:[{big:I('vNew','🗗','New Window',T('New Window','','Open a second view of the same workbook.'),{act:notHere('New Window','opens a second window on the same file.')})},{big:I('vFreeze','❄','Freeze Panes',T('Freeze Panes','','Keep headings visible while you scroll through long lists.'),{menu:()=>[sh().freeze?{label:'Unfreeze Panes',act:()=>freeze('none')}:{label:'Freeze Panes',desc:'Keep rows above and columns left of the selected cell visible',act:()=>freeze('panes')},{label:'Freeze Top Row',desc:'Keep the top row visible while scrolling',act:()=>freeze('row')},{label:'Freeze First Column',desc:'Keep the first column visible',act:()=>freeze('col')}]})},{stack:[I('vSplit','⊟','Split',T('Split','',''),{act:notHere('Split','divides the window into 4 scrollable panes.')}),I('vHide','🙈','Hide',T('Hide','',''),{act:notHere('Hide','hides the window.')})]}]}
 ],
 Automate:[{info:'🤖|The <b>Automate</b> tab records Office Scripts that repeat tasks for you. That is an advanced topic — come back to it after you are confident with formulas.'}],
 Help:[
  {name:'Help',layout:[{big:I('hlHelp','❔','Help',T('Help','F1','Open the cheat sheet.'),{act:()=>{showCoach();setCoachTab('cheat');}})},{big:I('hlTrain','🎓','Show Training',T('Show Training','','Open the lesson panel.'),{act:()=>{showCoach();setCoachTab('lesson');}})},{big:I('hlKeys','⌨','Keyboard Shortcuts',T('Keyboard Shortcuts','','The shortcuts that save the most time.'),{act:()=>{showCoach();setCoachTab('cheat');}})},{big:I('hlFb','💬','Feedback',T('Feedback','',''),{act:()=>toast('Thanks! In real Excel this sends feedback to Microsoft.')})}]}
 ]
};
const TAB_ORDER=['File','Home','Insert','Draw','Page Layout','Formulas','Data','Review','View','Automate','Help'];

function palette(isFill){
  const cols=isFill?['#ffd966','#fff2cc','#c6efce','#e2efda','#ddebf7','#9bc2e6','#fce4d6','#f4b084','#ffc7ce','#ede7f6','#d9d9d9','#a9d08e','#217346','#4472c4','#7030a0','#c00000']:['#000000','#c00000','#ed7d31','#bf8f00','#217346','#00a050','#4472c4','#7030a0','#595959','#ffffff'];
  return [{html:`<div class="pal">${cols.map(c=>`<span class="sw" data-c="${c}" style="background:${c}"></span>`).join('')}<div class="mi" data-c="" style="padding:5px 4px;margin-top:4px">${isFill?'No Fill':'Automatic'}</div></div>`,mount:d=>{d.querySelectorAll('[data-c]').forEach(s=>{s.onmousedown=e=>e.preventDefault();s.onclick=()=>{const c=s.dataset.c;closeMenus();if(isFill){if(c)S.fillColor=c;forSel(x=>{if(c)x.fill=c;else delete x.fill;});}else{if(c)S.fontColor=c;forSel(x=>{if(c)x.color=c;else delete x.color;});}};});}}];
}

function buildTabs(){
  $('tabs').innerHTML=TAB_ORDER.map(t=>`<button class="${t==='File'?'file':''} ${t===S.tab?'on':''}" data-t="${t}">${t}</button>`).join('')+'<div class="callout" style="left:100px;top:30px"><span class="n">★</span><b>Ribbon tabs</b> — each tab holds a different set of tools.</div>';
  const hid=document.body.classList.contains('ribhidden');
  $('tabs').insertAdjacentHTML('beforeend',`<button class="ribtoggle" id="ribToggle" data-tip="${hid?'Show the ribbon|Ctrl+F1|Pin the toolbar open again.':'Collapse the ribbon|Ctrl+F1|Hide the toolbar to get more room for the sheet. Click a tab to peek at it.'}">${hid?'﹀ Show ribbon':'︿ Hide ribbon'}</button>`);
  $('tabs').querySelectorAll('button:not(.ribtoggle)').forEach(b=>{b.onmousedown=e=>e.preventDefault();b.onclick=()=>{if(S.editing)commitEdit(0,0);if(b.dataset.t==='File'){openBackstage('home');return;}S.tab=b.dataset.t;S.tabsVisited[S.tab]=true;buildTabs();buildRibbon();if(document.body.classList.contains('ribhidden'))document.body.classList.add('ribpeek');save();afterChange();};});
  $('ribToggle').onmousedown=e=>e.preventDefault();$('ribToggle').onclick=toggleRibbon;
  if(typeof paintCallouts==='function')paintCallouts();
}
function itemHTML(it,big){
  RB[it.id]=it;
  let lab=(typeof it.label==='function'?it.label():it.label)||'';lab=lab.replace(/\s*▾$/,'');
  const hasMenu=!!(it.menu||it.menuBtn);const split=!big&&it.menu&&it.act;
  if(big)return `<button class="rb big" id="${it.id}" data-tip="${esc(it.tip)}"${hasMenu?' data-menu="1"':''}><span class="ic">${it.icon}</span><span>${esc(lab)}${hasMenu?' <span class="dd">▾</span>':''}</span></button>`;
  return `<button class="rb" id="${it.id}" data-tip="${esc(it.tip)}"${hasMenu&&!split?' data-menu="1"':''}><span class="ic">${it.icon}</span>${lab?`<span>${esc(lab)}</span>`:''}${hasMenu&&!split?'<span class="dd">▾</span>':''}</button>${split?`<button class="rb" data-split="${it.id}" data-menu="1" style="padding:2px 1px;margin-left:-3px;min-width:12px" data-tip="${esc(it.tip)}"><span class="dd">▾</span></button>`:''}`;
}
function buildRibbon(){
  const rb=$('ribbon');RB={};const groups=TABS[S.tab];let h='';
  if(groups[0].info){const [ic,txt]=groups[0].info.split('|');h=`<div class="infopanel"><span class="big">${ic}</span><span>${txt}</span></div>`;}
  else for(const [gi,g] of groups.entries()){
    const first=g.layout[0];const fi=first.big||(first.stack&&first.stack[0])||(first.rows&&first.rows.flat().find(x=>x.icon))||{icon:'▦'};
    h+=`<div class="grp" data-gi="${gi}"><button class="rb big gcol" data-gi="${gi}" data-tip="${esc(g.name)}||Your window is narrow, so this group is folded up. Click to open it."><span class="ic">${fi.icon}</span><span>${esc(g.name)} <span class="dd">▾</span></span></button><div class="body">`;
    for(const e of g.layout){
      if(e.big)h+=itemHTML(e.big,true);
      else if(e.stack)h+='<div class="stack">'+e.stack.map(it=>'<div style="display:flex">'+itemHTML(it)+'</div>').join('')+'</div>';
      else if(e.rows)h+='<div class="rowsx">'+e.rows.map(r=>'<div class="r">'+r.map(it=>it.html?it.html:itemHTML(it)).join('')+'</div>').join('')+'</div>';
      else if(e.html)h+=e.html;
    }
    h+=`</div><div class="name">${g.name}</div></div>`;
  }
  h+='<div class="callout" style="right:14px;top:8px"><span class="n">1</span><b>Ribbon</b> — the toolbar. Buttons are grouped by job (Font, Number…). Hover over any button to see what it does.</div>';
  rb.innerHTML=h;
  rb.querySelectorAll('button.gcol').forEach(b=>{b.onmousedown=e=>e.preventDefault();b.onclick=()=>openGroup(b);});
  rb.querySelectorAll('button.rb:not(.gcol)').forEach(b=>{
    b.onmousedown=e=>e.preventDefault();
    b.onclick=e=>{
      const sid=b.dataset.split;const it=RB[sid||b.id];if(!it)return;
      if(S.editing&&!it.keepEdit)commitEdit(0,0);
      if(it.menuBtn){it.menuBtn(b);return;}
      if(sid||(it.menu&&(!it.act||b.classList.contains('big')))){const items=it.menu();menuBelow(b,items);return;}
      closeGroupPop();it.act&&it.act();renderRibbonState();
    };
  });
  // bind selects/checkboxes
  const fF=$('hFontF'),fS=$('hFontS'),fm=$('hFmt');
  if(fF)fF.onchange=()=>setFont('ff',fF.value);
  if(fS)fS.onchange=()=>setFont('fs',+fS.value===11?null:Math.round(+fS.value*13/11));
  if(fm)fm.onchange=()=>setFmt(fm.value);
  const bindChk=(id,get,set)=>{const el=$(id);if(!el)return;el.checked=get();el.onchange=()=>{set(el.checked);save();};};
  bindChk('pGV',()=>sh().grid,v=>{sh().grid=v;render();});bindChk('pHV',()=>sh().headings,v=>{sh().headings=v;render();});
  bindChk('pGP',()=>sh().printGrid,v=>{sh().printGrid=v;});bindChk('pHP',()=>sh().printHead,v=>{sh().printHead=v;});
  bindChk('vGrid',()=>sh().grid,v=>{sh().grid=v;render();});bindChk('vHead',()=>sh().headings,v=>{sh().headings=v;render();});
  bindChk('vFB',()=>S.fbVisible,v=>{S.fbVisible=v;$('fbar').classList.toggle('hidden',!v);});
  renderRibbonState();
  fitRibbon();
  if(typeof paintCallouts==='function')paintCallouts();
}
function toggleRibbon(){document.body.classList.remove('ribpeek');const h=document.body.classList.toggle('ribhidden');try{localStorage.setItem('xl-ribhidden',h?'1':'');}catch(e){}buildTabs();setTimeout(()=>{renderSel();fitRibbon();},0);toast(h?'Ribbon hidden — click any tab to peek, or “Show ribbon” to pin it back':'Ribbon pinned');}
document.addEventListener('mousedown',e=>{if(document.body.classList.contains('ribpeek')&&!e.target.closest('#ribbon')&&!e.target.closest('#tabs')&&!e.target.closest('.menu')&&!e.target.closest('.grppop'))document.body.classList.remove('ribpeek');});
document.addEventListener('keydown',e=>{if((e.ctrlKey||e.metaKey)&&e.key==='F1'){e.preventDefault();toggleRibbon();}});
/* ---------- fit the ribbon to narrow windows (fold groups like real Excel) ---------- */
let groupPop=null;
function fitRibbon(){
  closeGroupPop();
  const rb=$('ribbon');rb.classList.remove('compact','tight');rb.querySelectorAll('.grp.col').forEach(g=>g.classList.remove('col'));
  const over=()=>rb.scrollWidth>rb.clientWidth+1;
  if(!over())return;
  rb.classList.add('compact');if(!over())return;
  const gs=[...rb.querySelectorAll('.grp')];
  for(let i=gs.length-1;i>=1&&over();i--)gs[i].classList.add('col');
  if(over())gs[0].classList.add('col');
  if(over())rb.classList.add('tight');
}
function openGroup(btn){
  const g=btn.closest('.grp');if(groupPop&&groupPop.grp===g){closeGroupPop();return;}closeGroupPop();
  const body=g.querySelector('.body'),name=g.querySelector('.name');
  const pop=document.createElement('div');pop.className='grppop';pop.appendChild(body);pop.appendChild(name);document.body.appendChild(pop);
  const r=btn.getBoundingClientRect();pop.style.top=(r.bottom+4)+'px';pop.style.left=Math.max(4,Math.min(window.innerWidth-pop.offsetWidth-6,r.left))+'px';
  groupPop={pop,grp:g,body,name};btn.classList.add('on');
}
function closeGroupPop(){if(!groupPop)return;const {pop,grp,body,name}=groupPop;grp.appendChild(body);grp.appendChild(name);pop.remove();grp.querySelector('.gcol').classList.remove('on');groupPop=null;}
document.addEventListener('mousedown',e=>{if(groupPop&&!e.target.closest('.grppop')&&!e.target.closest('.gcol')&&!e.target.closest('.menu'))closeGroupPop();});
let fitT;window.addEventListener('resize',()=>{clearTimeout(fitT);fitT=setTimeout(fitRibbon,120);});
function renderRibbonState(){
  for(const id in RB){const it=RB[id];const el=$(id);if(!el)continue;if(it.on)el.classList.toggle('on',!!it.on());}
  const c=activeCell();
  const fF=$('hFontF');if(fF&&document.activeElement!==fF)fF.value=c.ff||'';
  const fS=$('hFontS');if(fS&&document.activeElement!==fS)fS.value=String(c.fs?Math.round(c.fs*11/13):11);
  const fm=$('hFmt');if(fm&&document.activeElement!==fm)fm.value=c.fmt||'general';
  ['pGV','vGrid'].forEach(i=>{const e=$(i);if(e)e.checked=sh().grid;});['pHV','vHead'].forEach(i=>{const e=$(i);if(e)e.checked=sh().headings;});
  const pr=$('rProt');if(pr)pr.lastChild.textContent=sh().protect?'Unprotect Sheet':'Protect Sheet';
}

/* ---------- "Search" (Tell me) box ---------- */
function searchIndex(){
  const out=[];
  for(const tab in TABS)for(const g of TABS[tab]){if(!g.layout)continue;const walk=it=>{if(!it||it.html)return;const [t,,d]=(it.tip||'').split('|');if(t)out.push({t,d,tab,grp:g.name,it});};
    g.layout.forEach(e=>{if(e.big)walk(e.big);if(e.stack)e.stack.forEach(walk);if(e.rows)e.rows.forEach(r=>r.forEach(walk));});}
  XL.CAT.forEach(c=>out.push({t:c[0]+' function',d:c[2],tab:'Formulas',grp:c[1],fn:c[0]}));
  out.push({t:'Freeze Top Row',d:'Keep the header row visible',tab:'View',grp:'Window',run:()=>freeze('row')});
  return out;
}
(function(){
  const inp=$('tellMe'),res=$('tellRes');let hits=[],sel=0;
  const draw=()=>{res.innerHTML=hits.map((h,i)=>`<div class="${i===sel?'on':''}" data-i="${i}"><b>${esc(h.t)}</b><small>${esc(h.tab)} › ${esc(h.grp)} — ${esc(h.d||'')}</small></div>`).join('');res.classList.toggle('show',hits.length>0);res.querySelectorAll('[data-i]').forEach(x=>{x.onmousedown=e=>{e.preventDefault();run(+x.dataset.i);};});};
  const run=i=>{const h=hits[i];if(!h)return;S.flags.searched=true;setTimeout(afterChange,0);res.classList.remove('show');inp.value='';inp.blur();
    if(h.fn){funcArgsDlg(h.fn);return;}if(h.run){h.run();return;}
    S.tab=h.tab;S.tabsVisited[h.tab]=true;buildTabs();buildRibbon();const it=h.it;const el=$(it.id);if(el){el.style.outline='3px solid #ff8c00';setTimeout(()=>el.style.outline='',2500);}
    if(it.menu&&!it.act)menuBelow(el,it.menu());else if(it.act)it.act();toast(`Found on <b>${esc(h.tab)} › ${esc(h.grp)}</b>`);};
  inp.oninput=()=>{const t=inp.value.trim().toLowerCase();if(!t){hits=[];draw();return;}const idx=searchIndex();hits=idx.filter(x=>x.t.toLowerCase().includes(t)||(x.d||'').toLowerCase().includes(t)).slice(0,9);sel=0;draw();};
  inp.onkeydown=e=>{e.stopPropagation();if(e.key==='ArrowDown'){sel=Math.min(hits.length-1,sel+1);draw();e.preventDefault();}if(e.key==='ArrowUp'){sel=Math.max(0,sel-1);draw();e.preventDefault();}if(e.key==='Enter'){run(sel);}if(e.key==='Escape'){inp.value='';hits=[];draw();inp.blur();}};
  inp.onblur=()=>setTimeout(()=>res.classList.remove('show'),150);
})();
