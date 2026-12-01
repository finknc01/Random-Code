# RackScan setup for Windows desktop Excel; never saves the source workbook.
[CmdletBinding()]
param([string]$WorkbookPath="", [string]$OutputPath="")
$ErrorActionPreference="Stop"
$commit="1a19bb5e1353404924990bad758cae2259590099"
$base="https://raw.githubusercontent.com/finknc01/Random-Code/$commit/excel"
[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12

function Ensure([bool]$ok,[string]$problem) {if(-not $ok){throw $problem}}
function Source([string]$relative) {
  Write-Host "Downloading $relative"
  $s=[string](Invoke-WebRequest -UseBasicParsing -TimeoutSec 45 -Uri "$base/$relative").Content
  Ensure (-not [string]::IsNullOrWhiteSpace($s)) "Empty source $relative"
  return $s
}
function Component($project,[string]$name) {
  foreach($part in $project.VBComponents){if($part.Name -ieq $name){return $part}}
  return $null
}
function Module($project,[string]$name,[string]$code) {
  Ensure ($code -match '(?m)^\s*Option Explicit\s*$') "Unexpected VBA source for $name"
  $part=Component $project $name
  if($null -eq $part){$part=$project.VBComponents.Add(1);$part.Name=$name}
  else{Ensure ($part.Type -eq 1) "Existing component $name is not a standard module"}
  $cm=$part.CodeModule
  if($cm.CountOfLines -gt 0){$cm.DeleteLines(1,$cm.CountOfLines)}
  $cm.AddFromString($code)
  Write-Host "Installed $name"
}
function DeleteProc($codeModule,[string]$name) {
  $start=0
  try{$start=[int]$codeModule.ProcStartLine($name,0)}catch{return}
  if($start -gt 0){
    $count=[int]$codeModule.ProcCountLines($name,0)
    if($count -gt 0){$codeModule.DeleteLines($start,$count)}
  }
}
function SheetCode($project,$sheet,[string]$text,[string[]]$knownProcs) {
  $cm=$project.VBComponents.Item($sheet.CodeName).CodeModule
  foreach($p in $knownProcs){DeleteProc $cm $p}
  $old=""
  if($cm.CountOfLines -gt 0){$old=[string]$cm.Lines(1,$cm.CountOfLines)}
  if($old -notmatch '(?m)^\s*Option Explicit\s*$'){$cm.InsertLines(1,'Option Explicit')}
  $incoming=[regex]::Replace($text,'(?m)^\s*Option Explicit[ \t]*\r?\n','')
  $cm.AddFromString($incoming)
  Write-Host "Wired $($sheet.Name)"
}
function Color([int]$r,[int]$g,[int]$b){return [long]($r+256*$g+65536*$b)}
$navy=Color 36 56 78
$muted=Color 67 80 95
$paper=Color 247 249 252
$inputBg=Color 255 251 236
$hintBg=Color 225 236 246

function Control($designer,[string]$kind,[string]$name,
                 [double]$x,[double]$y,[double]$w,[double]$h,
                 [string]$caption=$null){
  $c=$designer.Controls.Add("Forms.$kind.1",$name,$true)
  $c.Left=$x;$c.Top=$y;$c.Width=$w;$c.Height=$h
  if($null -ne $caption){if($kind -eq 'Label' -or $kind -eq 'CommandButton'){$c.Caption=$caption}}
  try{$c.Font.Name='Segoe UI';$c.Font.Size=10}catch{}
  if($kind -eq 'Label'){$c.ForeColor=$muted;$c.BackStyle=0;$c.WordWrap=$true}
  elseif($kind -eq 'TextBox' -or $kind -eq 'ComboBox'){$c.BackColor=$inputBg}
  return $c
}
function Label($designer,[string]$name,[string]$caption,
               [double]$x,[double]$y,[double]$w,[double]$h,
               [bool]$bold=$false){
  $c=Control $designer Label $name $x $y $w $h $caption
  if($bold){$c.Font.Bold=$true;$c.ForeColor=$navy}
}
function Field($designer,[string]$name,[string]$caption,[double]$y,
               [int]$tab,[bool]$drop=$false) {
  Label $designer ("lbl_" + $name) $caption 18 ($y+3) 130 20
  if($drop){$c=Control $designer ComboBox $name 150 $y 246 23;$c.Style=2}
  else{$c=Control $designer TextBox $name 150 $y 246 23}
  $c.TabIndex=$tab
}
function Status($designer,[string]$name,[string]$text,
                [double]$y,[double]$h,[bool]$warning=$false) {
  $c=Control $designer Label $name 18 $y 378 $h $text
  if($warning){$c.ForeColor=(Color 148 48 58)}
  else{$c.BackStyle=1;$c.BackColor=$hintBg}
}
function Button($designer,[string]$name,[string]$caption,
                [double]$x,[double]$y,[double]$w,[int]$tab,
                [int]$r,[int]$g,[int]$b){
  $c=Control $designer CommandButton $name $x $y $w 29 $caption
  $c.BackColor=Color $r $g $b;$c.ForeColor=$navy
  $c.Font.Bold=$true;$c.TabIndex=$tab
}
function UserForm($project,[string]$name,[string]$code,[string]$kind) {
  $old=Component $project $name
  if($null -ne $old){
    Ensure ($old.Type -eq 3) "Existing $name is not a UserForm"
    $project.VBComponents.Remove($old)
  }
  $part=$project.VBComponents.Add(3)
  $part.Name=$name
  $d=$part.Designer
  $d.Width=426;$d.BackColor=$paper;$d.StartUpPosition=1
  if($kind -eq 'add' -or $kind -eq 'edit'){
    $d.Height=439
    if($kind -eq 'add'){$d.Caption='Add Server | RackScan';$heading='ADD SERVER'}
    else{$d.Caption='Edit Server | RackScan';$heading='EDIT SERVER'}
    Label $d lblHeading $heading 18 12 378 27 $true
    if($kind -eq 'edit'){Label $d lblTarget 'Selected server' 18 42 378 25}
    else{Label $d lblIntro 'Choose a rack and its bottom occupied U.' 18 42 378 25}
    Field $d cboRack 'Rack ID' 76 0 $true
    Field $d txtUPosition 'Bottom U Position' 108 1
    Field $d txtHeightU 'Height (U)' 140 2
    Field $d txtHostname 'Hostname' 172 3
    Field $d txtSerial 'Serial Number' 204 4
    Field $d txtAssetTag 'Asset Tag' 236 5
    Status $d lblPlacement 'Placement preview' 274 27
    Status $d lblMessage '' 311 42 $true
    if($kind -eq 'add'){$action='Add Server'}else{$action='Save Changes'}
    Button $d cmdSave $action 165 369 133 6 245 224 159
    Button $d cmdCancel Cancel 305 369 91 7 220 226 232
  }
  elseif($kind -eq 'decom'){
    $d.Height=360;$d.Caption='Decommission Server | RackScan'
    Label $d lblHeading 'DECOMMISSION SERVER' 18 13 378 27 $true
    Label $d lblServer 'Selected server' 18 54 378 81
    Label $d lblReasonCaption 'Reason (optional)' 18 141 378 20
    $c=Control $d TextBox txtReason 18 165 378 61
    $c.MultiLine=$true;$c.EnterKeyBehavior=$true;$c.MaxLength=255;$c.TabIndex=0
    Status $d lblMessage '' 238 38 $true
    Button $d cmdConfirm Decommission 167 284 131 1 243 205 209
    Button $d cmdCancel Cancel 305 284 91 2 220 226 232
  }
  elseif($kind -eq 'audit'){
    $d.Height=446;$d.Caption='Audit Racks | RackScan'
    Label $d lblHeading 'RACK AUDIT' 18 13 378 27 $true
    Label $d lblRackLabel 'Rack ID' 18 55 122 21
    $c=Control $d ComboBox cboRack 150 52 246 23
    $c.Style=2;$c.TabIndex=0
    Label $d lblScanLabel 'Serial scan' 18 91 122 21
    $c=Control $d TextBox txtScan 150 88 246 23
    $c.TabIndex=1
    Button $d cmdAddScan 'Add Scan' 286 125 110 2 208 226 245
    Label $d lblScanList 'Scanned serial numbers' 18 158 378 21 $true
    $c=Control $d ListBox lstScans 18 181 378 120
    $c.TabIndex=3
    Status $d lblMessage 'Scan physical server serial numbers.' 314 44 $true
    Button $d cmdFinish 'Finish Audit' 164 369 134 4 199 233 216
    Button $d cmdCancel Cancel 305 369 91 5 220 226 232
  }else{throw "Unrecognized form kind $kind"}
  Ensure ($code -match 'UserForm_Initialize') "Invalid source for $name"
  $part.CodeModule.AddFromString($code)
  Write-Host "Created $name with designer-editable controls"
}
function RackButtons($sheet){
  # Align ActiveX controls precisely over the button-preview cells of
  # RackScan_Professional_Preview_With_Buttons.xlsx (B13:C16).
  $specs=@(
    ,@('Add Server','cmdAddServer','B13',199,233,216)
    ,@('Edit Server','cmdEditServer','C13',245,224,159)
    ,@('Decom Server','cmdDecomServer','B14',243,205,209)
    ,@('Clear Search','cmdClear','C14',220,226,232)
    ,@('Refresh','cmdRefresh','B15',208,226,245)
    ,@('Audit Racks','cmdAuditRacks','C15',208,226,245)
    ,@('Print Search','cmdPrintSearch','B16',220,226,232)
    ,@('Print Racks','cmdPrintRacks','C16',220,226,232)
  )
  $names=@($specs | ForEach-Object {$_[1]})
  $objs=$sheet.OLEObjects()
  for($n=[int]$objs.Count;$n -ge 1;$n--){
    $old=$objs.Item($n)
    if($names -contains [string]$old.Name){$old.Delete()}
  }
  foreach($spec in $specs){
    $cell=$sheet.Range([string]$spec[2])
    $obj=$sheet.OLEObjects().Add('Forms.CommandButton.1')
    $obj.Name=[string]$spec[1]
    $obj.Left=[double]$cell.Left+1
    $obj.Top=[double]$cell.Top+1
    $obj.Width=[double]$cell.Width-2
    $obj.Height=[double]$cell.Height-2
    $obj.Placement=2;$obj.PrintObject=$false
    $b=$obj.Object
    # Excel has a shape name and a VBA code name; these must match event handlers.
    try { if ([string]$b.Name -ine [string]$spec[1]) { $b.Name=[string]$spec[1] } } catch {}
    Ensure ([string]$b.Name -ieq [string]$spec[1]) "ActiveX code name mismatch for $($spec[1])"
    $b.Caption=[string]$spec[0]
    $b.BackColor=Color ([int]$spec[3]) ([int]$spec[4]) ([int]$spec[5])
    $b.ForeColor=$navy;$b.Font.Name='Segoe UI';$b.Font.Size=10
    $b.Font.Bold=$true;$b.TakeFocusOnClick=$false;$b.TabStop=$false
  }
  Write-Host 'Installed all eight Rack Lookup ActiveX buttons'
}

if([string]::IsNullOrWhiteSpace($WorkbookPath)){
  Add-Type -AssemblyName System.Windows.Forms
  $pick=New-Object System.Windows.Forms.OpenFileDialog
  $pick.Title='Choose your RackScan workbook'
  $pick.Filter='Excel workbooks (*.xlsx;*.xlsm)|*.xlsx;*.xlsm'
  if($pick.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK){
    Write-Host 'Cancelled; no workbook changed.';exit 0
  }
  $WorkbookPath=$pick.FileName
}
$WorkbookPath=[IO.Path]::GetFullPath($WorkbookPath)
Ensure (Test-Path -LiteralPath $WorkbookPath -PathType Leaf) "Workbook not found: $WorkbookPath"
$ext=[IO.Path]::GetExtension($WorkbookPath).ToLowerInvariant()
Ensure ($ext -eq '.xlsm' -or $ext -eq '.xlsx') 'Input must be .xlsx or .xlsm'
if([string]::IsNullOrWhiteSpace($OutputPath)){
  $folder=[IO.Path]::GetDirectoryName($WorkbookPath)
  $stem=[IO.Path]::GetFileNameWithoutExtension($WorkbookPath)
  $OutputPath=Join-Path $folder ($stem+'_RackScan_Installed.xlsm')
}
$OutputPath=[IO.Path]::GetFullPath($OutputPath)
Ensure ($OutputPath -ine $WorkbookPath) 'Output must differ from input'
Ensure (-not (Test-Path -LiteralPath $OutputPath)) "Output exists; refusing overwrite: $OutputPath"

$modules=@('modRackData','modRackSearch','modRackRegistry','modRackElevation',
 'modServerEntry','modServerActions','modRackAudit','modRackPrinting',
 'buttonAddServer','buttonEditServer','buttonDecomServer','buttonClear',
 'buttonRefresh','buttonAuditRacks','buttonPrintSearch','buttonPrintRacks')
$forms=[ordered]@{frmAddServer='add';frmEditServer='edit';frmDecomServer='decom';frmRackAudit='audit'}
$events=[ordered]@{'Rack Lookup'='RackLookup_SheetCode.txt';
 'Server Inventory'='ServerInventory_SheetCode.txt';'Rack Info'='RackInfo_SheetCode.txt'}
$sources=@{}
foreach($name in $modules){$sources[$name]=Source ("vba/"+$name+".bas")}
foreach($name in $forms.Keys){$sources[$name]=Source ("vba/"+$name+"_Code.txt")}
foreach($name in $events.Keys){$sources[$events[$name]]=Source ("vba/"+$events[$name])}
$formulaDoc=Source 'server-rack-lookup-formula.md'
$fence=([string][char]96)*3
$pattern='(?s)'+[regex]::Escape($fence)+'excel\s*(=LET\(.*?)\s*'+[regex]::Escape($fence)
$m=[regex]::Match($formulaDoc,$pattern)
Ensure $m.Success 'Could not locate the pinned E3 formula'
$formula=$m.Groups[1].Value.Trim()

$excel=$null;$book=$null;$saved=$false;$installError=$null
try{
  Write-Host 'Opening source workbook with macros disabled; original will NOT be saved.'
  $excel=New-Object -ComObject Excel.Application
  $excel.Visible=$true;$excel.DisplayAlerts=$false
  $excel.EnableEvents=$false;$excel.AutomationSecurity=3
  $book=$excel.Workbooks.Open($WorkbookPath,0,$false)
  Ensure (-not $book.ReadOnly) 'Workbook is read-only or locked'
  $lookup=$book.Worksheets.Item('Rack Lookup')
  $inventorySheet=$book.Worksheets.Item('Server Inventory')
  $rackSheet=$book.Worksheets.Item('Rack Info')
  $inventory=$inventorySheet.ListObjects.Item('tblInventory')
  $rackTable=$rackSheet.ListObjects.Item('tblRacks')
  foreach($name in @('Rack ID','U Position','Height (U)','Hostname','Serial Number','Asset Tag')){
    $null=$inventory.ListColumns.Item($name)
  }
  foreach($name in @('Rack ID','Barcode','Rack Height')){
    $null=$rackTable.ListColumns.Item($name)
  }
  # A macro-free .xlsx has no persisted VBA project. Save a NEW .xlsm
  # first, letting Excel initialize its native VBProject before we inspect it.
  # The source file is never saved or overwritten.
  $book.SaveAs($OutputPath,52)
  Write-Host 'Created new macro-enabled output workbook'
  try{$project=$book.VBProject;$null=$project.VBComponents.Count}
  catch{throw 'Excel denied access to VBA project automation. Do not bypass organizational policy; ask IT for permission.'}
  # Protection enum values are not reliable as a gate across Office versions
  # and macro-free source workbooks. Test actual component editing instead.
  $probe=$null
  try{
    $probe=$project.VBComponents.Add(1)
    $project.VBComponents.Remove($probe)
    $probe=$null
  }catch{
    $reason=$_.Exception.Message
    if($null -ne $probe){try{$project.VBComponents.Remove($probe)}catch{}}
    throw "Excel cannot modify this VBA project. Confirm 'Trust access to the VBA project object model' is allowed and the VBA project is not locked by your organization. Excel details: $reason"
  }

  foreach($name in $modules){Module $project $name $sources[$name]}
  foreach($name in $forms.Keys){UserForm $project $name $sources[$name] $forms[$name]}
  SheetCode $project $lookup $sources[$events['Rack Lookup']] @(
    'Worksheet_Change','cmdAddServer_Click','cmdEditServer_Click','cmdDecomServer_Click',
    'cmdClear_Click','cmdRefresh_Click','cmdAuditRacks_Click',
    'cmdPrintSearch_Click','cmdPrintRacks_Click')
  SheetCode $project $inventorySheet $sources[$events['Server Inventory']] @('Worksheet_Change')
  SheetCode $project $rackSheet $sources[$events['Rack Info']] @('Worksheet_Change')
  RackButtons $lookup
  $e3=$lookup.Range('E3')
  if(-not $e3.HasFormula){
    Ensure ($null -eq $e3.Value2 -or [string]$e3.Value2 -eq '') 'E3 holds data; refusing overwrite'
    $e3.Formula2=$formula
    Write-Host 'Installed the missing E3 lookup formula'
  }else{Write-Host 'Preserved existing E3 lookup formula'}
  # Output was already converted to .xlsm before installing VBA.
  $book.Save()
  $saved=$true
  Write-Host ""
  Write-Host "CREATED: $OutputPath"
  Write-Host 'Four designer-visible forms, sixteen VBA modules, eight ActiveX buttons and three sheet handlers.'
  Write-Host 'Open in Excel and run Debug > Compile VBAProject before testing.'
}
catch{
  $installError=$_
}
finally{
  if($null -ne $book){
    try{$book.Close($false)}catch{}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
  }
  if($null -ne $excel){
    try{$excel.EnableEvents=$true}catch{}
    try{$excel.Quit()}catch{}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
  }
  [GC]::Collect();[GC]::WaitForPendingFinalizers()
}
if(-not $saved){
  # A failed attempt must not leave a half-configured workbook behind.
  # The original input was never saved or changed on disk.
  if(Test-Path -LiteralPath $OutputPath){
    try{Remove-Item -LiteralPath $OutputPath -Force -ErrorAction Stop}catch{
      Write-Warning "Could not remove incomplete output: $OutputPath"
    }
  }
  if($null -ne $installError){throw $installError}
  throw 'Installer did not save a new workbook; original remains unchanged'
}
