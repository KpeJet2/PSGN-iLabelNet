#requires -Version 5.1
param([switch]$NoGui)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$root=Split-Path -Parent $MyInvocation.MyCommand.Path
$log=Join-Path $root 'logs';if(!(Test-Path $log)){[void](New-Item -ItemType Directory $log)}
$startup=Join-Path $log 'startup.log';$jobsLog=Join-Path $log 'jobs.csv'
try {
$printerPath=Join-Path $root 'printers.json'
$defaults=@(
 @{Name='LAN 200.60';Host='192.168.200.60';Port=9100},@{Name='LAN 200.61';Host='192.168.200.61';Port=9100},
 @{Name='LAN 73.34';Host='10.73.11.34';Port=9100},@{Name='LAN 73.35';Host='10.73.11.35';Port=9100},
 @{Name='LAN 76.34';Host='10.76.11.34';Port=9100},@{Name='LAN 76.35';Host='10.76.11.35';Port=9100},@{Name='USB01';Host='USB01';Port=0})
if(!(Test-Path $printerPath)){$defaults|ConvertTo-Json -Depth 4|Set-Content -LiteralPath $printerPath -Encoding UTF8}
# Explicitly normalize array, single object and nested arrays; recover from malformed config.
try {
 $parsed=ConvertFrom-Json -InputObject (Get-Content -LiteralPath $printerPath -Raw)
 $script:printers=@($parsed | ForEach-Object {$_} | Where-Object {$null -ne $_ -and $_.Host -and $_.Name})
 if($script:printers.Count -lt 1){throw 'Empty printer list'}
}catch{
 $bad=$printerPath+'.invalid.'+(Get-Date -Format 'yyyyMMddHHmmss');Copy-Item -LiteralPath $printerPath -Destination $bad
 $defaults|ConvertTo-Json -Depth 4|Set-Content -LiteralPath $printerPath -Encoding UTF8
 $script:printers=@($defaults | ForEach-Object {[pscustomobject]$_})
}

$script:barcodes=[System.Collections.ArrayList]::new()
$script:logFailed=$false
function LogJob([string]$id,[string]$hostName,[string]$event,[string]$detail){
 # Logging must never mask or abort a submission result (e.g. jobs.csv locked by Excel).
 try{[pscustomobject]@{Timestamp=(Get-Date).ToString('o');JobId=$id;Printer=$hostName;Event=$event;Detail=$detail}|Export-Csv -LiteralPath $jobsLog -NoTypeInformation -Append -Encoding UTF8}catch{$script:logFailed=$true}
}
function SafeZpl([string]$value){return ($value -replace '[\^~]',' ' -replace '[^\x20-\x7e]','?')}
function BarcodeZpl([string]$type,[string]$data,[int]$x,[int]$y,[int]$height){
 $data=SafeZpl $data;if(!$data){throw 'Barcode data cannot be empty'}
 $cmd=switch($type){
 'Code128' {"^BCN,$height,Y,N,N"}
 'Code39' {"^B3N,N,$height,Y,N"}
 'EAN13' {if($data -notmatch '^\d{12,13}$'){throw 'EAN13 requires 12-13 digits'};"^BEN,$height,Y,N"}
 'UPCA' {if($data -notmatch '^\d{11,12}$'){throw 'UPCA requires 11-12 digits'};"^BUN,$height,Y,N"}
 'Interleaved2of5' {if($data -notmatch '^\d+$'){throw 'ITF requires digits'};"^B2N,$height,Y,N,N"}
 'Codabar' {"^BKN,$height,Y,N"}
 'QR' {"^BQN,2,4"}
 'DataMatrix' {"^BXN,5,200"}
 # Security level 2 with blank columns/rows lets the printer size the symbol to the data; row height derived from object height.
 'PDF417' {"^B7N,$([math]::Max(2,[int]($height/10))),2,,,N"}
 default {throw 'Unsupported barcode'}
 }
 if($type -eq 'QR'){$data='LA,'+$data}
 return "^FO$x,$y$cmd^FD$data^FS"
}
function NewScaledImage([string]$path,[int]$width,[int]$height,[string]$fit){
 if(!(Test-Path -LiteralPath $path)){throw 'Image file missing'}
 if($width -lt 1 -or $height -lt 1 -or $width*$height -gt 1500000){throw 'Image raster must be 1 to 1,500,000 pixels'}
 $src=[System.Drawing.Image]::FromFile($path)
 try{
  $bmp=[System.Drawing.Bitmap]::new($width,$height)
  $g=[System.Drawing.Graphics]::FromImage($bmp)
  try{
   $g.Clear([System.Drawing.Color]::White)
   $g.InterpolationMode=[System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
   if($fit -eq 'Stretch'){$rect=[System.Drawing.Rectangle]::new(0,0,$width,$height)}
   else{
    $scale=if($fit -eq 'Crop') {[math]::Max($width/$src.Width,$height/$src.Height)} else {[math]::Min($width/$src.Width,$height/$src.Height)}
    $dw=[int][math]::Round($src.Width*$scale);$dh=[int][math]::Round($src.Height*$scale)
    $rect=[System.Drawing.Rectangle]::new([int][math]::Floor(($width-$dw)/2),[int][math]::Floor(($height-$dh)/2),$dw,$dh)
   }
   $g.DrawImage($src,$rect)
  }finally{$g.Dispose()}
  return $bmp
 }finally{$src.Dispose()}
}
function ImageGfa([System.Drawing.Bitmap]$bitmap,[int]$x,[int]$y){
 $stride=[int][math]::Ceiling($bitmap.Width/8);$bytes=[byte[]]::new($stride*$bitmap.Height)
 for($row=0;$row -lt $bitmap.Height;$row++){
  for($col=0;$col -lt $bitmap.Width;$col++){
   $c=$bitmap.GetPixel($col,$row);$gray=.299*$c.R+.587*$c.G+.114*$c.B
   if($c.A -ge 128 -and $gray -lt 160){$idx=$row*$stride+[int][math]::Floor($col/8);$bytes[$idx]=[byte]($bytes[$idx] -bor (128 -shr ($col%8)))}
  }
 }
 $hex=[BitConverter]::ToString($bytes).Replace('-','')
 return "^FO$x,$y^GFA,$($bytes.Length),$($bytes.Length),$stride,$hex^FS"
}
function SendZpl([string]$ip,[int]$port,[string]$data){
 $tcp=[System.Net.Sockets.TcpClient]::new()
 try{$a=$tcp.BeginConnect($ip,$port,$null,$null);if(!$a.AsyncWaitHandle.WaitOne(2000)){throw 'TCP timeout'};$tcp.EndConnect($a);$stream=$tcp.GetStream();$bytes=[Text.Encoding]::ASCII.GetBytes($data);$stream.Write($bytes,0,$bytes.Length);$stream.Flush()}finally{$tcp.Close()}
}
function Probe([string]$ip,[int]$port){if($port -lt 1){return 'USB / queue'};$tcp=[System.Net.Sockets.TcpClient]::new();try{$a=$tcp.BeginConnect($ip,$port,$null,$null);if(!$a.AsyncWaitHandle.WaitOne(650)){return 'Offline'};$tcp.EndConnect($a);return 'TCP reachable'}catch{return 'Offline'}finally{$tcp.Close()}}
if($NoGui){Write-Output 'PSGN-iLabelNet installed';return}
$form=[System.Windows.Forms.Form]::new();$form.Text='PSGN-iLabelNet v1.5 standalone test';$form.ClientSize=[System.Drawing.Size]::new(990,720);$form.MinimumSize=[System.Drawing.Size]::new(880,650);$form.StartPosition='CenterScreen';$form.Font=[System.Drawing.Font]::new('Segoe UI',9)
$tabs=[System.Windows.Forms.TabControl]::new();$tabs.Dock='Fill';$form.Controls.Add($tabs)
foreach($name in @('Designer','Printers','Preview','Jobs','Template Harvest','Diagnostics')){$page=[System.Windows.Forms.TabPage]::new();$page.Text=$name;$page.AutoScroll=$true;[void]$tabs.TabPages.Add($page)}
function UiGroup($parent,[string]$title,[int]$x,[int]$y,[int]$w,[int]$h){$g=[System.Windows.Forms.GroupBox]::new();$g.Text=$title;$g.SetBounds($x,$y,$w,$h);[void]$parent.Controls.Add($g);return $g}
function UiLabel($parent,[string]$text,[int]$x,[int]$y,[int]$w){$c=[System.Windows.Forms.Label]::new();$c.Text=$text;$c.SetBounds($x,$y,$w,24);[void]$parent.Controls.Add($c);return $c}
function UiButton($parent,[string]$text,[int]$x,[int]$y,[int]$w){$c=[System.Windows.Forms.Button]::new();$c.Text=$text;$c.SetBounds($x,$y,$w,30);[void]$parent.Controls.Add($c);return $c}
function UiBox($parent,[int]$x,[int]$y,[int]$w){$c=[System.Windows.Forms.TextBox]::new();$c.SetBounds($x,$y,$w,26);[void]$parent.Controls.Add($c);return $c}
$design=$tabs.TabPages[0];$printerPage=$tabs.TabPages[1];$previewPage=$tabs.TabPages[2];$jobPage=$tabs.TabPages[3];$harvestPage=$tabs.TabPages[4];$diagPage=$tabs.TabPages[5]
$gMedia=UiGroup $design 'Media' 12 12 930 90
UiLabel $gMedia 'Width mm' 12 35 80|Out-Null;$w=UiBox $gMedia 95 33 70;$w.Text='60'
UiLabel $gMedia 'Height mm' 185 35 80|Out-Null;$h=UiBox $gMedia 270 33 70;$h.Text='90'
UiLabel $gMedia 'DPI' 360 35 40|Out-Null;$dpi=[System.Windows.Forms.ComboBox]::new();$dpi.DropDownStyle='DropDownList';$dpi.SetBounds(400,33,80,26);[void]$dpi.Items.AddRange([object[]]@('203','300','600'));$dpi.SelectedIndex=0;$gMedia.Controls.Add($dpi)
$size=[System.Windows.Forms.ComboBox]::new();$size.DropDownStyle='DropDownList';$size.SetBounds(500,33,200,26);$gMedia.Controls.Add($size)
$sizes=[ordered]@{'25 x 15'=@(25,15);'30 x 20'=@(30,20);'40 x 30'=@(40,30);'50 x 30'=@(50,30);'50 x 50'=@(50,50);'60 x 40'=@(60,40);'60 x 60'=@(60,60);'60 x 90'=@(60,90);'75 x 50'=@(75,50);'100 x 50'=@(100,50);'100 x 75'=@(100,75);'100 x 100'=@(100,100);'102 x 152'=@(102,152);'A6 105 x 148'=@(105,148)}
foreach($key in $sizes.Keys){[void]$size.Items.Add($key)}
$size.Add_SelectedIndexChanged({try{$pair=$sizes[[string]$size.SelectedItem];if($pair){$w.Text=[string]$pair[0];$h.Text=[string]$pair[1]}}catch{$status.Text='Size: '+$_.Exception.Message}});$size.SelectedItem='60 x 90'
$gText=UiGroup $design 'Text (10 lines)' 12 112 930 210
$text=UiBox $gText 15 28 890;$text.Multiline=$true;$text.ScrollBars='Vertical';$text.AcceptsReturn=$true;$text.SetBounds(15,28,890,165);$text.Text='SAMPLE LABEL'
$gImage=UiGroup $design 'Image / scaling (printer dots)' 12 332 930 128
$image=UiBox $gImage 15 29 670;$browse=UiButton $gImage 'Browse' 700 27 100
$browse.Add_Click({$f=[System.Windows.Forms.OpenFileDialog]::new();$f.Filter='Images|*.png;*.jpg;*.jpeg;*.bmp';if($f.ShowDialog() -eq 'OK'){$image.Text=$f.FileName}})
$imgNums=@();$idx=0;foreach($spec in @(@('X',20),@('Y',350),@('Width',200),@('Height',200))){UiLabel $gImage $spec[0] (15+$idx*150) 80 65|Out-Null;$n=[System.Windows.Forms.NumericUpDown]::new();$n.Minimum=0;$n.Maximum=5000;$n.Value=[decimal]$spec[1];$n.SetBounds((75+$idx*150),77,65,26);$gImage.Controls.Add($n);$imgNums+=,$n;$idx++}
$fit=[System.Windows.Forms.ComboBox]::new();$fit.DropDownStyle='DropDownList';$fit.SetBounds(690,77,160,26);[void]$fit.Items.AddRange([object[]]@('Contain','Crop','Stretch'));$fit.SelectedIndex=0;$gImage.Controls.Add($fit)
$gBar=UiGroup $design 'Barcode objects' 12 470 930 232
UiLabel $gBar 'Count (default 0)' 15 30 130|Out-Null;$count=[System.Windows.Forms.NumericUpDown]::new();$count.Minimum=0;$count.Maximum=20;$count.SetBounds(150,28,75,26);$gBar.Controls.Add($count)
UiLabel $gBar 'QR value' 250 30 75|Out-Null;$qr=UiBox $gBar 325 28 555
$barTabs=[System.Windows.Forms.TabControl]::new();$barTabs.SetBounds(15,65,890,148);$gBar.Controls.Add($barTabs)
$count.Add_ValueChanged({try{
 while($script:barcodes.Count -lt [int]$count.Value){$i=$script:barcodes.Count+1;$tab=[System.Windows.Forms.TabPage]::new();$tab.Text='Object '+$i;$type=[System.Windows.Forms.ComboBox]::new();$type.DropDownStyle='DropDownList';$type.SetBounds(10,20,170,25);[void]$type.Items.AddRange([object[]]@('Code128','Code39','EAN13','UPCA','Interleaved2of5','Codabar','QR','DataMatrix','PDF417'));$type.SelectedIndex=0;$tab.Controls.Add($type);$data=UiBox $tab 195 20 370;$controls=@();$k=0;foreach($v in @(20,160,80)){ $n=[System.Windows.Forms.NumericUpDown]::new();$n.Maximum=5000;$n.Minimum=0;$n.Value=$v;$n.SetBounds((15+$k*120),75,100,25);$tab.Controls.Add($n);$controls+=,$n;$k++ };UiLabel $tab 'X dots                  Y dots                  Height dots' 15 108 420|Out-Null;[void]$barTabs.TabPages.Add($tab);[void]$script:barcodes.Add([pscustomobject]@{Type=$type;Data=$data;X=$controls[0];Y=$controls[1];Height=$controls[2]})}
 while($script:barcodes.Count -gt [int]$count.Value){$last=$script:barcodes.Count-1;$barTabs.TabPages.RemoveAt($last);$script:barcodes.RemoveAt($last)}
}catch{$status.Text='Barcode objects: '+$_.Exception.Message}})

# Printer names and DNS: user-triggered reverse lookup, editable profile names.
$gNames=UiGroup $printerPage 'Device naming and reverse DNS (select a printer checkbox)' 12 475 930 135
UiLabel $gNames 'Display name' 12 32 110|Out-Null;$deviceName=UiBox $gNames 125 30 260
UiLabel $gNames 'DNS name' 410 32 80|Out-Null;$deviceDns=UiBox $gNames 490 30 340
$resolve=UiButton $gNames 'Resolve DNS' 15 77 160
$saveName=UiButton $gNames 'Save selected name / DNS' 195 77 220
$resolve.Add_Click({try{$chosen=@($script:checks|Where-Object Checked);if($chosen.Count -ne 1){throw 'Tick exactly one printer'};$p=$chosen[0].Tag;if([int]$p.Port -lt 1){throw 'USB queue has no IP to resolve'};$deviceName.Text=[string]$p.Name;$deviceDns.Text=[Net.Dns]::GetHostEntry([string]$p.Host).HostName;$status.Text='DNS resolved; click Save to retain'}catch{$status.Text='DNS: '+$_.Exception.Message}})
$saveName.Add_Click({try{$chosen=@($script:checks|Where-Object Checked);if($chosen.Count -ne 1){throw 'Tick exactly one printer'};$p=$chosen[0].Tag;if(!$deviceName.Text.Trim()){throw 'Display name required'};$p.Name=$deviceName.Text.Trim();$p|Add-Member -NotePropertyName DNS -NotePropertyValue $deviceDns.Text.Trim() -Force;$chosen[0].Text=('{0}  {1}:{2}  {3}' -f $p.Name,$p.Host,$p.Port,$p.DNS);$script:printers|ConvertTo-Json -Depth 5|Set-Content -LiteralPath $printerPath -Encoding UTF8;$status.Text='Printer profile saved'}catch{$status.Text='Name error: '+$_.Exception.Message}})

# Hierarchical label object scene graph. Tree order is ZPL draw order.
$script:scene=[System.Windows.Forms.TreeView]::new()
$gScene=UiGroup $design 'Object tree, order and label size proof' 12 712 930 480
$layoutChoice=[System.Windows.Forms.ComboBox]::new();$layoutChoice.DropDownStyle='DropDownList';$layoutChoice.SetBounds(500,17,200,24);[void]$layoutChoice.Items.AddRange([object[]]@('Custom','Asset ID','Shipping','QR Asset','System ID'));$layoutChoice.SelectedIndex=0;$gScene.Controls.Add($layoutChoice)
$applyLayout=UiButton $gScene 'Apply layout' 710 15 145
$applyLayout.Add_Click({
 if($layoutChoice.Text -eq 'Custom'){return}
 if($script:scene.Nodes.Count -gt 0 -and [System.Windows.Forms.MessageBox]::Show('Replace current object tree?','Layout preset','YesNo') -ne 'Yes'){return}
 $script:scene.Nodes.Clear()
 switch($layoutChoice.Text){
  'Asset ID' {AddSceneNode 'Text';$script:scene.SelectedNode.Tag.Text='ASSET ID';AddSceneNode 'Barcode';$script:scene.SelectedNode.Tag.Text='ASSET-0001'}
  'Shipping' {AddSceneNode 'Text';$script:scene.SelectedNode.Tag.Text='SHIP TO';AddSceneNode 'Text';$script:scene.SelectedNode.Tag.Y=65;AddSceneNode 'Barcode';$script:scene.SelectedNode.Tag.Y=145}
  'QR Asset' {AddSceneNode 'Text';$script:scene.SelectedNode.Tag.Text='ASSET';AddSceneNode 'Barcode';$script:scene.SelectedNode.Tag.Symbology='QR';$script:scene.SelectedNode.Tag.Y=95}
  'System ID' {AddSceneNode 'Text';$script:scene.SelectedNode.Tag.Text='SYSTEM ID';AddSceneNode 'Text';$script:scene.SelectedNode.Tag.Y=75}
 };try{ProofScene}catch{}
})
$script:scene.SetBounds(15,45,300,355);$script:scene.HideSelection=$false;$gScene.Controls.Add($script:scene)
$sceneCanvas=[System.Windows.Forms.PictureBox]::new();$sceneCanvas.SetBounds(335,45,560,355);$sceneCanvas.BorderStyle='FixedSingle';$sceneCanvas.SizeMode='Zoom';$gScene.Controls.Add($sceneCanvas)
$addGroup=UiButton $gScene 'Group' 15 410 80
$addText=UiButton $gScene 'Text' 105 410 75
$addBarcode=UiButton $gScene 'Barcode' 190 410 90
$addImage=UiButton $gScene 'Image' 290 410 80
$moveUp=UiButton $gScene 'Up' 380 410 65
$moveDown=UiButton $gScene 'Down' 455 410 70
$removeNode=UiButton $gScene 'Delete' 535 410 80
$proof=UiButton $gScene 'Proof label' 630 410 145
$sceneStatus=UiLabel $gScene 'No objects. Add an object or group.' 15 20 450
function AddSceneNode([string]$kind){
 $obj=[pscustomobject]@{Kind=$kind;Name=($kind+' '+[guid]::NewGuid().ToString('N').Substring(0,5));Text='';X=20;Y=20;Width=180;Height=70;Symbology='Code128';Image=''}
 $node=[System.Windows.Forms.TreeNode]::new($obj.Name);$node.Tag=$obj
 $selected=$script:scene.SelectedNode
 if($selected -and $selected.Tag.Kind -eq 'Group'){$selected.Nodes.Add($node)|Out-Null;$selected.Expand()}else{$script:scene.Nodes.Add($node)|Out-Null}
 $script:scene.SelectedNode=$node
 try{ProofScene}catch{$status.Text='Canvas: '+$_.Exception.Message}
}
$addGroup.Add_Click({AddSceneNode 'Group'});$addText.Add_Click({AddSceneNode 'Text'});$addBarcode.Add_Click({AddSceneNode 'Barcode'});$addImage.Add_Click({AddSceneNode 'Image'})
$moveUp.Add_Click({$n=$script:scene.SelectedNode;if(!$n){return};$collection=if($n.Parent){$n.Parent.Nodes}else{$script:scene.Nodes};$i=$n.Index;if($i -gt 0){$collection.Remove($n);$collection.Insert($i-1,$n);$script:scene.SelectedNode=$n;try{ProofScene}catch{}}})
$moveDown.Add_Click({$n=$script:scene.SelectedNode;if(!$n){return};$collection=if($n.Parent){$n.Parent.Nodes}else{$script:scene.Nodes};$i=$n.Index;if($i -lt $collection.Count-1){$collection.Remove($n);$collection.Insert($i+1,$n);$script:scene.SelectedNode=$n;try{ProofScene}catch{}}})
$removeNode.Add_Click({$n=$script:scene.SelectedNode;if($n){$n.Remove();try{ProofScene}catch{}}})
$gProperties=UiGroup $design 'Selected object properties (printer dots)' 12 1205 930 130
UiLabel $gProperties 'Name' 15 33 50|Out-Null;$objName=UiBox $gProperties 70 30 165
UiLabel $gProperties 'Text / data / image path' 245 33 180|Out-Null;$objText=UiBox $gProperties 425 30 460
$propNums=@();$i=0;foreach($caption in @('X','Y','Width','Height')){UiLabel $gProperties $caption (15+$i*150) 78 55|Out-Null;$n=[System.Windows.Forms.NumericUpDown]::new();$n.Minimum=0;$n.Maximum=5000;$n.SetBounds((65+$i*150),75,70,26);$gProperties.Controls.Add($n);$propNums+=,$n;$i++}
$propType=[System.Windows.Forms.ComboBox]::new();$propType.DropDownStyle='DropDownList';$propType.SetBounds(680,75,200,26);[void]$propType.Items.AddRange([object[]]@('Code128','Code39','EAN13','UPCA','Interleaved2of5','Codabar','QR','DataMatrix','PDF417'));$propType.SelectedIndex=0;$gProperties.Controls.Add($propType)
function ClampNum($control,$value){return [decimal][math]::Max([decimal]$control.Minimum,[math]::Min([decimal]$control.Maximum,[decimal]$value))}
$script:scene.Add_AfterSelect({try{$o=$script:scene.SelectedNode.Tag;$objName.Text=$o.Name;$objText.Text=if($o.Kind -eq 'Image'){$o.Image}else{$o.Text};$propNums[0].Value=ClampNum $propNums[0] $o.X;$propNums[1].Value=ClampNum $propNums[1] $o.Y;$propNums[2].Value=ClampNum $propNums[2] $o.Width;$propNums[3].Value=ClampNum $propNums[3] $o.Height;$propType.SelectedItem=$o.Symbology}catch{$status.Text='Select object: '+$_.Exception.Message}})
$applyProp=UiButton $design 'Apply selected object properties' 20 1340 275
$applyProp.Add_Click({try{$n=$script:scene.SelectedNode;if(!$n){throw 'Select an object'};$o=$n.Tag;$o.Name=$objName.Text;$o.X=[int]$propNums[0].Value;$o.Y=[int]$propNums[1].Value;$o.Width=[int]$propNums[2].Value;$o.Height=[int]$propNums[3].Value;$o.Symbology=$propType.Text;if($o.Kind -eq 'Image'){$o.Image=$objText.Text}else{$o.Text=$objText.Text};$n.Text=$o.Name;ProofScene;$status.Text='Object changes applied and canvas refreshed'}catch{$status.Text=$_.Exception.Message}})
function SceneNodes($nodes){
 $items=@();foreach($n in $nodes){$o=$n.Tag;$items+=,[pscustomobject]@{Kind=$o.Kind;Name=$o.Name;Text=$o.Text;X=$o.X;Y=$o.Y;Width=$o.Width;Height=$o.Height;Symbology=$o.Symbology;Image=$o.Image;Children=@(SceneNodes $n.Nodes)}};return $items
}
function RestoreNodes($nodes,$parent){foreach($o in $nodes){$n=[System.Windows.Forms.TreeNode]::new([string]$o.Name);$n.Tag=[pscustomobject]@{Kind=$o.Kind;Name=$o.Name;Text=$o.Text;X=[int]$o.X;Y=[int]$o.Y;Width=[int]$o.Width;Height=[int]$o.Height;Symbology=$o.Symbology;Image=$o.Image};[void]$parent.Add($n);RestoreNodes $o.Children $n.Nodes}}
function FlattenScene($nodes){$items=@();foreach($n in $nodes){if($n.Kind -eq 'Group'){$items+=@(FlattenScene $n.Children)}else{$items+=,$n}};return $items}
function ProofScene{
 $job=CurrentJob;$dw=[int]($job.Width*$job.DPI/25.4);$dh=[int]($job.Height*$job.DPI/25.4)
 if($dw -lt 80 -or $dh -lt 80 -or $dw*$dh -gt 5000000){throw 'Invalid label size'}
 $bmp=[System.Drawing.Bitmap]::new($dw,$dh);$g=[System.Drawing.Graphics]::FromImage($bmp);$warnings=[System.Collections.Generic.List[string]]::new()
 try{
  $g.Clear([System.Drawing.Color]::White)
  foreach($o in @(FlattenScene $job.Scene)){
   $x=[int]$o.X;$y=[int]$o.Y;$ow=[int]$o.Width;$oh=[int]$o.Height
   if($x -lt 0 -or $y -lt 0 -or $x+$ow -gt $dw -or $y+$oh -gt $dh){$warnings.Add($o.Name+' exceeds label bounds')}
   if($o.Kind -eq 'Text'){$g.DrawRectangle([System.Drawing.Pens]::LightGray,$x,$y,[math]::Max(1,$ow),[math]::Max(1,$oh));$font=[System.Drawing.Font]::new('Arial',10);try{$g.DrawString($(if($o.Text){[string]$o.Text}else{'[Text object]'}),$font,[System.Drawing.Brushes]::Black,[single]$x,[single]$y)}finally{$font.Dispose()}}
   elseif($o.Kind -eq 'Image' -and $o.Image){$img=NewScaledImage $o.Image ([math]::Max(1,$ow)) ([math]::Max(1,$oh)) 'Contain';try{$g.DrawImage($img,$x,$y)}finally{$img.Dispose()}}
   else{$g.DrawRectangle([System.Drawing.Pens]::Black,$x,$y,[math]::Max(1,$ow),[math]::Max(1,$oh));$g.DrawString(($o.Kind+': '+$o.Symbology),[System.Drawing.Font]::new('Arial',8),[System.Drawing.Brushes]::Black,[single]$x,[single]$y)}
  }
  # Highlight selected object after rendering all objects.
  if($script:scene.SelectedNode -and $script:scene.SelectedNode.Tag.Kind -ne 'Group'){
   $sel=$script:scene.SelectedNode.Tag;$pen=[System.Drawing.Pen]::new([System.Drawing.Color]::DodgerBlue,3)
   try{$g.DrawRectangle($pen,[int]$sel.X,[int]$sel.Y,[math]::Max(1,[int]$sel.Width),[math]::Max(1,[int]$sel.Height))}finally{$pen.Dispose()}
  }
  if($sceneCanvas.Image){$sceneCanvas.Image.Dispose()};$sceneCanvas.Image=[System.Drawing.Bitmap]::new($bmp)
  $sceneStatus.Text=('Media {0}x{1} mm / {2} DPI / {3}x{4} dots. {5}' -f $job.Width,$job.Height,$job.DPI,$dw,$dh,$(if($warnings.Count){$warnings -join '; '}else{'All object bounds fit'}))
 }finally{$g.Dispose();$bmp.Dispose()}
}

# Canvas interactions: click selects the uppermost object; drag stages X/Y.
# Changes become part of the scene only when Apply object changes is clicked.
$script:dragging=$false;$script:dragOffsetX=0;$script:dragOffsetY=0
function CanvasToDots([int]$mouseX,[int]$mouseY){
 $job=CurrentJob;$dw=[int]($job.Width*$job.DPI/25.4);$dh=[int]($job.Height*$job.DPI/25.4)
 if($dw -lt 1 -or $dh -lt 1){throw 'Invalid media size'}
 $scale=[math]::Min($sceneCanvas.ClientSize.Width/$dw,$sceneCanvas.ClientSize.Height/$dh)
 $renderW=$dw*$scale;$renderH=$dh*$scale
 $left=($sceneCanvas.ClientSize.Width-$renderW)/2;$top=($sceneCanvas.ClientSize.Height-$renderH)/2
 $px=[int][math]::Floor(($mouseX-$left)/$scale);$py=[int][math]::Floor(($mouseY-$top)/$scale)
 return @($px,$py)
}
function FindSceneNode($nodes,[int]$x,[int]$y){
 for($i=$nodes.Count-1;$i -ge 0;$i--){$n=$nodes[$i];$o=$n.Tag
  if($o.Kind -eq 'Group'){$hit=FindSceneNode $n.Nodes $x $y;if($hit){return $hit}}
  elseif($x -ge $o.X -and $x -le ($o.X+$o.Width) -and $y -ge $o.Y -and $y -le ($o.Y+$o.Height)){return $n}
 }
 return $null
}
$sceneCanvas.Add_MouseDown({
 if($_.Button -ne [System.Windows.Forms.MouseButtons]::Left){return}
 try{$xy=CanvasToDots $_.X $_.Y;$hit=FindSceneNode $script:scene.Nodes $xy[0] $xy[1]
  if($hit){$script:scene.SelectedNode=$hit;$script:dragging=$true;$script:dragOffsetX=$xy[0]-[int]$hit.Tag.X;$script:dragOffsetY=$xy[1]-[int]$hit.Tag.Y;$sceneCanvas.Capture=$true;ProofScene}
 }catch{$status.Text='Canvas selection: '+$_.Exception.Message}
})
$sceneCanvas.Add_MouseMove({
 if(!$script:dragging -or !$script:scene.SelectedNode){return}
 try{$xy=CanvasToDots $_.X $_.Y;$propNums[0].Value=[decimal][math]::Min(5000,[math]::Max(0,$xy[0]-$script:dragOffsetX));$propNums[1].Value=[decimal][math]::Min(5000,[math]::Max(0,$xy[1]-$script:dragOffsetY));$status.Text='Position staged. Click Apply selected object properties to commit.'}catch{}
})
$sceneCanvas.Add_MouseUp({$script:dragging=$false;$sceneCanvas.Capture=$false})
$sceneHint=UiLabel $design 'Canvas: click to select; drag to stage position; APPLY object changes to commit and redraw.' 320 1344 620

$proof.Add_Click({try{ProofScene}catch{$status.Text='Proof error: '+$_.Exception.Message}})

$gPrinter=UiGroup $printerPage 'Configured printers (one row per IP)' 12 12 930 360
$list=[System.Windows.Forms.Panel]::new();$list.AutoScroll=$true;$list.BorderStyle='FixedSingle';$list.SetBounds(12,28,900,315);$gPrinter.Controls.Add($list)
$script:checks=[System.Collections.ArrayList]::new();$script:indicators=[System.Collections.ArrayList]::new()
function AddRow($p){$i=$script:checks.Count;$y=8+$i*34;$cb=[System.Windows.Forms.CheckBox]::new();$cb.Text=('{0}  {1}:{2}  {3}' -f $p.Name,$p.Host,$p.Port,$p.DNS);$cb.Tag=$p;$cb.SetBounds(10,$y,450,26);$list.Controls.Add($cb);$label=UiLabel $list 'Not polled' 475 ($y+2) 230;$button=UiButton $list 'Test print' 725 $y 125;$button.Tag=$p;$button.Add_Click({$target=$this.Tag;try{if([int]$target.Port -lt 1){throw 'USB queue requires driver setup'};if([System.Windows.Forms.MessageBox]::Show(('Send one test label to '+$target.Host+'?'),'Confirm','YesNo') -ne 'Yes'){return};SendZpl $target.Host ([int]$target.Port) '^XA^PW800^LL400^FO30,40^A0N,40,40^FDPSGN-iLabelNet TEST^FS^XZ';LogJob ([guid]::NewGuid().ToString('N')) $target.Host 'TestSubmitted' 'PhysicalStatus=Unknown';$status.Text='Test submitted to '+$target.Host}catch{$status.Text='Test error: '+$_.Exception.Message}});[void]$script:checks.Add($cb);[void]$script:indicators.Add($label);$list.AutoScrollMinSize=[System.Drawing.Size]::new(0,($i+1)*34+15)}
foreach($p in $script:printers){AddRow $p}
$printerCount=UiLabel $printerPage ('Configured printer rows: '+$script:checks.Count) 20 440 400
function PollAll{for($i=0;$i -lt $script:checks.Count;$i++){$p=$script:checks[$i].Tag;$r=Probe $p.Host ([int]$p.Port);$script:indicators[$i].Text=$r;$script:indicators[$i].ForeColor=if($r -eq 'TCP reachable'){[System.Drawing.Color]::ForestGreen}else{[System.Drawing.Color]::Firebrick}}}
$poll=UiButton $printerPage 'Poll all' 20 390 160;$poll.Add_Click({PollAll;$status.Text='TCP probe complete; not print confirmation'})
$addName=UiBox $printerPage 210 392 170;$addName.Text='New printer';$addIp=UiBox $printerPage 395 392 170;$addIp.Text='192.168.1.100';$add=UiButton $printerPage 'Add IP:9100' 585 390 145
$add.Add_Click({try{$ip=$null;if(![Net.IPAddress]::TryParse($addIp.Text,[ref]$ip)){throw 'Invalid IP'};$p=[pscustomobject]@{Name=$addName.Text;Host=$addIp.Text;Port=9100};$script:printers=@($script:printers)+@($p);$script:printers|ConvertTo-Json -Depth 5|Set-Content -LiteralPath $printerPath -Encoding UTF8;AddRow $p;$printerCount.Text='Configured printer rows: '+$script:checks.Count;$status.Text='Printer added'}catch{$status.Text=$_.Exception.Message}})
$picture=[System.Windows.Forms.PictureBox]::new();$picture.SizeMode='Zoom';$picture.SetBounds(20,20,910,520);$picture.BorderStyle='FixedSingle';$previewPage.Controls.Add($picture)
$previewButton=UiButton $previewPage 'Preview raster image' 20 555 200
$exportZpl=UiButton $previewPage 'Export ZPL master' 235 555 200
$gJobs=UiGroup $jobPage 'Job settings' 12 12 930 130
UiLabel $gJobs 'Copies / printer' 15 35 130|Out-Null;$copies=[System.Windows.Forms.NumericUpDown]::new();$copies.Minimum=1;$copies.Maximum=10000;$copies.Value=1;$copies.SetBounds(150,32,100,26);$gJobs.Controls.Add($copies)
$save=UiButton $gJobs 'Save JSON' 280 30 140;$load=UiButton $gJobs 'Load JSON' 435 30 140;$print=UiButton $gJobs 'PRINT ZPL' 590 30 160
$status=[System.Windows.Forms.TextBox]::new();$status.Multiline=$true;$status.ReadOnly=$true;$status.ScrollBars='Vertical';$status.SetBounds(15,25,900,520);$diagPage.Controls.Add($status)
$footer=[System.Windows.Forms.Label]::new();$footer.Dock='Bottom';$footer.Height=26;$footer.BorderStyle='FixedSingle';$footer.Text='Ready';$form.Controls.Add($footer);$footer.BringToFront();$status.Add_TextChanged({$footer.Text=$status.Text.Split([char]10)[0]})
function CurrentJob{
 $items=@();foreach($o in $script:barcodes){$items+=,@{Type=$o.Type.Text;Value=$o.Data.Text;X=[int]$o.X.Value;Y=[int]$o.Y.Value;Height=[int]$o.Height.Value}}
 return @{Width=[int]$w.Text;Height=[int]$h.Text;DPI=[int]$dpi.Text;Text=$text.Text;Image=$image.Text;ImageX=[int]$imgNums[0].Value;ImageY=[int]$imgNums[1].Value;ImageWidth=[int]$imgNums[2].Value;ImageHeight=[int]$imgNums[3].Value;ImageFit=$fit.Text;QRValue=$qr.Text;BarcodeObjects=$items;Copies=[int]$copies.Value;Printers=@($script:checks|Where-Object Checked|ForEach-Object {$_.Tag.Host});Scene=@(SceneNodes $script:scene.Nodes);LabelStyle=[string]$script:appliedStyle;WarrantyExpiry=$(if($script:warrantyDateKnown){$script:warrantyDate.ToString('yyyy-MM-dd')}else{''})}
}
function BuildZpl($job){
 $dotsW=[int]($job.Width*$job.DPI/25.4);$dotsH=[int]($job.Height*$job.DPI/25.4)
 if($dotsW -lt 80 -or $dotsH -lt 80 -or $dotsW*$dotsH -gt 5000000){throw 'Invalid label size'}
 $z="^XA^PW$dotsW^LL$dotsH^LH0,0"
 if($job.LabelStyle -eq 'SYSTEM DATA'){
  $header='INGHAMS ENTERPRISES PTY LTD';$hx=[int][math]::Max(0,($dotsW-($header.Length*16))/2)
  # Double-struck font 0 text for a bold, centred header.
  $z+="^FO$hx,10^A0N,30,16^FD$header^FS^FO$($hx+1),10^A0N,30,16^FD$header^FS"
  if($job.WarrantyExpiry){
   $end=[datetime]::MinValue
   if([datetime]::TryParseExact([string]$job.WarrantyExpiry,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$end)){
    if($end.Date -lt (Get-Date).Date){$ex='EXPIRED';$exX=[int][math]::Max(0,($dotsW-($ex.Length*24))/2);$z+="^FO$exX,45^A0N,48,24^FD$ex^FS^FO$($exX+1),45^A0N,48,24^FD$ex^FS"}
   }
  }
 }
 if(@($job.Scene).Count -gt 0){foreach($o in @(FlattenScene $job.Scene)){if($o.Kind -eq 'Text'){$z+="^FO$($o.X),$($o.Y)^A0N,25,22^FD$(SafeZpl $o.Text)^FS"}elseif($o.Kind -eq 'Barcode'){$z+=BarcodeZpl $o.Symbology $o.Text ([int]$o.X) ([int]$o.Y) ([int]$o.Height)}elseif($o.Kind -eq 'Image' -and $o.Image){$im=NewScaledImage $o.Image ([int]$o.Width) ([int]$o.Height) 'Contain';try{$z+=ImageGfa $im ([int]$o.X) ([int]$o.Y)}finally{$im.Dispose()}}};return $z+'^XZ'}
 $y=if($job.LabelStyle -eq 'SYSTEM DATA'){105}else{20};foreach($line in ([string]$job.Text -split "`r?`n")){if($job.LabelStyle -eq 'SYSTEM DATA' -and $line -match '^DateOfPrint:'){$line='DateOfPrint: '+(Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')};if($line){$z+="^FO20,$y^A0N,25,22^FD$(SafeZpl $line)^FS"};$y+=30}
 # Only emit fields whose sections are visible in the applied style.
 if($job.LabelStyle -eq 'TEXT and BARCODES'){
  foreach($obj in $job.BarcodeObjects){$z+=BarcodeZpl $obj.Type $obj.Value ([int]$obj.X) ([int]$obj.Y) ([int]$obj.Height)}
  if($job.QRValue){$z+=BarcodeZpl 'QR' $job.QRValue 20 270 80}
 }
 if($job.LabelStyle -eq 'Text and images' -and $job.Image){$bmp=NewScaledImage $job.Image ([int]$job.ImageWidth) ([int]$job.ImageHeight) $job.ImageFit;try{$z+=ImageGfa $bmp ([int]$job.ImageX) ([int]$job.ImageY)}finally{$bmp.Dispose()}}
 return $z+'^XZ'
}

function PreviewSystemLabel($job){
 $pw=[int]($job.Width*$job.DPI/25.4);$ph=[int]($job.Height*$job.DPI/25.4)
 if($pw -lt 80 -or $ph -lt 80 -or $pw*$ph -gt 5000000){throw 'Invalid media dimensions'}
 $bmp=[System.Drawing.Bitmap]::new($pw,$ph);$g=[System.Drawing.Graphics]::FromImage($bmp)
 try{
  $g.Clear([System.Drawing.Color]::White)
  $header='INGHAMS ENTERPRISES PTY LTD';$hf=[System.Drawing.Font]::new('Arial',12,[System.Drawing.FontStyle]::Bold)
  try{$format=[System.Drawing.StringFormat]::new();$format.Alignment='Center';$g.DrawString($header,$hf,[System.Drawing.Brushes]::Black,[System.Drawing.RectangleF]::new(0,10,[single]$pw,45),$format)}finally{$hf.Dispose()}
  $y=58
  if($job.WarrantyExpiry){$end=[datetime]::ParseExact([string]$job.WarrantyExpiry,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture);if($end.Date -lt (Get-Date).Date){$f=[System.Drawing.Font]::new('Arial',20,[System.Drawing.FontStyle]::Bold);try{$format=[System.Drawing.StringFormat]::new();$format.Alignment='Center';$g.DrawString('EXPIRED',$f,[System.Drawing.Brushes]::Black,[System.Drawing.RectangleF]::new(0,[single]$y,[single]$pw,55),$format)}finally{$f.Dispose()};$y+=55}}
  $f=[System.Drawing.Font]::new('Arial',8);try{foreach($line in ([string]$job.Text -split "`r?`n")){$g.DrawString($line,$f,[System.Drawing.Brushes]::Black,10,[single]$y);$y+=20}}finally{$f.Dispose()}
  if($picture.Image){$picture.Image.Dispose()};$picture.Image=[System.Drawing.Bitmap]::new($bmp)
  $status.Text='System label preview created. Check media bounds and expiry.'
 }finally{$g.Dispose();$bmp.Dispose()}
}

$previewButton.Add_Click({try{$job=CurrentJob;if($job.LabelStyle -eq 'SYSTEM DATA'){PreviewSystemLabel $job;return};if(!$job.Image){throw 'Select an image to preview the exact ZPL raster scaling'};$bmp=NewScaledImage $job.Image $job.ImageWidth $job.ImageHeight $job.ImageFit;try{$out=Join-Path $root 'raster-preview.png';$bmp.Save($out,[System.Drawing.Imaging.ImageFormat]::Png);if($picture.Image){$picture.Image.Dispose()};$loaded=[System.Drawing.Image]::FromFile($out);try{$picture.Image=[System.Drawing.Bitmap]::new($loaded)}finally{$loaded.Dispose()};$status.Text='Raster preview matches ZPL bitmap scaling (Contain/Crop/Stretch).'}finally{$bmp.Dispose()}}catch{$status.Text='Preview error: '+$_.Exception.Message}})
$exportZpl.Add_Click({try{$fd=[System.Windows.Forms.SaveFileDialog]::new();$fd.Filter='ZPL|*.zpl';if($fd.ShowDialog() -eq 'OK'){BuildZpl (CurrentJob)|Set-Content -LiteralPath $fd.FileName -Encoding ASCII;$status.Text='ZPL master saved'}}catch{$status.Text='Export error: '+$_.Exception.Message}})
$save.Add_Click({try{$fd=[System.Windows.Forms.SaveFileDialog]::new();$fd.Filter='Job JSON|*.json';if($fd.ShowDialog() -eq 'OK'){CurrentJob|ConvertTo-Json -Depth 100|Set-Content -LiteralPath $fd.FileName -Encoding UTF8;$status.Text='Job saved: '+$fd.FileName}}catch{$status.Text='Save error: '+$_.Exception.Message}})
$load.Add_Click({try{$fd=[System.Windows.Forms.OpenFileDialog]::new();$fd.Filter='Job JSON|*.json';if($fd.ShowDialog() -eq 'OK'){$j=Get-Content -LiteralPath $fd.FileName -Raw|ConvertFrom-Json;if($j.WarrantyExpiry){$script:warrantyDateKnown=$true;$script:warrantyDate=[datetime]::ParseExact([string]$j.WarrantyExpiry,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture)}else{$script:warrantyDateKnown=$false};ShowWarrantyState;$script:scene.Nodes.Clear();if($j.Scene){RestoreNodes $j.Scene $script:scene.Nodes};if($j.LabelStyle -and $styleChoice.Items.Contains([string]$j.LabelStyle)){$styleChoice.SelectedItem=[string]$j.LabelStyle;SetDesignerStyle ([string]$j.LabelStyle)};$w.Text=[string]$j.Width;$h.Text=[string]$j.Height;$dpi.SelectedItem=[string]$j.DPI;$text.Text=$j.Text;$image.Text=$j.Image;$fit.SelectedItem=[string]$j.ImageFit;foreach($i in 0..3){$key=@('ImageX','ImageY','ImageWidth','ImageHeight')[$i];$imgNums[$i].Value=[decimal][math]::Max($(if($i -ge 2){1}else{0}),[math]::Min(5000,[int]$j.$key))};$qr.Text=$j.QRValue;$copies.Value=[decimal][math]::Max(1,[math]::Min(10000,[int]$j.Copies));$count.Value=[decimal](@($j.BarcodeObjects|Where-Object {$null -ne $_}).Count);for($i=0;$i -lt $script:barcodes.Count;$i++){$o=$script:barcodes[$i];$b=$j.BarcodeObjects[$i];$o.Type.SelectedItem=$b.Type;$o.Data.Text=$b.Value;$o.X.Value=[decimal]$b.X;$o.Y.Value=[decimal]$b.Y;$o.Height.Value=[decimal]$b.Height};foreach($cb in $script:checks){$cb.Checked=@($j.Printers) -contains $cb.Tag.Host}}}catch{$status.Text='Load error: '+$_.Exception.Message}})
$print.Add_Click({$id=[guid]::NewGuid().ToString('N');$sent=@();$script:logFailed=$false;try{$job=CurrentJob;$targets=@($script:checks|Where-Object Checked);if(!$targets.Count){throw 'Select printers'}
 # Validate every target before anything is sent, so a bad target cannot cause a partial submission.
 $usb=@($targets|Where-Object {[int]$_.Tag.Port -lt 1});if($usb.Count){throw ('USB queue not configured: '+(@($usb|ForEach-Object {$_.Tag.Name}) -join ', ')+'. Untick it before printing.')}
 $z=BuildZpl $job;if([System.Windows.Forms.MessageBox]::Show(('Send '+$job.Copies+' copies to '+$targets.Count+' printers?'),'Confirm print','YesNo') -ne 'Yes'){return};foreach($cb in $targets){$p=$cb.Tag;for($i=0;$i -lt $job.Copies;$i++){SendZpl $p.Host ([int]$p.Port) $z};$sent+=$p.Host;LogJob $id $p.Host 'TCP submitted' ('Copies='+$job.Copies+'; PhysicalStatus=Unknown')};$status.Text='Job '+$id+' submitted; verify physical output'+$(if($script:logFailed){' (WARNING: jobs.csv could not be written)'}else{''})}catch{$status.Text='Print error: '+$_.Exception.Message+$(if($sent.Count){' | Already submitted to: '+($sent -join ', ')+' - do not reprint those'}else{''});LogJob $id '' 'Error' $status.Text}})

function GetLocalSystemId{
 $info=[ordered]@{}
 $info['ComputerName']=$env:COMPUTERNAME
 $info['CurrentUser']=[Security.Principal.WindowsIdentity]::GetCurrent().Name
 $info['LoggedOnUsers']='Unavailable'
 try{$sessions=@(quser.exe 2>$null);if($sessions){$info['LoggedOnUsers']=($sessions -join '; ')}}catch{}
 $info['OS']='Unavailable';$info['Build']='Unavailable';$info['InstallDate']='Unavailable';$info['LastHotFix']='Unavailable'
 try{$os=Get-CimInstance Win32_OperatingSystem -ErrorAction Stop;$info['OS']=$os.Caption;$info['Build']=$os.Version+' / '+$os.BuildNumber;$info['InstallDate']=[string]$os.InstallDate}catch{}
 try{$hf=Get-HotFix|Sort-Object InstalledOn -Descending|Select-Object -First 1;$info['LastHotFix']=$hf.HotFixID+' '+$hf.InstalledOn}catch{}
 $info['DellServiceTag']='Unavailable';$info['DellFirmware']='Unavailable'
 try{$bios=Get-CimInstance Win32_BIOS;$info['DellServiceTag']=[string]$bios.SerialNumber;$info['DellFirmware']=[string]$bios.SMBIOSBIOSVersion}catch{}
 $info['Network']='Unavailable';$info['DNS']='Unavailable'
 try{$nic=Get-CimInstance Win32_NetworkAdapterConfiguration -Filter 'IPEnabled=True';$lines=@();$dns=@();foreach($n in $nic){$ips=@($n.IPAddress|Where-Object {$_ -match '^\d+\.\d+\.\d+\.\d+$'});$lines+=($n.Description+' | MAC '+$n.MACAddress+' | IP '+($ips -join ','));$dns+=@($n.DNSServerSearchOrder)};$info['Network']=$lines -join '; ';$info['DNS']=(@($dns|Where-Object {$_}|Select-Object -Unique) -join ', ')}catch{}
 $info['CPU']='Unavailable';$info['RAM_GB']='Unavailable';$info['ComputerModel']='Unavailable';$info['InternalDrives']='Unavailable'
 try{$cpu=Get-CimInstance Win32_Processor|Select-Object -First 1;$info['CPU']=[string]$cpu.Name}catch{}
 try{$cs=Get-CimInstance Win32_ComputerSystem;$info['ComputerModel']=([string]$cs.Manufacturer+' '+[string]$cs.Model);$info['RAM_GB']=[string][math]::Round(([double]$cs.TotalPhysicalMemory/1GB),1)}catch{}
 try{$drives=Get-CimInstance Win32_DiskDrive|Where-Object {$_.InterfaceType -ne 'USB'};$info['InternalDrives']=(@($drives|ForEach-Object {($_.Model+' ('+[math]::Round(([double]$_.Size/1GB),1)+' GB)')}) -join '; ')}catch{}
 $info['WarrantyExpiry']=if($script:warrantyDateKnown){$script:warrantyDate.ToString('yyyy-MM-dd')}else{'Not verified'}
 $info['WarrantyStatus']=if($script:warrantyDateKnown -and $script:warrantyDate.Date -lt (Get-Date).Date){'EXPIRED'}elseif($script:warrantyDateKnown){'In warranty by entered date'}else{'UNKNOWN'}
 $info['DateOfPrint']=(Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz') # refreshed when ZPL master is built
 return $info
}
function HarvestFile([string]$path){
 $ext=[IO.Path]::GetExtension($path).ToLowerInvariant()
 if($ext -notin @('.lbx','.lbf','.png','.jpg','.jpeg','.bmp','.tif','.tiff','.pdf')){throw 'Unsupported harvest file'}
 $file=Get-Item -LiteralPath $path;if($file.Length -gt 30MB){throw 'Harvest limit is 30 MB per file'}
 $output=[System.Collections.Generic.List[string]]::new();$output.Add('Source: '+$file.Name);$output.Add('Size: '+$file.Length+' bytes')
 if($ext -in @('.lbx','.lbf')){
  # Best-effort string extraction only: these may be proprietary or compressed formats.
  $bytes=[IO.File]::ReadAllBytes($path)
  $ascii=[Text.Encoding]::ASCII.GetString($bytes)
  foreach($match in [regex]::Matches($ascii,'[\x20-\x7e]{5,160}')){if($output.Count -ge 180){break};$output.Add($match.Value)}
  $unicode=[Text.Encoding]::Unicode.GetString($bytes)
  foreach($match in [regex]::Matches($unicode,'[\x20-\x7e]{5,160}')){if($output.Count -ge 300){break};$output.Add($match.Value)}
 }else{
  $tesseract=Get-Command tesseract.exe -ErrorAction SilentlyContinue
  if(!$tesseract){$output.Add('OCR unavailable: install Tesseract OCR and add it to PATH.');return ($output -join [Environment]::NewLine)}
  if($ext -eq '.pdf'){$output.Add('PDF OCR requires conversion to an image first.')}else{
   # PS 5.1 + EAP Stop turns redirected native stderr (Tesseract progress lines) into a terminating error.
   $ErrorActionPreference='Continue';$ocr=& $tesseract.Source $path stdout 2>$null;$code=$LASTEXITCODE;$ErrorActionPreference='Stop'
   if($code -ne 0){throw ('Tesseract exited with code '+$code)}
   $output.Add(($ocr -join [Environment]::NewLine))
  }
 }
 return ($output -join [Environment]::NewLine)
}
$gHarvest=UiGroup $harvestPage 'Template harvesting (local files only)' 12 12 930 270
$harvestBrowse=UiButton $gHarvest 'Choose scans / LBX / LBF' 15 28 225
$harvestList=[System.Windows.Forms.ListBox]::new();$harvestList.SetBounds(15,68,400,180);$gHarvest.Controls.Add($harvestList)
$harvestText=[System.Windows.Forms.TextBox]::new();$harvestText.Multiline=$true;$harvestText.ScrollBars='Both';$harvestText.WordWrap=$false;$harvestText.SetBounds(430,68,480,180);$gHarvest.Controls.Add($harvestText)
$harvestBrowse.Add_Click({$f=[System.Windows.Forms.OpenFileDialog]::new();$f.Multiselect=$true;$f.Filter='Templates and scans|*.lbx;*.lbf;*.png;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff;*.pdf';if($f.ShowDialog() -eq 'OK'){foreach($name in $f.FileNames){[void]$harvestList.Items.Add($name)}}})
$harvestRun=UiButton $gHarvest 'Harvest selected' 260 28 160
$harvestRun.Add_Click({try{if(!$harvestList.SelectedItem){throw 'Choose a file'};$harvestText.Text=HarvestFile ([string]$harvestList.SelectedItem)}catch{$harvestText.Text='Harvest error: '+$_.Exception.Message}})
$gSystem=UiGroup $harvestPage 'Local System ID label (explicit collection)' 12 295 930 330
$systemText=[System.Windows.Forms.TextBox]::new();$systemText.Multiline=$true;$systemText.ScrollBars='Vertical';$systemText.SetBounds(15,60,890,235);$gSystem.Controls.Add($systemText)
$collect=UiButton $gSystem 'Collect this PC' 15 24 170
$apply=UiButton $gSystem 'Use as label text' 205 24 175
$collect.Add_Click({try{$data=GetLocalSystemId;$systemText.Text=(($data.GetEnumerator()|ForEach-Object {$_.Key+': '+$_.Value}) -join [Environment]::NewLine);$status.Text='Local system ID collected. Review before saving or printing.'}catch{$status.Text='Collection error: '+$_.Exception.Message}})
$apply.Add_Click({try{$text.Text=$systemText.Text;$tabs.SelectedTab=$design;$status.Text='System ID copied to label text. Check dimensions before printing.'}catch{$status.Text='Use as label text: '+$_.Exception.Message}})


# Simple first-step style selector. Existing controls remain grouped and are shown only when relevant.
foreach($control in @($design.Controls)){$control.Top=$control.Top+105}
$gStyle=UiGroup $design '1. Start with a label style' 12 12 930 92
UiLabel $gStyle 'Label style' 15 38 100|Out-Null
$styleChoice=[System.Windows.Forms.ComboBox]::new();$styleChoice.DropDownStyle='DropDownList';$styleChoice.SetBounds(115,35,330,28)
[void]$styleChoice.Items.AddRange([object[]]@('SYSTEM DATA','TEXT ONLY','TEXT and BARCODES','Text and images','Rich Layout Designer'))
$styleChoice.SelectedIndex=1;$gStyle.Controls.Add($styleChoice)
$startStyle=UiButton $gStyle 'Start selected style' 465 33 190
$styleSummary=UiLabel $gStyle 'Choose a style, then Start. Rich Layout uses the object tree.' 665 37 250
$script:appliedStyle='TEXT ONLY'
function SetDesignerStyle([string]$choice){
 $script:appliedStyle=$choice
 $rich=$choice -eq 'Rich Layout Designer'
 $gText.Visible=($choice -in @('SYSTEM DATA','TEXT ONLY','TEXT and BARCODES','Text and images'))
 $gImage.Visible=$choice -eq 'Text and images'
 $gBar.Visible=$choice -eq 'TEXT and BARCODES'
 $gScene.Visible=$rich;$gProperties.Visible=$rich;$applyProp.Visible=$rich;$sceneHint.Visible=$rich
 # Reflow sections instead of leaving large gaps when a style hides controls.
 $gMedia.Top=116;$gWarranty.Visible=$choice -eq 'SYSTEM DATA';$gWarranty.Top=216
 if($rich){$gScene.Top=216;$gProperties.Top=708;$applyProp.Top=845;$sceneHint.Top=849}
 else{$gText.Top=if($choice -eq 'SYSTEM DATA'){325}else{216};$gImage.Top=438;$gBar.Top=438}

 $styleSummary.Text=if($rich){'Tree + canvas mode'}elseif($choice -eq 'SYSTEM DATA'){'Local system identity'}else{'Simple label mode'}
}

$script:warrantyDateKnown=$false;$script:warrantyDate=[datetime]::MinValue
$gWarranty=UiGroup $design 'Dell warranty: lookup and verified expiry' 12 325 930 105
UiLabel $gWarranty 'Service Tag' 12 32 100|Out-Null;$tagBox=UiBox $gWarranty 115 29 150
$lookup=UiButton $gWarranty 'Open Dell warranty' 280 27 190
UiLabel $gWarranty 'Expiry' 490 32 55|Out-Null
$expiryPicker=[System.Windows.Forms.DateTimePicker]::new();$expiryPicker.Format='Custom';$expiryPicker.CustomFormat='yyyy-MM-dd';$expiryPicker.SetBounds(550,29,150,26);$gWarranty.Controls.Add($expiryPicker)
$verifyExpiry=UiButton $gWarranty 'Use verified date' 715 27 175
$warrantyState=UiLabel $gWarranty 'Warranty: UNKNOWN until expiry is verified' 15 72 870
$lookup.Add_Click({try{
 $tag=$tagBox.Text.Trim()
 if($tag -notmatch '^[A-Za-z0-9]{5,12}$'){throw 'Enter a valid service tag (5-12 alphanumeric characters)'}
 # Dell warranty portal: user verifies expiry and enters it; no unsupported scraping.
 Start-Process 'https://www.dell.com/support/home/en-au/products/warranty'
 $status.Text=('Dell warranty portal opened for service tag '+$tag+'. Enter tag on Dell site, then record verified expiry date here.')
}catch{$status.Text='Warranty lookup: '+$_.Exception.Message}})
# Shared by Use verified date and Load JSON so the panel always matches what will print.
function ShowWarrantyState{
 if(!$script:warrantyDateKnown){$warrantyState.Text='Warranty: UNKNOWN until expiry is verified';$warrantyState.ForeColor=[System.Drawing.SystemColors]::ControlText;return}
 $expiryPicker.Value=$script:warrantyDate
 $warrantyState.Text=if($script:warrantyDate -lt (Get-Date).Date){'EXPIRED - warranty ended '+$script:warrantyDate.ToString('yyyy-MM-dd')}else{'Warranty expiry: '+$script:warrantyDate.ToString('yyyy-MM-dd')}
 $warrantyState.ForeColor=if($script:warrantyDate -lt (Get-Date).Date){[System.Drawing.Color]::Firebrick}else{[System.Drawing.Color]::ForestGreen}
 $warrantyState.Font=[System.Drawing.Font]::new('Segoe UI',10,[System.Drawing.FontStyle]::Bold)
}
$verifyExpiry.Add_Click({try{
 $script:warrantyDate=$expiryPicker.Value.Date;$script:warrantyDateKnown=$true
 ShowWarrantyState
}catch{$status.Text='Warranty date: '+$_.Exception.Message}})

$startStyle.Add_Click({
 try{
  $choice=[string]$styleChoice.SelectedItem
  if($choice -eq 'Rich Layout Designer'){
   if($script:scene.Nodes.Count -eq 0){AddSceneNode 'Text';$script:scene.SelectedNode.Tag.Text='LABEL';ProofScene}
  }else{
   if($script:scene.Nodes.Count -gt 0){
    if([System.Windows.Forms.MessageBox]::Show('Clear the rich object tree and use simple label fields?','Change label style','YesNo') -ne 'Yes'){return}
    $script:scene.Nodes.Clear()
   }
   if($choice -eq 'SYSTEM DATA'){
    $info=GetLocalSystemId
    $tagBox.Text=[string]$info['DellServiceTag']
    $text.Text=(($info.GetEnumerator()|ForEach-Object {$_.Key+': '+$_.Value}) -join [Environment]::NewLine)
    $status.Text='System data collected locally. Review before printing.'
   }
   if($choice -eq 'TEXT and BARCODES' -and [int]$count.Value -eq 0){$count.Value=1}
  }
  SetDesignerStyle $choice
 }catch{$status.Text='Style selection: '+$_.Exception.Message}
})
SetDesignerStyle 'TEXT ONLY'

$form.Add_Shown({try{ProofScene}catch{};try{PollAll}catch{$status.Text='Poll: '+$_.Exception.Message}})
[void]$form.ShowDialog()
}catch{$message=(Get-Date -Format o)+' '+($_|Out-String)+' '+$_.ScriptStackTrace;Add-Content -LiteralPath $startup -Value $message;[Console]::Error.WriteLine($message);exit 1}
