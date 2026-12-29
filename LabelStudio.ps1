#requires -Version 5.1
param([switch]$NoGui)
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$ErrorActionPreference='Stop'
$startupLog=Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'startup-errors.log'
try {
$root=Split-Path -Parent $MyInvocation.MyCommand.Path
$jobsDir=Join-Path $root 'Jobs';if(!(Test-Path $jobsDir)){[void](New-Item -ItemType Directory $jobsDir)}
$logFile=Join-Path $root 'print-jobs.csv'
$configFile=Join-Path $root 'printers.json'
$defaults=@(
 @{Name='LAN 200.60';Host='192.168.200.60';Port=9100;Mode='RAW'},@{Name='LAN 200.61';Host='192.168.200.61';Port=9100;Mode='RAW'},
 @{Name='LAN 73.34';Host='10.73.11.34';Port=9100;Mode='RAW'},@{Name='LAN 73.35';Host='10.73.11.35';Port=9100;Mode='RAW'},
 @{Name='LAN 76.34';Host='10.76.11.34';Port=9100;Mode='RAW'},@{Name='LAN 76.35';Host='10.76.11.35';Port=9100;Mode='RAW'},
 @{Name='USB01';Host='USB01';Port=0;Mode='WINDOWS'}
)
if(!(Test-Path $configFile)){ $defaults | ConvertTo-Json | Set-Content $configFile -Encoding UTF8 }
$script:printers=@(Get-Content $configFile -Raw | ConvertFrom-Json)
$sizes=[ordered]@{'25 x 15 mm'=@(25,15);'30 x 20 mm'=@(30,20);'38 x 25 mm'=@(38,25);'40 x 30 mm'=@(40,30);'50 x 25 mm'=@(50,25);'50 x 30 mm'=@(50,30);'50 x 50 mm'=@(50,50);'60 x 60 mm'=@(60,60);'60 x 90 mm'=@(60,90);'57 x 32 mm'=@(57,32);'60 x 40 mm'=@(60,40);'70 x 30 mm'=@(70,30);'75 x 50 mm'=@(75,50);'80 x 40 mm'=@(80,40);'89 x 36 mm'=@(89,36);'100 x 50 mm'=@(100,50);'100 x 75 mm'=@(100,75);'100 x 100 mm'=@(100,100);'102 x 152 mm'=@(102,152);'A6 105 x 148 mm'=@(105,148);'A5 148 x 210 mm'=@(148,210);'A4 210 x 297 mm'=@(210,297);'Receipt 58 x 100 mm'=@(58,100);'Receipt 80 x 150 mm'=@(80,150)}
$layouts=@('Text only','Text + Code128','Code128 only','Text + QR','QR only','Image only','Text + Image')
function MakeLabel([string]$text,[string]$layout,[string]$image,[int]$w,[int]$h,[int]$dpi){
 $pxW=[int][math]::Ceiling($w*$dpi/25.4);$pxH=[int][math]::Ceiling($h*$dpi/25.4)
 if($pxW -gt 5000 -or $pxH -gt 5000){throw 'Label too large at selected DPI'}
 $bmp=[System.Drawing.Bitmap]::new([int]$pxW,[int]$pxH);$g=[System.Drawing.Graphics]::FromImage($bmp)
 try {
  $g.Clear([System.Drawing.Color]::White);$g.SmoothingMode='HighQuality'
  $pad=[math]::Max(6,[int]($dpi/20));$font=[System.Drawing.Font]::new('Arial',[single][math]::Max(8,[math]::Min(22,$h/3)),[System.Drawing.FontStyle]::Bold,[System.Drawing.GraphicsUnit]::Point)
  try {
   $textHeight=[int]($pxH*0.35)
   if($layout -like '*Text*' -or $layout -eq 'Text only'){$g.DrawString($text,$font,[System.Drawing.Brushes]::Black,([System.Drawing.RectangleF]::new([single]$pad,[single]$pad,[single]($pxW-2*$pad),[single]$(if($layout -eq 'Text only'){$pxH-2*$pad}else{$textHeight}))))}
   if($layout -like '*Image*'){
    if(!(Test-Path -LiteralPath $image)){throw 'Choose an image file'}
    $img=[System.Drawing.Image]::FromFile($image)
    try{$top=if($layout -eq 'Image only'){$pad}else{$textHeight+$pad};$availH=$pxH-$top-$pad;$scale=[math]::Min(($pxW-2*$pad)/$img.Width,$availH/$img.Height);$dw=[int]($img.Width*$scale);$dh=[int]($img.Height*$scale);$g.DrawImage($img,[int](($pxW-$dw)/2),$top,$dw,$dh)}finally{$img.Dispose()}
   }
   if($layout -like '*Code128*' -or $layout -like '*QR*'){throw 'Barcode rendering requires a barcode library. Use the included ZPL Code128/QR output mode for compatible printers.'}
  }finally{$font.Dispose()}
 }finally{$g.Dispose()}
 return $bmp
}
function ZplText([string]$s){return ($s -replace '[\^~]',' ' -replace '[^\x20-\x7E]','?')}
function MakeZpl([string]$text,[string]$layout,[int]$w,[int]$h,[int]$dpi){
 $wd=[int]($w*$dpi/25.4);$hd=[int]($h*$dpi/25.4);$safe=ZplText $text
 $z="^XA^PW$wd^LL$hd^LH0,0^CI28"
 if($layout -like '*Text*' -or $layout -eq 'Text only'){$z+='^FO20,20^A0N,35,30^FB'+($wd-40)+',3,0,L,0^FD'+$safe+'^FS'}
 if($layout -like '*Code128*'){$y=if($layout -eq 'Code128 only'){20}else{[int]($hd*.4)};$z+="^FO20,$y^BY2,2,80^BCN,80,Y,N,N^FD$safe^FS"}
 if($layout -like '*QR*'){$y=if($layout -eq 'QR only'){20}else{[int]($hd*.4)};$z+="^FO20,$y^BQN,2,4^FDLA,$safe^FS"}
 if($layout -like '*Image*'){throw 'ZPL image embedding not implemented; choose Windows driver printing.'}
 return $z+'^XZ'
}
function SendRaw([string]$hostName,[int]$port,[string]$payload){
 $client=New-Object System.Net.Sockets.TcpClient
 try{$async=$client.BeginConnect($hostName,$port,$null,$null);if(!$async.AsyncWaitHandle.WaitOne(3000)){throw 'Connection timeout'};$client.EndConnect($async);$stream=$client.GetStream();try{$bytes=[System.Text.Encoding]::ASCII.GetBytes($payload);$stream.Write($bytes,0,$bytes.Length);$stream.Flush()}finally{$stream.Dispose()}}finally{$client.Dispose()}
}
function PrintBitmap([System.Drawing.Bitmap]$bitmap,[string]$printer,[int]$copies,[int]$w,[int]$h){
 $pd=New-Object System.Drawing.Printing.PrintDocument
 try{
  $pd.PrinterSettings.PrinterName=$printer
  if(!$pd.PrinterSettings.IsValid){throw "Windows printer not installed: $printer"}
  $pd.DefaultPageSettings.PaperSize=[System.Drawing.Printing.PaperSize]::new('Custom label',[int][math]::Round($w/25.4*100),[int][math]::Round($h/25.4*100))
  $pd.DefaultPageSettings.Margins=[System.Drawing.Printing.Margins]::new(0,0,0,0)
  $pd.add_PrintPage({param($sender,$e) $e.Graphics.DrawImage($bitmap,$e.PageBounds);$e.HasMorePages=$false}.GetNewClosure())
  for($i=0;$i -lt $copies;$i++){$pd.Print()}
 }finally{$pd.Dispose()}
}
if($NoGui){Write-Output "Configuration: $configFile";return}
function ExportJob([string]$format,[string]$target,[hashtable]$job){
 $ext=[IO.Path]::GetExtension($target).ToLowerInvariant()
 if($format -eq 'DOCX' -or $format -eq 'PDF'){
  $word=$null;$docObj=$null
  try{
   $word=New-Object -ComObject Word.Application;$word.Visible=$false
   $docObj=$word.Documents.Add();$sel=$word.Selection
   $sel.TypeText('PSGN-iLabelNet | Print Job Master');$sel.TypeParagraph()
   foreach($key in @('Name','Size','Layout','Text','Image','Copies','DPI','Protocol','Printers','Document')){$sel.TypeText(('{0}: {1}' -f $key,$job[$key]));$sel.TypeParagraph()}
   if($job.Image -and (Test-Path -LiteralPath $job.Image)){$sel.TypeParagraph();[void]$sel.InlineShapes.AddPicture($job.Image)}
   if($format -eq 'DOCX'){$docObj.SaveAs2($target,16)}else{$docObj.ExportAsFixedFormat($target,17)}
  }finally{if($docObj){$docObj.Close(0)};if($word){$word.Quit()};if($docObj){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($docObj)};if($word){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)}}
 }elseif($format -eq 'XLSX'){
  $excel=$null;$book=$null;$sheet=$null
  try{
   $excel=New-Object -ComObject Excel.Application;$excel.Visible=$false;$excel.DisplayAlerts=$false
   $book=$excel.Workbooks.Add();$sheet=$book.Worksheets.Item(1);$sheet.Name='Print Job'
   $sheet.Cells.Item(1,1)='PSGN-iLabelNet | Print Job Master';$sheet.Range('A1:B1').Font.Bold=$true
   $row=2;foreach($key in @('Name','Size','Layout','Text','Image','Copies','DPI','Protocol','Printers','Document')){$sheet.Cells.Item($row,1)=$key;$sheet.Cells.Item($row,2)=[string]$job[$key];$row++}
   $sheet.Columns.Item('A:B').AutoFit()|Out-Null;$book.SaveAs($target,51)
  }finally{if($book){$book.Close($false)};if($excel){$excel.Quit()};if($sheet){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet)};if($book){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)};if($excel){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)}}
 }else{throw 'Unsupported export format'}
}
function WriteJobLog([string]$result,[string]$details){
 $entry=[pscustomobject]@{Timestamp=(Get-Date).ToString('o');Result=$result;Details=$details}
 $entry|Export-Csv -Path $logFile -NoTypeInformation -Append -Encoding UTF8
}
# GUI v0.6: tabbed and section-contained controls
$form=[System.Windows.Forms.Form]::new();$form.Text='PSGN-iLabelNet v0.7';$form.ClientSize=[System.Drawing.Size]::new(960,680);$form.MinimumSize=[System.Drawing.Size]::new(820,620);$form.StartPosition='CenterScreen';$form.Font=[System.Drawing.Font]::new('Segoe UI',9)
$tabs=[System.Windows.Forms.TabControl]::new();$tabs.Dock='Fill';$form.Controls.Add($tabs)
foreach($name in @('Label Designer','Printers','Jobs & Export','Diagnostics','Subnet Scanner')){$page=[System.Windows.Forms.TabPage]::new();$page.Text=$name;$page.AutoScroll=$true;[void]$tabs.TabPages.Add($page)}
$design=$tabs.TabPages[0];$printerTab=$tabs.TabPages[1];$jobsTab=$tabs.TabPages[2];$diagTab=$tabs.TabPages[3];$scanTab=$tabs.TabPages[4]
function NewUiGroup($parent,[string]$title,[int]$x,[int]$y,[int]$w,[int]$h){$g=[System.Windows.Forms.GroupBox]::new();$g.Text=$title;$g.SetBounds($x,$y,$w,$h);$g.Anchor='Top,Left';$parent.Controls.Add($g);return $g}
function Caption($parent,[string]$text,[int]$x,[int]$y,[int]$w=130){$l=[System.Windows.Forms.Label]::new();$l.Text=$text;$l.AutoSize=$false;$l.SetBounds($x,$y,$w,24);$parent.Controls.Add($l);return $l}
function Field($parent,[int]$x,[int]$y,[int]$w){$t=[System.Windows.Forms.TextBox]::new();$t.SetBounds($x,$y,$w,25);$parent.Controls.Add($t);return $t}
function Button($parent,[string]$text,[int]$x,[int]$y,[int]$w){$b=[System.Windows.Forms.Button]::new();$b.Text=$text;$b.SetBounds($x,$y,$w,30);$parent.Controls.Add($b);return $b}
$gLayout=NewUiGroup $design 'Media and layout' 15 15 900 140
Caption $gLayout 'Label size' 15 32 90|Out-Null
$size=[System.Windows.Forms.ComboBox]::new();$size.DropDownStyle='DropDownList';$size.SetBounds(105,30,210,26);foreach($key in $sizes.Keys){[void]$size.Items.Add([string]$key)};$gLayout.Controls.Add($size)
Caption $gLayout 'Layout' 330 32 55|Out-Null
$layout=[System.Windows.Forms.ComboBox]::new();$layout.DropDownStyle='DropDownList';$layout.SetBounds(385,30,230,26);foreach($item in $layouts){[void]$layout.Items.Add($item)};$layout.SelectedIndex=0;$gLayout.Controls.Add($layout)
Caption $gLayout 'Width mm' 15 82 90|Out-Null;$width=Field $gLayout 105 80 90
Caption $gLayout 'Height mm' 220 82 90|Out-Null;$height=Field $gLayout 310 80 90
Caption $gLayout 'DPI' 435 82 40|Out-Null
$dpi=[System.Windows.Forms.ComboBox]::new();$dpi.DropDownStyle='DropDownList';$dpi.SetBounds(475,80,95,26);foreach($item in @('203','300','600')){[void]$dpi.Items.Add($item)};$dpi.SelectedIndex=0;$gLayout.Controls.Add($dpi)
$size.Add_SelectedIndexChanged({$dimensions=$sizes[[string]$size.SelectedItem];if($null -ne $dimensions -and $dimensions.Count -eq 2){$width.Text=[string]$dimensions[0];$height.Text=[string]$dimensions[1]}})
$size.SelectedItem='100 x 50 mm';$width.Text='100';$height.Text='50'
$gContent=NewUiGroup $design 'Label content' 15 170 900 165
Caption $gContent 'Text / barcode' 15 36 120|Out-Null;$text=Field $gContent 145 33 690;$text.Text='SAMPLE LABEL'
Caption $gContent 'Image' 15 79 120|Out-Null;$image=Field $gContent 145 76 585
$browse=Button $gContent 'Browse...' 745 73 110
$browse.Add_Click({$fd=[System.Windows.Forms.OpenFileDialog]::new();$fd.Filter='Images|*.png;*.jpg;*.jpeg;*.bmp';if($fd.ShowDialog() -eq 'OK'){$image.Text=$fd.FileName}})
Caption $gContent 'Copies / printer' 15 121 120|Out-Null
$copies=[System.Windows.Forms.NumericUpDown]::new();$copies.Minimum=1;$copies.Maximum=10000;$copies.Value=1;$copies.SetBounds(145,118,100,26);$gContent.Controls.Add($copies)
Caption $gContent 'Print mode' 290 121 90|Out-Null
$protocol=[System.Windows.Forms.ComboBox]::new();$protocol.DropDownStyle='DropDownList';$protocol.SetBounds(385,118,230,26);foreach($item in @('Windows driver','ZPL raw TCP 9100')){[void]$protocol.Items.Add($item)};$protocol.SelectedIndex=1;$gContent.Controls.Add($protocol)
$gActions=NewUiGroup $design 'Preview and printing' 15 350 900 90
$preview=Button $gActions 'Preview PNG' 20 32 170
$print=Button $gActions 'PRINT TO CHECKED PRINTERS' 215 32 250
$help=Caption $design 'Select printers in the Printers tab. ZPL supports Code128/QR; image layouts require Windows driver mode.' 20 455 890
$gPrinters=NewUiGroup $printerTab 'Printer destinations | Tick each destination independently' 15 15 900 365
$printerPanel=[System.Windows.Forms.Panel]::new();$printerPanel.SetBounds(12,28,875,320);$printerPanel.AutoScroll=$true;$printerPanel.BorderStyle='FixedSingle';$gPrinters.Controls.Add($printerPanel)
$script:checks=[System.Collections.Generic.List[System.Windows.Forms.CheckBox]]::new();$script:printerRows=[System.Collections.ArrayList]::new()
function TestPrinterPort($p){
 if([int]$p.Port -le 0){return 'USB / Windows queue'}
 $tcp=[System.Net.Sockets.TcpClient]::new()
 try{$ar=$tcp.BeginConnect([string]$p.Host,[int]$p.Port,$null,$null);if(!$ar.AsyncWaitHandle.WaitOne(900)){return 'Timeout'};$tcp.EndConnect($ar);return 'TCP reachable'}catch{return 'Unavailable'}finally{$tcp.Close()}
}
function AddPrinterRow($p){
 $idx=$script:printerRows.Count;$y=8+($idx*34)
 $cb=[System.Windows.Forms.CheckBox]::new();$cb.Text=('{0}  [{1}:{2}]' -f $p.Name,$p.Host,$p.Port);$cb.Tag=$p;$cb.SetBounds(12,$y,420,26);$printerPanel.Controls.Add($cb)
 $state=[System.Windows.Forms.Label]::new();$state.Text='Not checked';$state.SetBounds(445,$y+3,205,24);$printerPanel.Controls.Add($state)
 $btn=Button $printerPanel 'Test print' 665 $y 110
 $btn.Add_Click({
  $target=$this.Tag
  try{
   if([int]$target.Port -lt 1){throw 'USB queue: configure Windows printing first'}
   $answer=[System.Windows.Forms.MessageBox]::Show(('Send one ZPL test label to {0}?' -f $target.Host),'Confirm test print','YesNo','Question')
   if($answer -ne 'Yes'){return}
   $payload=MakeZpl ('PSGN-iLabelNet TEST '+(Get-Date -Format 'HH:mm:ss')) 'Text only' 100 50 203
   SendRaw ([string]$target.Host) ([int]$target.Port) $payload
   $status.Text='Test submitted to '+$target.Host+'; confirm output.';WriteJobLog 'Test submitted' $status.Text
  }catch{$status.Text='Test error: '+$_.Exception.Message;WriteJobLog 'Test error' $status.Text}
 });$btn.Tag=$p
 $script:checks.Add($cb);[void]$script:printerRows.Add([pscustomobject]@{Printer=$p;Indicator=$state})
 $printerPanel.AutoScrollMinSize=[System.Drawing.Size]::new(0,($idx+1)*34+12)
}
# Normalize JSON arrays and single-printer objects; never treat the collection as a scalar integer.
$raw=Get-Content -LiteralPath $configFile -Raw|ConvertFrom-Json
$script:printers=@($raw|ForEach-Object {$_}|Where-Object {$null -ne $_ -and $_.Host -and $_.Name})
foreach($p in $script:printers){AddPrinterRow $p}
function PollPrinters{
 foreach($entry in $script:printerRows){$result=TestPrinterPort $entry.Printer
  if($result -eq 'TCP reachable'){$entry.Indicator.Text=([string][char]0x2714)+' TCP reachable';$entry.Indicator.ForeColor=[System.Drawing.Color]::ForestGreen}
  elseif([int]$entry.Printer.Port -le 0){$entry.Indicator.Text='USB / queue';$entry.Indicator.ForeColor=[System.Drawing.Color]::DarkGoldenrod}
  else{$entry.Indicator.Text='X '+$result;$entry.Indicator.ForeColor=[System.Drawing.Color]::Firebrick}
 }
}
$gAdd=NewUiGroup $printerTab 'Add printer' 15 392 900 100
Caption $gAdd 'Name' 12 42 55|Out-Null;$newName=Field $gAdd 65 39 165
Caption $gAdd 'IP / Queue' 245 42 85|Out-Null;$newHost=Field $gAdd 330 39 220
Caption $gAdd 'Port' 565 42 40|Out-Null;$newPort=Field $gAdd 610 39 80;$newPort.Text='9100'
$add=Button $gAdd 'Add printer' 710 37 160
$add.Add_Click({try{$portValue=0;if(!$newName.Text.Trim() -or !$newHost.Text.Trim()){throw 'Name and host required'};if(![int]::TryParse($newPort.Text,[ref]$portValue) -or $portValue -lt 0 -or $portValue -gt 65535){throw 'Invalid port'};$p=[pscustomobject]@{Name=$newName.Text.Trim();Host=$newHost.Text.Trim();Port=$portValue;Mode='RAW'};$script:printers+=,$p;$script:printers|ConvertTo-Json -Depth 5|Set-Content -LiteralPath $configFile -Encoding UTF8;AddPrinterRow $p;$status.Text='Printer added: '+$p.Name}catch{$status.Text='Add printer: '+$_.Exception.Message}})
$gPoll=NewUiGroup $printerTab 'Connectivity' 15 505 900 82
$test=Button $gPoll 'Poll all IPs' 15 30 160
$printerInfo=Button $gPoll 'Windows queues' 190 30 170
$test.Add_Click({try{PollPrinters;$status.Text='Poll complete. Green means TCP reachable only.'}catch{$status.Text=$_.Exception.ToString()}})
$printerInfo.Add_Click({try{$status.Text=([string]::Join('; ',@([System.Drawing.Printing.PrinterSettings]::InstalledPrinters)))}catch{$status.Text=$_.Exception.Message}})

$printerStatus=Button $gPoll 'Query ZPL ~HS' 380 30 165
$printerStatus.Add_Click({
 try{
  $chosen=@($script:checks|Where-Object {$_.Checked});if($chosen.Count -ne 1){throw 'Tick exactly one printer for a status query'}
  $p=$chosen[0].Tag;if([int]$p.Port -le 0){throw 'TCP printer required'}
  $client=[System.Net.Sockets.TcpClient]::new()
  try{
   $a=$client.BeginConnect([string]$p.Host,[int]$p.Port,$null,$null)
   if(!$a.AsyncWaitHandle.WaitOne(1500)){throw 'Connection timeout'};$client.EndConnect($a)
   $stream=$client.GetStream();$stream.ReadTimeout=1500;$bytes=[Text.Encoding]::ASCII.GetBytes('~HS'+[char]10)
   $stream.Write($bytes,0,$bytes.Length);$buf=New-Object byte[] 2048
   $n=$stream.Read($buf,0,$buf.Length);$response=[Text.Encoding]::ASCII.GetString($buf,0,$n)
   $status.Text='Raw ZPL ~HS from '+$p.Host+': '+$response
  }finally{$client.Close()}
 }catch{$status.Text='Status query: '+$_.Exception.Message+' (not all ZPL devices support replies)'}
})

$gJobs=NewUiGroup $jobsTab 'Document source (reference only; direct source printing not implemented)' 15 15 900 110
$doc=Field $gJobs 15 45 725;$docBrowse=Button $gJobs 'Browse...' 755 42 120
$docBrowse.Add_Click({$fd=[System.Windows.Forms.OpenFileDialog]::new();$fd.Filter='Documents|*.docx;*.xlsx;*.pdf';if($fd.ShowDialog() -eq 'OK'){$doc.Text=$fd.FileName}})
$gSave=NewUiGroup $jobsTab 'Reusable job templates and specification exports' 15 145 900 110
$saveJob=Button $gSave 'Save JSON' 15 42 155;$loadJob=Button $gSave 'Load JSON' 190 42 155;$export=Button $gSave 'Export DOCX / XLSX / PDF' 365 42 245
function CurrentJob{
 $selected=@($script:checks|Where-Object {$_.Checked}|ForEach-Object {$_.Tag.Name})
 return @{Name='Label Job';Size=($width.Text+' x '+$height.Text+' mm');Width=$width.Text;Height=$height.Text;Layout=$layout.Text;Text=$text.Text;Image=$image.Text;Copies=[int]$copies.Value;DPI=$dpi.Text;Protocol=$protocol.Text;Printers=($selected -join ', ');SelectedPrinters=$selected;Document=$doc.Text}
}
$saveJob.Add_Click({try{$fd=[System.Windows.Forms.SaveFileDialog]::new();$fd.Filter='JSON|*.json';$fd.InitialDirectory=$jobsDir;if($fd.ShowDialog() -eq 'OK'){CurrentJob|ConvertTo-Json -Depth 6|Set-Content -LiteralPath $fd.FileName -Encoding UTF8;$status.Text='Saved '+$fd.FileName}}catch{$status.Text=$_.Exception.Message}})
$loadJob.Add_Click({try{$fd=[System.Windows.Forms.OpenFileDialog]::new();$fd.Filter='JSON|*.json';$fd.InitialDirectory=$jobsDir;if($fd.ShowDialog() -eq 'OK'){$j=Get-Content -LiteralPath $fd.FileName -Raw|ConvertFrom-Json;$width.Text=[string]$j.Width;$height.Text=[string]$j.Height;$layout.SelectedItem=[string]$j.Layout;$text.Text=[string]$j.Text;$image.Text=[string]$j.Image;$copies.Value=[decimal][math]::Max(1,[math]::Min(10000,[int]$j.Copies));$dpi.SelectedItem=[string]$j.DPI;$protocol.SelectedItem=[string]$j.Protocol;$doc.Text=[string]$j.Document;foreach($c in $script:checks){$c.Checked=(@($j.SelectedPrinters) -contains $c.Tag.Name)};$status.Text='Loaded '+$fd.FileName}}catch{$status.Text=$_.Exception.Message}})
$export.Add_Click({try{$fd=[System.Windows.Forms.SaveFileDialog]::new();$fd.Filter='Word|*.docx|Excel|*.xlsx|PDF|*.pdf';$fd.InitialDirectory=$jobsDir;if($fd.ShowDialog() -eq 'OK'){$fmt=@('DOCX','XLSX','PDF')[[int]$fd.FilterIndex-1];ExportJob $fmt $fd.FileName (CurrentJob);$status.Text='Exported job specification: '+$fd.FileName}}catch{$status.Text='Export error: '+$_.Exception.Message}})
$gDiag=NewUiGroup $diagTab 'Status and diagnostic messages' 15 15 900 280
$status=[System.Windows.Forms.TextBox]::new();$status.Multiline=$true;$status.ScrollBars='Vertical';$status.ReadOnly=$true;$status.SetBounds(15,35,865,215);$gDiag.Controls.Add($status)
Caption $diagTab 'Status is also shown in the window footer. TCP connectivity does not confirm a printed label.' 20 310 880|Out-Null
$footer=[System.Windows.Forms.Label]::new();$footer.Dock='Bottom';$footer.Height=26;$footer.BorderStyle='FixedSingle';$footer.Text='Ready';$form.Controls.Add($footer);$footer.BringToFront()
$status.Add_TextChanged({$footer.Text=$status.Text.Split([char]10)[0];if($footer.Text.Length -gt 130){$footer.Text=$footer.Text.Substring(0,130)+'...'}})
function Params{$w=0;$h=0;if(![int]::TryParse($width.Text,[ref]$w) -or ![int]::TryParse($height.Text,[ref]$h) -or $w -lt 10 -or $h -lt 10 -or $w -gt 500 -or $h -gt 500){throw 'Width and height must be 10 to 500 mm'};return @($w,$h)}
$preview.Add_Click({try{$wh=Params;$bmp=MakeLabel $text.Text $layout.Text $image.Text ([int]$wh[0]) ([int]$wh[1]) ([int]$dpi.Text);try{$path=Join-Path $root 'label-preview.png';$bmp.Save($path,[System.Drawing.Imaging.ImageFormat]::Png);$status.Text='Preview: '+$path;Start-Process $path}finally{$bmp.Dispose()}}catch{$status.Text='Preview error: '+$_.Exception.Message}})
$print.Add_Click({try{
 $chosen=@($script:checks|Where-Object {$_.Checked});if($chosen.Count -eq 0){throw 'Select at least one printer on the Printers tab'}
 $wh=Params;$count=[int]$copies.Value
 $jobId=[guid]::NewGuid().ToString('N')
 if($doc.Text.Trim()){throw 'Direct DOCX/XLSX/PDF source printing not implemented. Clear Document source to print the label.'}
 if($protocol.Text -eq 'ZPL raw TCP 9100'){
  $z=MakeZpl $text.Text $layout.Text ([int]$wh[0]) ([int]$wh[1]) ([int]$dpi.Text)
  foreach($c in $chosen){$p=$c.Tag;if([int]$p.Port -lt 1){throw 'No TCP port for '+$p.Name};for($i=0;$i -lt $count;$i++){SendRaw ([string]$p.Host) ([int]$p.Port) $z};WriteJobLog 'TCP submitted' ('Job='+$jobId+'; Printer='+$p.Host+'; Copies='+$count+'; PhysicalStatus=Unknown')}
 }else{
  $bmp=MakeLabel $text.Text $layout.Text $image.Text ([int]$wh[0]) ([int]$wh[1]) ([int]$dpi.Text)
  try{foreach($c in $chosen){PrintBitmap $bmp ([string]$c.Tag.Host) $count ([int]$wh[0]) ([int]$wh[1]);WriteJobLog 'Spool submitted' ('Job='+$jobId+'; Queue='+$c.Tag.Host+'; Copies='+$count+'; PhysicalStatus=Unknown')}}finally{$bmp.Dispose()}
 }
 $status.Text="Job $jobId submitted: $count copies to each of $($chosen.Count) printer(s). Confirm physical output."
}catch{$status.Text='Print error: '+$_.Exception.Message;WriteJobLog 'Error' $status.Text}})

# Subnet scanning is explicitly initiated, bounded to private IPv4 ranges, and never automatic.
$gScan=NewUiGroup $scanTab 'Authorized private IPv4 subnet scan (maximum 64 addresses)' 15 15 900 105
Caption $gScan 'CIDR' 12 42 55|Out-Null
$cidr=Field $gScan 70 39 210;$cidr.Text='192.168.200.0/28'
$scanButton=Button $gScan 'Scan subnet' 300 36 155
$addFound=Button $gScan 'Add selected as printer' 470 36 215
$scanResults=[System.Windows.Forms.TabControl]::new();$scanResults.SetBounds(15,140,900,435);$scanTab.Controls.Add($scanResults)
$scanNote=Caption $scanTab 'Ports: 22, 80, 443, 5900, 3389, 9100. Green/open means TCP reachable, not device identity.' 20 585 880
function GetSubnetHosts([string]$value){
 $parts=$value.Trim().Split('/');if($parts.Count -ne 2){throw 'Enter CIDR such as 192.168.200.0/28'}
 $addr=$null;if(![System.Net.IPAddress]::TryParse($parts[0],[ref]$addr) -or $addr.AddressFamily -ne [System.Net.Sockets.AddressFamily]::InterNetwork){throw 'IPv4 required'}
 $prefix=0;if(![int]::TryParse($parts[1],[ref]$prefix) -or $prefix -lt 26 -or $prefix -gt 30){throw 'Allowed subnet size: /26 through /30 (maximum 64 addresses)'}
 $oct=$addr.GetAddressBytes();$num=([uint64]$oct[0] -shl 24) -bor ([uint64]$oct[1] -shl 16) -bor ([uint64]$oct[2] -shl 8) -bor [uint64]$oct[3]
 $mask=([uint64]0xffffffff -shl (32-$prefix)) -band [uint64]0xffffffff;$base=$num -band $mask
 $first=[uint64]($base+1);$last=[uint64]($base+([math]::Pow(2,32-$prefix))-2)
 $hosts=@();for($n=$first;$n -le $last;$n++){$ip='{0}.{1}.{2}.{3}' -f (($n -shr 24) -band 255),(($n -shr 16) -band 255),(($n -shr 8) -band 255),($n -band 255);$hosts+=,$ip}
 # Restrict to RFC1918 ranges.
 foreach($ip in $hosts){$o=$ip.Split('.');$a=[int]$o[0];$b=[int]$o[1];if(!(($a -eq 10) -or ($a -eq 172 -and $b -ge 16 -and $b -le 31) -or ($a -eq 192 -and $b -eq 168))){throw 'Only RFC1918 private subnets may be scanned'}}
 return $hosts
}
function ProbePort([string]$ip,[int]$port){
 $c=[System.Net.Sockets.TcpClient]::new()
 try{$a=$c.BeginConnect($ip,$port,$null,$null);if(!$a.AsyncWaitHandle.WaitOne(120)){return $false};$c.EndConnect($a);return $true}catch{return $false}finally{$c.Close()}
}
$scanButton.Add_Click({
 $scanButton.Enabled=$false
 try{
  $hosts=@(GetSubnetHosts $cidr.Text)
  $page=[System.Windows.Forms.TabPage]::new();$page.Text=$cidr.Text.Trim();$page.Tag=$cidr.Text.Trim()
  $grid=[System.Windows.Forms.DataGridView]::new();$grid.Dock='Fill';$grid.ReadOnly=$true;$grid.AllowUserToAddRows=$false;$grid.SelectionMode='FullRowSelect';$grid.MultiSelect=$false;$grid.AutoSizeColumnsMode='Fill'
  foreach($col in @('IP','DNS','22','80','443','5900','3389','9100')){[void]$grid.Columns.Add($col,$col)}
  $page.Controls.Add($grid);[void]$scanResults.TabPages.Add($page);$scanResults.SelectedTab=$page
  $ports=@(22,80,443,5900,3389,9100)
  foreach($ip in $hosts){
   $open=@();foreach($port in $ports){$open+=,[bool](ProbePort $ip $port)}
   if($open -contains $true){
    $dns='';try{$dns=[System.Net.Dns]::GetHostEntry($ip).HostName}catch{}
    $cells=@($ip,$dns);foreach($isOpen in $open){$cells+=,$(if($isOpen){'Open'}else{'Closed'})}
    [void]$grid.Rows.Add([object[]]$cells)
   }
   [System.Windows.Forms.Application]::DoEvents()
  }
  $status.Text=('Scan complete: {0}, {1} hosts with open ports. No printer was added automatically.' -f $cidr.Text,$grid.Rows.Count)
 }catch{$status.Text='Scan error: '+$_.Exception.Message}finally{$scanButton.Enabled=$true}
})
$addFound.Add_Click({
 try{
  $page=$scanResults.SelectedTab;if(!$page){throw 'Run a scan first'}
  $grid=[System.Windows.Forms.DataGridView]$page.Controls[0];if(!$grid.CurrentRow){throw 'Select a discovered device'}
  $ip=[string]$grid.CurrentRow.Cells['IP'].Value
  if([string]$grid.CurrentRow.Cells['9100'].Value -ne 'Open'){throw 'Port 9100 is not open; cannot add as ZPL printer automatically'}
  if(@($script:printers|Where-Object {$_.Host -eq $ip}).Count -gt 0){throw 'Printer IP already configured'}
  $p=[pscustomobject]@{Name=('Discovered '+$ip);Host=$ip;Port=9100;Mode='RAW'}
  $script:printers+=,$p;$script:printers|ConvertTo-Json -Depth 5|Set-Content -LiteralPath $configFile -Encoding UTF8
  AddPrinterRow $p;$status.Text='Added printer '+$ip+'. Verify model and ZPL compatibility.'
 }catch{$status.Text='Add discovered printer: '+$_.Exception.Message}
})

$pollTimer=[System.Windows.Forms.Timer]::new();$pollTimer.Interval=60000
$pollTimer.Add_Tick({$pollTimer.Stop();try{PollPrinters}catch{$status.Text='Polling: '+$_.Exception.Message}finally{$pollTimer.Start()}})
$form.Add_Shown({try{PollPrinters}catch{$status.Text='Polling: '+$_.Exception.Message};$pollTimer.Start()})
$form.Add_FormClosed({$pollTimer.Stop();$pollTimer.Dispose()})
[void]$form.ShowDialog()

}catch{
 $details=(Get-Date -Format o)+' | '+($_ | Out-String)+' | '+$_.ScriptStackTrace
 try{Add-Content -LiteralPath $startupLog -Value $details -Encoding UTF8}catch{}
 [Console]::Error.WriteLine($details)
 exit 1
}
