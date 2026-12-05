# Windows PowerPoint COM only. REVIEW_ONLY; no template-lock bypass. Requires local Office.
# https://learn.microsoft.com/en-us/office/vba/api/powerpoint.sequence.addeffect
param([Parameter(Mandatory=$true)][string]$InputPptx,[Parameter(Mandatory=$true)][string]$Plan,[Parameter(Mandatory=$true)][string]$OutputPptx,[Parameter(Mandatory=$true)][string]$Report)
$ErrorActionPreference='Stop'
$source=(Resolve-Path -LiteralPath $InputPptx).Path
$out=[IO.Path]::GetFullPath($OutputPptx);$reportPath=[IO.Path]::GetFullPath($Report)
if ([IO.Path]::GetExtension($source) -ne '.pptx' -or [IO.Path]::GetExtension($out) -ne '.pptx' -or (Test-Path -LiteralPath $out) -or (Test-Path -LiteralPath $reportPath)) {throw 'Require new separate PPTX and report paths'}
$j=Get-Content -LiteralPath $Plan -Raw -Encoding UTF8 | ConvertFrom-Json
$hash=(Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash.ToLowerInvariant()
if($j.schema -ne 'apex58-office-animation-v1' -or $j.scope -ne 'UNLOCKED_REVIEW_ONLY' -or $j.input_sha256 -ne $hash -or @($j.effects).Count -lt 1){throw 'Invalid or unbound plan; locked templates forbidden'}
$app=$null;$deck=$null;$check=$null;$effects=@();$seen=@{};$slides=@{}
try {
 $app=New-Object -ComObject PowerPoint.Application
 $deck=$app.Presentations.Open($source,-1,0,0)
 foreach($e in $j.effects){
  $i=[int]$e.slide;$sid=[int]$e.shape_id;$d=[double]$e.duration;$delay=[double]$e.delay
  if($i -lt 1 -or $i -gt $deck.Slides.Count -or $sid -lt 1 -or $d -lt 0.1 -or $d -gt 5 -or $delay -lt 0 -or $delay -gt 10 -or $e.effect -ne 'fade'){throw 'Invalid effect scope'}
  $key="$i/$sid";if($seen.ContainsKey($key)){throw 'Duplicate effect target'};$seen[$key]=$true
  $s=$deck.Slides.Item($i);$seq=$s.TimeLine.MainSequence
  if(-not $slides.ContainsKey($i)){if($seq.Count -ne 0 -or $s.TimeLine.InteractiveSequences.Count -ne 0){throw 'Existing animation must be preserved; use separate manual route'};$slides[$i]=0}
  $shape=$null;foreach($candidate in $s.Shapes){if($candidate.Id -eq $sid){$shape=$candidate;break}}
  if($null -eq $shape -or $shape.Name -cne $e.shape_name -or @($j.protected_shape_keys) -contains $key){throw 'Shape identity mismatch or protected target'}
  # msoAnimEffectFade=10, msoAnimateLevelNone=0, msoAnimTriggerAfterPrevious=3
  $f=$seq.AddEffect($shape,10,0,3,-1);$f.Timing.Duration=$d;$f.Timing.TriggerDelayTime=$delay
  $slides[$i]++;$effects+= [pscustomobject]@{slide=$i;shape_id=$sid;shape_name=$shape.Name;sequence_index=$slides[$i];duration=$d;delay=$delay}
 }
 $deck.SaveCopyAs($out,24);$deck.Close();$deck=$null
 $check=$app.Presentations.Open($out,-1,0,0)
 foreach($e in $effects){$seq=$check.Slides.Item($e.slide).TimeLine.MainSequence;$f=$seq.Item($e.sequence_index);if($f.Shape.Name -cne $e.shape_name -or $f.Shape.Id -ne $e.shape_id -or $f.EffectType -ne 10 -or $f.Timing.TriggerType -ne 3 -or [Math]::Abs($f.Timing.Duration-$e.duration) -gt 0.02 -or [Math]::Abs($f.Timing.TriggerDelayTime-$e.delay) -gt 0.02){throw 'Persisted effect verification failed'}}
 if((Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash.ToLowerInvariant() -ne $hash){throw 'Original changed'}
 @{status='REVIEW_ONLY';input_sha256=$hash;output_sha256=(Get-FileHash -LiteralPath $out -Algorithm SHA256).Hash.ToLowerInvariant();effects=$effects;limitations='Native COM effect persistence check only. Actual slideshow playback, master and object protection, all baseline gates required.'}|ConvertTo-Json -Depth 8|Set-Content -LiteralPath $reportPath -Encoding UTF8
} finally {if($null -ne $check){$check.Close()};if($null -ne $deck){$deck.Close()};if($null -ne $app){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}}
