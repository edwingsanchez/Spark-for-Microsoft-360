// Outlook (clásico) vía COM con PowerShell.
const { execFile } = require('child_process');

const PRE = String.raw`$ErrorActionPreference='Stop'; [Console]::OutputEncoding=[Text.Encoding]::UTF8
$a=$env:SPARK_ARGS | ConvertFrom-Json
try { $ol=New-Object -ComObject Outlook.Application } catch { throw 'No se pudo abrir Outlook clásico (COM). Instala/abre Outlook de escritorio.' }
$ns=$ol.GetNamespace('MAPI')
$inv=[Globalization.CultureInfo]::InvariantCulture
function D($s){ [datetime]::ParseExact($s,'yyyyMMddHHmm',$inv) }
`;

function ps(body, args) {
  return new Promise((resolve, reject) => {
    const enc = Buffer.from(PRE + body, 'utf16le').toString('base64');
    execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', enc],
      { env: { ...process.env, SPARK_ARGS: JSON.stringify(args) }, maxBuffer: 20e6, timeout: 90000, windowsHide: true },
      (e, out, err) => {
        if (e) return reject(new Error((err || e.message).toString().split('\n')[0].slice(0, 300)));
        try { resolve(JSON.parse(out)); } catch { resolve(out.trim()); }
      });
  });
}
const dt = (s) => { const d = String(s).replace(/\D/g, '').padEnd(12, '0'); return d.slice(0, 12); };

exports.listEmails = (x) => ps(String.raw`
$f=$ns.GetDefaultFolder(6); $it=$f.Items; $it.Sort('[ReceivedTime]',$true)
$out=@(); $n=0; $scan=0
foreach($m in $it){
  if($n -ge $a.count -or $scan -ge 400){break}; $scan++
  if($m.Class -ne 43){continue}
  if($a.unread -and -not $m.UnRead){continue}
  if($a.query -and (($m.Subject+' '+$m.Body) -notlike ('*'+$a.query+'*'))){continue}
  $n++; $b=[string]$m.Body
  $out+=[pscustomobject]@{id=$m.EntryID;subject=$m.Subject;from=$m.SenderName;received=$m.ReceivedTime.ToString('s');unread=$m.UnRead;preview=$b.Substring(0,[Math]::Min(1200,$b.Length))}
}
ConvertTo-Json -InputObject @($out) -Depth 3 -Compress`, { count: Math.min(x.count || 10, 30), unread: !!x.unread_only, query: x.query || '' });

exports.readEmail = (x) => ps(String.raw`
$m=$ns.GetItemFromID($a.id); $b=[string]$m.Body
[pscustomobject]@{subject=$m.Subject;from=$m.SenderName;fromEmail=$m.SenderEmailAddress;to=$m.To;received=$m.ReceivedTime.ToString('s');attachments=@($m.Attachments | % {$_.FileName});body=$b.Substring(0,[Math]::Min(8000,$b.Length))} | ConvertTo-Json -Depth 3 -Compress`, { id: x.id });

exports.draft = (x) => ps(String.raw`
$nl=[Environment]::NewLine
if($a.replyTo){ $o=$ns.GetItemFromID($a.replyTo); $d=$o.Reply(); $d.Body=$a.body+$nl+$nl+$d.Body; if($a.subject){$d.Subject=$a.subject} }
else { $d=$ol.CreateItem(0); $d.To=$a.to; $d.Subject=$a.subject; $d.Body=$a.body }
$d.Save(); '{"ok":true,"nota":"Borrador guardado en Borradores de Outlook (no enviado)."}'`, { replyTo: x.reply_to_id || '', to: x.to || '', subject: x.subject || '', body: x.body });

exports.listEvents = (x) => ps(String.raw`
$it=$ns.GetDefaultFolder(9).Items; $it.IncludeRecurrences=$true; $it.Sort('[Start]')
$us=[Globalization.CultureInfo]::GetCultureInfo('en-US'); $s=D $a.from; $e=D $a.to
$r=$it.Restrict("[Start] >= '"+$s.ToString('g',$us)+"' AND [Start] <= '"+$e.ToString('g',$us)+"'")
$out=@(); $n=0
foreach($m in $r){ if($n -ge 60){break}; $n++; $out+=[pscustomobject]@{id=$m.EntryID;subject=$m.Subject;start=$m.Start.ToString('s');end=$m.End.ToString('s');location=$m.Location;organizer=$m.Organizer} }
ConvertTo-Json -InputObject @($out) -Depth 3 -Compress`, { from: dt(x.from), to: dt(x.to) });

exports.createEvent = (x) => ps(String.raw`
$p=$ol.CreateItem(1); $p.Subject=$a.subject; $p.Start=D $a.start; $p.End=D $a.end; $p.Location=$a.location; $p.Body=$a.body
$p.ReminderSet=$true; $p.ReminderMinutesBeforeStart=15
if($a.attendees -and @($a.attendees).Count -gt 0){ $p.MeetingStatus=1; foreach($t in @($a.attendees)){ [void]$p.Recipients.Add($t) } }
$p.Save(); [pscustomobject]@{ok=$true;id=$p.EntryID} | ConvertTo-Json -Compress`,
  { subject: x.subject, start: dt(x.start), end: dt(x.end), location: x.location || '', body: x.body || '', attendees: x.attendees || [] });

exports.updateEvent = (x) => ps(String.raw`
$p=$ns.GetItemFromID($a.id); $k=$a.PSObject.Properties.Name
if($k -contains 'subject'){$p.Subject=$a.subject}; if($k -contains 'start'){$p.Start=D $a.start}; if($k -contains 'end'){$p.End=D $a.end}
if($k -contains 'location'){$p.Location=$a.location}; if($k -contains 'body'){$p.Body=$a.body}
$p.Save(); '{"ok":true}'`,
  Object.fromEntries(Object.entries({ id: x.id, subject: x.subject, start: x.start && dt(x.start), end: x.end && dt(x.end), location: x.location, body: x.body }).filter(([, v]) => v !== undefined)));
