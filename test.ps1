$ErrorActionPreference='Stop'
$script:seq=0
function Invoke-Request($method,$params=@{}) {
    $script:seq++
    $request=@{id=$script:seq;method=$method;params=$params;jsonrpc='2.0'} | ConvertTo-Json -Compress -Depth 8
    $raw=$request | & "$PSScriptRoot\OutlookMcp.exe" | Out-String
    $reply=$raw | ConvertFrom-Json
    if(!$reply -or $reply.id -ne $script:seq -or $reply.error){throw "RPC failed $method"}
    return $reply.result
}
function Read-Tool($name,$fields=@{},[switch]$negative){
    $res=Invoke-Request 'tools/call' @{name=$name;arguments=$fields}
    if($negative){ if(!$res.isError){throw "Invalid request accepted by $name"}; return }
    if($res.isError){throw "$name failed $($res.content[0].text)"}
    return ($res.content[0].text | ConvertFrom-Json)
}
$init=Invoke-Request initialize @{protocolVersion='2025-06-18';capabilities=@{};clientInfo=@{name='test';version='1'}}
if($init.protocolVersion -ne '2025-06-18'){throw 'initialize'}
$null=Invoke-Request ping
$tools=(Invoke-Request 'tools/list').tools
if($tools.Count -ne 6 -or ($tools | Where-Object {!$_.annotations.readOnlyHint})){throw 'discovery'}
$status=Read-Tool outlook_status
Write-Output "Handshake, discovery, Outlook $($status.version), worker $($status.pid), $($status.zone) OK"
$roots=@(Read-Tool list_folders)
if(!$roots.Count){throw 'No stores'}
$children=@(Read-Tool list_folders @{folder=$roots[0].id})
Write-Output "Stores $($roots.Count), child folders $($children.Count)"
$page=Read-Tool list_mail @{limit=3}
if(!$page.messages.Count){throw 'No mail to verify'}
$m=$page.messages[0]
$detail=Read-Tool get_mail @{id=$m.id;max_chars=80}
if($detail.subject -ne $m.subject -or $detail.body.Length -gt 80 -or $detail.unread -ne $m.unread){throw 'mail mismatch'}
$check=Read-Tool list_mail @{limit=3}
if(($check.messages | Where-Object id -eq $m.id).unread -ne $m.unread){throw 'read state changed'}
$second=Read-Tool list_mail @{offset=$page.next_offset;limit=1}
if($second.messages[0].id -in $page.messages.id){throw 'paging'}
Write-Output 'Mail list, bounded body, unread state and paging OK'
$today=Get-Date
$range=@{start=$today.AddDays(-14).ToString('yyyy-MM-dd');end=$today.AddDays(14).ToString('yyyy-MM-dd');limit=500}
$events=(Read-Tool list_events $range).events
if(!$events.Count){throw 'No events to verify'}
foreach($rec in @($false,$true)){
    $event=$events | Where-Object recurring -eq $rec | Select-Object -First 1
    if($event){
        $detail=Read-Tool get_event @{id=$event.id;max_chars=40}
        if($detail.start -ne $event.start -or $detail.subject -ne $event.subject -or $detail.body.Length -gt 40){throw 'event mismatch'}
        Write-Output "Event detail recurring=$rec OK"
    }
}
Read-Tool list_events @{start='2026-01-01';end='2027-01-01'} -negative
Read-Tool list_mail @{limit=0} -negative
Read-Tool get_mail @{id='invalid'} -negative
Read-Tool send_mail @{} -negative
if((Read-Tool outlook_status).pid -ne $status.pid){throw 'Worker changed'}
Write-Output "PASS $script:seq requests, $($events.Count) events, negative cases and persistence OK"
