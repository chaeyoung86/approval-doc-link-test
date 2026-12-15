<#
  결재문서 연결 — 테스트 서버  (2026-12-11)
  ─────────────────────────────────────────────────────────────
  무엇:  회사 그룹웨어 기안용지의 첨부파일 칸에 [결재문서 연결] 기능을 넣으면 어떻게 될지 미리 써 보는 시험용 화면
  켜기:  이 폴더의 '테스트켜기.bat' 더블클릭 → 브라우저에서 http://localhost:8091
  DB  :  ERP 서버 KMS_NE (회사 그룹웨어 DB) 를 **조회(SELECT)만** 함. 어떤 표에도 쓰지 않음.
         GBA01M00 = 결재문서 (DocStatus 'F' = 결재 완료), GBA02M00 = 결재선, GBD01M10 = 문서 종류
  접속:  이 PC 에서만 열림 (localhost). 다른 PC 에서는 안 열림.
#>
param([int]$Port = 8091)
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$LogFile = Join-Path $Root 'test.log'
function Log($m) { $line = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '  ' + $m; Write-Host $line; Add-Content -Path $LogFile -Value $line -Encoding UTF8 }

# ── DB 접속 (저장된 로그인 사용, 비밀번호는 화면·파일에 남기지 않음) ──
$loginPath = @((Join-Path $env:APPDATA 'ERP-DB\login.xml')) + @(Get-ChildItem (Join-Path $env:LOCALAPPDATA 'Packages') -Directory -Filter 'Claude_*' -ErrorAction SilentlyContinue | ForEach-Object { Join-Path $_.FullName 'LocalCache\Roaming\ERP-DB\login.xml' }) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $loginPath) { throw 'ERP 저장 로그인(login.xml)을 찾지 못했어요. C:\Users\Public\ERP-DB\ERP-DB-save-login.bat 로 다시 저장해 주세요.' }
$login = Import-Clixml -Path $loginPath
# ApplicationIntent=ReadOnly : 읽기 전용 접속이라는 표시
$Cs = "Server=192.168.2.148,1433;Database=KMS_NE;User ID=$($login.UserName);Password=$($login.GetNetworkCredential().Password);Connect Timeout=15;ApplicationIntent=ReadOnly"
$login = $null

function Db-Rows($sql, $params) {
  if ($sql -notmatch '^\s*(SET NOCOUNT ON;\s*)?(WITH|SELECT)\b') { throw '조회(SELECT)만 할 수 있어요.' }
  $cn = New-Object System.Data.SqlClient.SqlConnection $Cs; $cn.Open()
  try {
    $c = $cn.CreateCommand(); $c.CommandText = $sql; $c.CommandTimeout = 30
    if ($params) { foreach ($k in $params.Keys) { [void]$c.Parameters.AddWithValue($k, $params[$k]) } }
    $t = New-Object System.Data.DataTable; $t.Load($c.ExecuteReader()); return ,$t
  } finally { $cn.Close() }
}

Add-Type -AssemblyName System.Web.Extensions
Add-Type -AssemblyName System.Web
$JS = New-Object System.Web.Script.Serialization.JavaScriptSerializer; $JS.MaxJsonLength = 33554432
function D($v) { if ($v -is [DateTime]) { return $v.ToString('yyyy-MM-dd HH:mm') } ; return '' }
function S($v) { if ($v -is [DBNull] -or $null -eq $v) { return '' } ; return ([string]$v).Trim() }

# 이 사람이 볼 수 있는 결재완료 문서 조건 (기안자 / 결재선 / 수신·참조 에 들어 있는 문서만)
#   RecepList·ReferList 모양: 'U:사번:이름,U:사번:이름'  (부서 단위 'G:' 수신은 테스트에서 뺌)
$Visible = @"
a.DocStatus = 'F' AND (
  a.UserId = @uid
  OR EXISTS (SELECT 1 FROM GBA02M00 b WHERE b.DocId = a.DocId AND (b.UserId = @uid OR b.D_userid = @uid OR b.PersonUserId = @uid))
  OR ',' + ISNULL(a.RecepList,'') + ',' LIKE '%U:' + @uid + ':%'
  OR ',' + ISNULL(a.ReferList,'') + ',' LIKE '%U:' + @uid + ':%' )
"@

function Check-Uid($u) { if ($u -notmatch '^[A-Za-z0-9]{2,20}$') { throw '사번 모양이 아니에요.' } ; return $u.ToUpper() }

# 문서 종류 = 실제 양식 이름 (GBD02M00.FormName, 문서의 FormId 로 찾음)
#   GBD01M10(기안서/근태/품의…)은 큰 분류라 지출결의서가 '품의'로 보였음 → 양식 이름으로 바꿈 (2026-12-11)
#   이름이 같은 양식은 하나로 묶음: 지출결의서(3·4), 결의서(17·18·19·20)
$Forms = @{}
foreach ($f in (Db-Rows "SELECT FormId, FormName FROM GBD02M00" $null).Rows) {
  $nm = (S $f.FormName)
  if ($nm -match '^\S(\s+\S)+$') { $nm = $nm -replace '\s', '' } else { $nm = $nm -replace '\s+', ' ' }   # '기        안        서' → '기안서'
  $Forms[[int]$f.FormId] = $nm
}
function Form-Name($fid) { $k = [int]$fid; if ($Forms.ContainsKey($k)) { return $Forms[$k] } ; return '' }

function Api-Me($q) {
  $uid = Check-Uid $q['uid']
  $r = Db-Rows "SELECT COALESCE((SELECT TOP 1 UserName FROM GBA01M00 WHERE UserId=@uid AND ISNULL(UserName,'')<>'' ORDER BY DocId DESC), (SELECT TOP 1 userName FROM GBA02M00 WHERE UserId=@uid AND ISNULL(userName,'')<>'' ORDER BY DocId DESC), '') nm" @{ '@uid' = $uid }
  # 내가 볼 수 있는 문서의 양식별 건수 → 많은 순서로 정렬
  $cnt = @{}
  foreach ($c in (Db-Rows "SELECT a.FormId fid, COUNT(*) c FROM GBA01M00 a WHERE $Visible GROUP BY a.FormId" @{ '@uid' = $uid }).Rows) {
    $n = Form-Name $c.fid; if (-not $n) { $n = '(양식 없음)' } ; $cnt[$n] = [int]$cnt[$n] + [int]$c.c
  }
  $types = @($cnt.GetEnumerator() | Sort-Object @{ e = { $_.Value }; Descending = $true }, @{ e = { $_.Key } } | ForEach-Object { @{ id = [string]$_.Key; name = [string]$_.Key; count = [int]$_.Value } })
  return @{ uid = $uid; name = $(if ($r.Rows.Count) { S $r.Rows[0].nm } else { '' }); types = $types }
}

function Api-Docs($q) {
  $uid = Check-Uid $q['uid']
  $p = @{ '@uid' = $uid }
  $where = $Visible
  $from = S $q['from']; $to = S $q['to']
  if ($from -match '^\d{4}-\d{2}-\d{2}$') { $where += " AND a.AppCompDate >= @from"; $p['@from'] = [DateTime]::Parse($from) }
  if ($to -match '^\d{4}-\d{2}-\d{2}$') { $where += " AND a.AppCompDate < DATEADD(day,1,@to)"; $p['@to'] = [DateTime]::Parse($to) }
  # 종류 = 양식 이름. 같은 이름의 양식 번호를 모두 찾아 IN (...) 으로 (번호는 서버가 가진 목록에서만 나옴)
  $type = S $q['type']
  if ($type) {
    $fids = @($Forms.Keys | Where-Object { $Forms[$_] -eq $type } | Sort-Object)
    if (-not $fids.Count) { $fids = @(-1) }
    $names = @(); for ($i = 0; $i -lt $fids.Count; $i++) { $names += "@f$i"; $p["@f$i"] = [int]$fids[$i] }
    $where += " AND a.FormId IN (" + ($names -join ',') + ")"
  }
  $mine = S $q['mine']; if ($mine -eq '1') { $where += " AND a.UserId = @uid" }
  $kw = S $q['q']
  if ($kw) {
    if ($kw.Length -gt 50) { $kw = $kw.Substring(0, 50) }
    $kw = $kw -replace '([\[%_])', '[$1]'   # LIKE 특수문자 그대로 찾기
    $where += " AND (a.Title LIKE @kw OR a.Doc_num_gbn2 LIKE @kw OR a.UserName LIKE @kw)"; $p['@kw'] = '%' + $kw + '%'
  }
  $page = 1; if ((S $q['page']) -match '^\d{1,4}$') { $page = [math]::Max(1, [int]$q['page']) }
  $size = 15; $p['@lo'] = ($page - 1) * $size + 1; $p['@hi'] = $page * $size
  $sql = @"
SET NOCOUNT ON;
WITH x AS (
  SELECT a.DocId, a.Title, a.Doc_num_gbn2, a.UserId, a.UserName, a.CreateDate, a.AppCompDate, a.FormId,
         ROW_NUMBER() OVER (ORDER BY a.AppCompDate DESC, a.DocId DESC) rn, COUNT(*) OVER () total
  FROM GBA01M00 a
  WHERE $where )
SELECT * FROM x WHERE rn BETWEEN @lo AND @hi ORDER BY rn
"@
  $rows = Db-Rows $sql $p
  $total = 0; if ($rows.Rows.Count) { $total = [int]$rows.Rows[0].total }
  return @{ page = $page; size = $size; total = $total; rows = @($rows.Rows | ForEach-Object {
    @{ id = ([decimal]$_.DocId).ToString(); title = S $_.Title; no = S $_.Doc_num_gbn2; type = [string](Form-Name $_.FormId); drafter = S $_.UserName; drafterId = S $_.UserId; created = D $_.CreateDate; done = D $_.AppCompDate } }) }
}

function Api-Doc($q) {
  $uid = Check-Uid $q['uid']
  $id = S $q['id']; if ($id -notmatch '^\d{1,18}$') { throw '문서 번호 모양이 아니에요.' }
  $p = @{ '@uid' = $uid; '@id' = [decimal]$id }
  # 연결문서로 받은 경우: 내가 기안자·결재자인 (테스트) 상신 문서에 이 문서가 연결돼 있으면 원래 권한이 없어도 볼 수 있음
  $via = S $q['via']; $byLink = $false
  if ($via) { $t = Find-TestDoc $via; if ($t -and (Is-Party $t $uid) -and (@($t.links | ForEach-Object { $_.id }) -contains $id)) { $byLink = $true } }
  $cond = $(if ($byLink) { "a.DocStatus = 'F'" } else { $Visible })
  # 그룹웨어 원본 결재문서 화면의 항목: 문서번호·기안일자·기안부서·기안자·보존기간(GBD01M00)·보안등급·결재라인·협조라인·수신/참조·제목
  $d = Db-Rows "SELECT a.DocId, a.Title, a.Doc_num_gbn2, a.UserName, a.Position, a.CreateDate, a.AppCompDate, a.FormId, a.DraftDiv, a.SecurityLevel, a.RecepList, a.ReferList, v.ValidName, CAST(a.Text AS varchar(max)) body FROM GBA01M00 a LEFT JOIN GBD01M00 v ON v.ValidId=a.ValidId WHERE a.DocId=@id AND $cond" $p
  if (-not $d.Rows.Count) { return @{ error = '이 문서를 볼 수 없어요. (결재가 끝나지 않았거나, 내가 기안·결재·수신·참조한 문서가 아님)' } }
  if ($byLink) { Log "연결문서로 보기: $uid → $id (테스트문서 $via)" }
  $r = $d.Rows[0]
  # 결재선 + 도장 파일 이름(GBD03M00). app_gbn: 3 기안, 1 결재, 9 합의(협조), 4·8 처리부서. UpAppStatus 1 = 결재함, RejAppStatus 1 = 반려
  $lines = Db-Rows "SELECT b.AppSeqNo, b.userName, b.Position, b.UpAppDate, b.UpAppStatus, b.RejAppStatus, b.RejectDate, b.app_gbn, ISNULL(s.SignFileName,'') sign FROM GBA02M00 b LEFT JOIN GBD03M00 s ON s.UserId=b.UserId WHERE b.DocId=@id ORDER BY b.AppSeqNo" @{ '@id' = [decimal]$id }
  # 수신/참조: 'U:사번:이름,G:부서코드:부서이름' → 이름만
  $who = { param($v) @((S $v) -split ',' | ForEach-Object { $x = $_.Split(':'); if ($x.Count -ge 3) { $x[2].Trim() } } | Where-Object { $_ }) -join ', ' }
  # 첨부파일: GZZ06M00 (ParentRscType 'A' = 결재문서, ParentRscId = DocId). 파일 자체는 그룹웨어 서버에 있어서 이름·크기만 보여 줌
  $files = Db-Rows "SELECT SeqNo, FileName, FileSize FROM GZZ06M00 WHERE ParentRscType='A' AND ParentRscId=@id ORDER BY SeqNo" @{ '@id' = [decimal]$id }
  $sec = S $r.SecurityLevel; $secName = $(if ($sec -eq 'Z' -or -not $sec) { '일반' } else { $sec })
  Log "문서 보기: $uid → $id"
  return @{ id = $id; title = S $r.Title; no = S $r.Doc_num_gbn2; type = [string](Form-Name $r.FormId); drafter = S $r.UserName; position = S $r.Position
    created = D $r.CreateDate; createdFull = $(if ($r.CreateDate -is [DateTime]) { $r.CreateDate.ToString('yyyy-MM-dd HH:mm:ss') } else { '' }); done = D $r.AppCompDate
    dept = S $r.DraftDiv; keep = S $r.ValidName; security = $secName; recep = [string](& $who $r.RecepList); refer = [string](& $who $r.ReferList); body = S $r.body
    lines = @($lines.Rows | ForEach-Object { @{ seq = [int]$_.AppSeqNo; name = S $_.userName; position = S $_.Position; date = D $_.UpAppDate; status = S $_.UpAppStatus; reject = S $_.RejAppStatus; rejDate = D $_.RejectDate; gbn = S $_.app_gbn; sign = S $_.sign } })
    files = @($files.Rows | ForEach-Object { @{ seq = [int]$_.SeqNo; name = S $_.FileName; size = $(if ($_.FileSize -is [DBNull]) { 0 } else { [double]$_.FileSize }) } }) }
}

# 도장 그림: 그룹웨어 서버에서 받아 와서 보여 줌 (주소 = $SignBase + 파일 이름). 받은 그림은 메모리에 보관
$SignBase = ''   # 예: 'https://gw.natureent.com/…/'  — 그룹웨어 화면에서 확인한 뒤 채움. 비어 있으면 '결재확인' 도장으로 대신 그림
$SignCache = @{}
function Get-Sign($f) {
  if ($f -notmatch '^[A-Za-z0-9_.-]{1,60}\.(png|jpg|jpeg|gif|bmp)$') { throw '도장 파일 이름이 이상해요.' }
  if (-not $SignBase) { return $null }
  if (-not $SignCache.ContainsKey($f)) {
    try { $wc = New-Object System.Net.WebClient; $SignCache[$f] = @{ bytes = $wc.DownloadData($SignBase + $f); type = $wc.ResponseHeaders['Content-Type'] } }
    catch { $SignCache[$f] = $null }
  }
  return $SignCache[$f]
}

# ── 테스트 상신 (그룹웨어 DB가 아니라 이 폴더의 test-data.json 에만 저장) ──
#   실제 그룹웨어라면 새 표(예: GBA01M20 = 문서 ↔ 연결문서)에 들어갈 내용
$StoreFile = Join-Path $Root 'test-data.json'
function Load-Store { if (Test-Path $StoreFile) { return @($JS.DeserializeObject([IO.File]::ReadAllText($StoreFile, [Text.Encoding]::UTF8))) } ; return @() }
# PowerShell 이 몰래 씌우는 감싸개(PSObject)를 벗겨 JSON 으로 만들 수 있는 모양으로 바꿈
function Plain($o) {
  if ($null -eq $o) { return $null }
  $b = $o.psobject.BaseObject
  if ($b -is [string] -or $b -is [ValueType]) { return $b }
  if ($b -is [System.Collections.IDictionary]) {
    $d = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    foreach ($k in @($b.Keys)) { $v = Plain $b[$k]; if ($null -ne $v) { $v = $v.psobject.BaseObject } ; $d[[string]$k] = $v }
    return ,$d
  }
  if ($b -is [System.Collections.IEnumerable]) {
    $l = New-Object System.Collections.ArrayList
    foreach ($e in $b) { $v = Plain $e; if ($null -ne $v) { $v = $v.psobject.BaseObject } ; [void]$l.Add($v) }
    return ,$l
  }
  return [string]$b
}
function To-Json($o) { $p = Plain $o; if ($null -ne $p) { $p = $p.psobject.BaseObject } ; return $JS.Serialize($p) }
function Save-Store($list) { [IO.File]::WriteAllText($StoreFile, (To-Json @($list)), (New-Object Text.UTF8Encoding($false))) }
function Find-TestDoc($id) { if ($id -notmatch '^T\d{17}$') { return $null } ; return (Load-Store | Where-Object { $_.id -eq $id } | Select-Object -First 1) }
function Is-Party($t, $uid) { return ($t.drafter -eq $uid) -or (@($t.approvers | ForEach-Object { $_.id }) -contains $uid) }
function Name-Of($uid) {
  $r = Db-Rows "SELECT COALESCE((SELECT TOP 1 UserName FROM GBA01M00 WHERE UserId=@uid AND ISNULL(UserName,'')<>'' ORDER BY DocId DESC), (SELECT TOP 1 userName FROM GBA02M00 WHERE UserId=@uid AND ISNULL(userName,'')<>'' ORDER BY DocId DESC), '') nm" @{ '@uid' = $uid }
  return (S $r.Rows[0].nm)
}
# 직위(최근 결재선 기록)·부서(최근 기안 부서)·도장 파일 — 기안서 화면의 결재라인을 그룹웨어처럼 그리는 데 씀
function Info-Of($uid) {
  $r = Db-Rows "SELECT ISNULL((SELECT TOP 1 Position FROM GBA02M00 WHERE UserId=@uid AND ISNULL(Position,'')<>'' ORDER BY DocId DESC),'') pos, ISNULL((SELECT TOP 1 DraftDiv FROM GBA01M00 WHERE UserId=@uid AND ISNULL(DraftDiv,'')<>'' ORDER BY DocId DESC),'') dept, ISNULL((SELECT TOP 1 SignFileName FROM GBD03M00 WHERE UserId=@uid),'') sign" @{ '@uid' = $uid }
  $x = $r.Rows[0]; return @{ position = [string](S $x.pos); dept = [string](S $x.dept); sign = [string](S $x.sign) }
}

# 내가 회사 그룹웨어 [결재라인설정]에 저장해 둔 결재라인 (GBC01M00 / GBC01M10, app_gbn 1 = 결재)
function Api-Routes($q) {
  $uid = Check-Uid $q['uid']
  $rows = Db-Rows "SELECT m.PathId, m.PathName, d.SeqNo, d.UserId FROM GBC01M00 m JOIN GBC01M10 d ON d.PathId=m.PathId WHERE m.Creator=@uid AND d.app_gbn='1' ORDER BY m.PathName, m.PathId, d.SeqNo" @{ '@uid' = $uid }
  $names = @{}; $order = New-Object System.Collections.Generic.List[string]; $people = @{}; $titles = @{}
  foreach ($r in $rows.Rows) {
    $u = (S $r.UserId).ToUpper(); if (-not $names.ContainsKey($u)) { $names[$u] = Name-Of $u }
    $k = [string]$r.PathId; if (-not $people.ContainsKey($k)) { $order.Add($k); $people[$k] = @(); $titles[$k] = S $r.PathName }
    $people[$k] += ,@{ id = $u; name = [string]$names[$u] }
  }
  return @{ routes = @(foreach ($k in $order) { @{ id = $k; name = $titles[$k]; people = [object[]]$people[$k] } }) }
}

function Api-Name($q) { $uid = Check-Uid $q['uid']; $who = Check-Uid $q['who']; return @{ id = $who; name = Name-Of $who } }

function Api-Submit($body) {
  $b = $JS.DeserializeObject($body)
  $uid = Check-Uid ([string]$b['uid'])
  $title = ([string]$b['title']).Trim(); if (-not $title) { throw '제목을 넣어 주세요.' } ; if ($title.Length -gt 100) { $title = $title.Substring(0, 100) }
  $appr = @($b['approvers'] | ForEach-Object { Check-Uid ([string]$_) } | Where-Object { $_ -ne $uid } | Select-Object -Unique)
  if (-not $appr.Count) { throw '결재자를 한 명 이상 넣어 주세요.' } ; if ($appr.Count -gt 10) { throw '결재자는 10명까지예요.' }
  # 값은 모두 [string] 으로 (PowerShell 감싸개가 붙으면 JSON 만들 때 오류)
  $people = @(foreach ($a in $appr) { $n = [string](Name-Of $a); if (-not $n) { throw "$a : 그룹웨어 결재 기록에 없는 사번이에요." } ; $i = Info-Of $a; @{ id = [string]$a; name = $n; position = $i.position; sign = $i.sign } })
  # 기안서 본문 (글자만, 5000자까지)
  $text = [string]$b['body']; if ($text.Length -gt 5000) { $text = $text.Substring(0, 5000) }
  $me = Info-Of $uid
  $ids = @($b['links'] | ForEach-Object { [string]$_ } | Select-Object -Unique)
  # [참조설정]으로 '참조' 표시한 연결문서 번호
  $refs = @($b['refs'] | ForEach-Object { [string]$_ })
  if ($ids.Count -gt 20) { throw '연결문서는 20건까지예요.' }
  # 중요: 상신하는 사람이 원래 볼 수 있는 문서만 연결 가능 (아무 번호나 넣어 남의 문서를 퍼뜨리는 것 막기)
  $links = @(foreach ($id in $ids) {
    if ($id -notmatch '^\d{1,18}$') { throw '문서 번호 모양이 아니에요.' }
    $r = Db-Rows "SELECT a.Title, a.Doc_num_gbn2, a.UserName, a.AppCompDate FROM GBA01M00 a WHERE a.DocId=@id AND $Visible" @{ '@uid' = $uid; '@id' = [decimal]$id }
    if (-not $r.Rows.Count) { throw "연결할 수 없는 문서가 있어요 ($id). 내가 볼 수 있는 결재 완료 문서만 연결돼요." }
    $x = $r.Rows[0]; @{ id = [string]$id; title = [string](S $x.Title); no = [string](S $x.Doc_num_gbn2); drafter = [string](S $x.UserName); done = [string](D $x.AppCompDate); ref = [bool]($refs -contains $id) }
  })
  $doc = @{ id = 'T' + (Get-Date -Format 'yyyyMMddHHmmssfff'); title = [string]$title; drafter = [string]$uid; drafterName = [string](Name-Of $uid); approvers = [object[]]$people; links = [object[]]$links; created = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    body = $text; dept = $me.dept; drafterPosition = $me.position; drafterSign = $me.sign }
  $all = @(Load-Store) + @($doc); Save-Store $all
  Log "테스트 상신: $uid → $($doc.id)  결재자 $($appr -join ',')  연결문서 $($ids -join ',')"
  return @{ ok = $true; doc = $doc }
}

function Api-Inbox($q) {
  $uid = Check-Uid $q['uid']
  $mine = @(Load-Store | Where-Object { Is-Party $_ $uid } | Sort-Object { $_.id } -Descending)
  return @{ rows = @($mine | ForEach-Object { @{ id = [string]$_.id; title = [string]$_.title; drafterName = [string]$_.drafterName; created = [string]$_.created; role = $(if ($_.drafter -eq $uid) { '기안' } else { '결재' }); links = [int]@($_.links).Count } }) }
}

function Api-TestDoc($q) {
  $uid = Check-Uid $q['uid']; $t = Find-TestDoc (S $q['id'])
  if (-not $t -or -not (Is-Party $t $uid)) { return @{ error = '이 테스트 문서의 기안자·결재자가 아니에요.' } }
  return $t
}

function Api-Clear($body) {
  $b = $JS.DeserializeObject($body); $uid = Check-Uid ([string]$b['uid'])
  $all = @(Load-Store); $keep = @($all | Where-Object { $_.drafter -ne $uid }); Save-Store $keep
  return @{ ok = $true; removed = [int]($all.Count - $keep.Count) }
}

# ── 웹 서버 ──
$L = New-Object System.Net.HttpListener
$L.Prefixes.Add("http://localhost:$Port/")
$L.Start()
Log "결재문서 연결 테스트 서버 켜짐 → http://localhost:$Port  (이 창을 닫으면 꺼짐)"
$utf8 = New-Object System.Text.UTF8Encoding($false)
while ($L.IsListening) {
  $ctx = $L.GetContext(); $req = $ctx.Request; $res = $ctx.Response
  $res.Headers.Add('X-Content-Type-Options', 'nosniff'); $res.Headers.Add('Cache-Control', 'no-store')
  try {
    $path = $req.Url.AbsolutePath
    $posts = @('/api/submit', '/api/clear')
    if ($req.HttpMethod -eq 'POST' -and $posts -contains $path) {
      # 다른 사이트에서 몰래 보내는 요청 막기: 이 화면만 붙이는 머리말 + JSON 만 받음
      if ($req.Headers['X-Test'] -ne '1' -or $req.ContentType -notlike 'application/json*') { throw '허용되지 않은 요청이에요.' }
      if ($req.ContentLength64 -gt 65536) { throw '요청이 너무 커요.' }
      $body = (New-Object IO.StreamReader($req.InputStream, $utf8)).ReadToEnd()
      $out = $(if ($path -eq '/api/submit') { Api-Submit $body } else { Api-Clear $body })
      $bytes = $utf8.GetBytes((To-Json $out)); $res.ContentType = 'application/json; charset=utf-8'
      $res.ContentLength64 = $bytes.Length; $res.OutputStream.Write($bytes, 0, $bytes.Length); $res.Close(); continue
    }
    if ($req.HttpMethod -ne 'GET') { throw '읽기만 돼요.' }
    # 주소의 한글(종류·검색어)을 UTF-8 로 풀기 (기본 QueryString 은 한글이 깨짐)
    $qs = [System.Web.HttpUtility]::ParseQueryString($req.Url.Query, $utf8)
    $q = @{}; foreach ($k in $qs.AllKeys) { if ($k) { $q[$k] = $qs[$k] } }
    if ($path -eq '/' -or $path -eq '/index.html') {
      $bytes = [IO.File]::ReadAllBytes((Join-Path $Root 'index.html')); $res.ContentType = 'text/html; charset=utf-8'
      $res.Headers.Add('Content-Security-Policy', "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data: http: https:; frame-src 'self' about:; object-src 'none'")
    } elseif ($path -eq '/api/sign') {
      $img = Get-Sign (S $q['f'])
      if (-not $img) { $res.StatusCode = 404; $bytes = [byte[]]@() } else { $bytes = $img.bytes; $res.ContentType = $(if ($img.type -like 'image/*') { $img.type } else { 'image/png' }) }
    } else {
      $out = switch ($path) { '/api/me' { Api-Me $q } '/api/docs' { Api-Docs $q } '/api/doc' { Api-Doc $q } '/api/routes' { Api-Routes $q } '/api/name' { Api-Name $q } '/api/inbox' { Api-Inbox $q } '/api/testdoc' { Api-TestDoc $q } default { $res.StatusCode = 404; @{ error = '없는 주소' } } }
      $bytes = $utf8.GetBytes((To-Json $out)); $res.ContentType = 'application/json; charset=utf-8'
    }
  } catch {
    Log ("오류: " + $req.Url.AbsolutePath + "  " + $_.Exception.Message)
    $res.StatusCode = 400; $res.ContentType = 'application/json; charset=utf-8'
    $bytes = $utf8.GetBytes($JS.Serialize(@{ error = $_.Exception.Message }))
  }
  try { $res.ContentLength64 = $bytes.Length; $res.OutputStream.Write($bytes, 0, $bytes.Length) } catch {} finally { $res.Close() }
}
