# lib/LlamaCppClient.ps1
# Managed local llama.cpp (llama-server.exe) lifecycle, GBNF strict JSON-schema
# summarization for Gemma 4 E4B, SHA256 content-hash caching, and Settings UI.

$script:AiPromptVersion = "v2-client-safe"

function Resolve-UnlinkedAiMatch {
    param(
        $MatchedTicketID,
        [string]$Confidence,
        [string]$Category,
        [string]$MatchReason,
        [string]$RawNotes = "",
        [hashtable]$CatalogIdSet = @{}
    )

    $MatchedId = $null
    if ($null -ne $MatchedTicketID -and "$MatchedTicketID" -match '^-?\d+$') {
        $MatchedId = [int]$MatchedTicketID
    }

    $NormConf = if ([string]::IsNullOrWhiteSpace($Confidence)) { "unmatched" } else { $Confidence.Trim().ToLowerInvariant() }
    $NormCat  = if ([string]::IsNullOrWhiteSpace($Category)) { "ticket" } else { $Category.Trim().ToLowerInvariant() }
    $Reason   = if ($null -eq $MatchReason) { "" } else { $MatchReason.Trim() }

    # 1. Recover dropped minus sign on negative Quick Time IDs (e.g. model outputs 102 when catalog has -102)
    if ($null -ne $MatchedId -and $CatalogIdSet.Count -gt 0 -and -not $CatalogIdSet.ContainsKey($MatchedId)) {
        if ($MatchedId -gt 0 -and $CatalogIdSet.ContainsKey(-$MatchedId)) {
            $MatchedId = -$MatchedId
        }
    }

    # 2. If still unmatched/unknown and not a break, check for a single explicit catalog ticket ID in raw notes (URL or #ID)
    if (($null -eq $MatchedId -or ($CatalogIdSet.Count -gt 0 -and -not $CatalogIdSet.ContainsKey($MatchedId))) -and $NormCat -ne "break" -and $CatalogIdSet.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($RawNotes)) {
        $FoundIds = New-Object System.Collections.Generic.HashSet[int]
        $RegexMatches = [regex]::Matches($RawNotes, '(?:ticket\?id=|(?<![A-Za-z0-9_])#)(-?\d+)\b')
        foreach ($M in $RegexMatches) {
            $Cand = 0
            if ([int]::TryParse($M.Groups[1].Value, [ref]$Cand) -and $CatalogIdSet.ContainsKey($Cand)) {
                [void]$FoundIds.Add($Cand)
            }
        }
        if ($FoundIds.Count -eq 1) {
            foreach ($OnlyId in $FoundIds) { $MatchedId = $OnlyId }
            $NormConf = "high"
            if ([string]::IsNullOrWhiteSpace($Reason)) {
                $Reason = "Raw notes explicitly reference ticket #$MatchedId."
            }
        }
    }

    $IsKnownCatalogId = ($null -ne $MatchedId -and ($CatalogIdSet.Count -eq 0 -or $CatalogIdSet.ContainsKey($MatchedId)))

    # 3. Reconcile category & confidence against the matched ticket ID
    if ($null -ne $MatchedId -and $NormCat -ne "break") {
        if ($MatchedId -gt 0 -and $IsKnownCatalogId) {
            # Any real positive Halo ticket match is a ticket (never misclassify as "Internal (admin/internal_meeting)")
            $NormCat = "ticket"
        } elseif ($MatchedId -eq -101) {
            $NormCat = "admin"
        } elseif ($MatchedId -eq -102) {
            $NormCat = "internal_meeting"
        }

        if ($NormConf -eq "unmatched" -and $IsKnownCatalogId) {
            $NormConf = "low"
        }
    } elseif ($null -eq $MatchedId -and $NormCat -ne "break" -and $NormConf -in @("high", "medium")) {
        $NormConf = "unmatched"
    }

    return [PSCustomObject]@{
        MatchedTicketID = $MatchedId
        Confidence      = $NormConf
        Category        = $NormCat
        MatchReason     = $Reason
    }
}

function Get-DefaultAiConfig {
    return [ordered]@{
        halo_url                 = ""
        llama_server_path        = ""
        model_path               = ""
        host                     = "127.0.0.1"
        port                     = 8089
        ctx_size                 = 8192
        n_gpu_layers             = "auto"
        temperature              = 0.1
        top_p                    = 0.9
        seed                     = 42
        extra_args               = @("--fit", "on", "--jinja", "--reasoning-budget", "0", "--parallel", "1", "-fa", "on", "-ctk", "q8_0", "-ctv", "q8_0", "-t", "4")
        reuse_existing_server    = $true
        auto_stop_managed_server = $true
        startup_timeout_seconds  = 90
    }
}

function Get-AiConfig {
    param([PSCustomObject]$Paths)

    $Defaults = Get-DefaultAiConfig
    $Merged = [ordered]@{}
    foreach ($Key in $Defaults.Keys) { $Merged[$Key] = $Defaults[$Key] }

    if (Test-Path -LiteralPath $Paths.ConfigPath) {
        try {
            $Raw = [System.IO.File]::ReadAllText($Paths.ConfigPath, [System.Text.Encoding]::UTF8)
            $Obj = $Raw | ConvertFrom-Json
            foreach ($Prop in $Obj.PSObject.Properties) {
                $Merged[$Prop.Name] = $Prop.Value
            }
        } catch {
            Write-Warning "Failed to read $($Paths.ConfigPath): $_"
        }
    }

    return ([PSCustomObject]$Merged)
}

function Save-AiConfig {
    param(
        [PSCustomObject]$Paths,
        [PSCustomObject]$Config
    )
    $Json = $Config | ConvertTo-Json -Depth 5
    Write-FileAtomic -Path $Paths.ConfigPath -Content $Json
}

function Test-LlamaServerHealth {
    param(
        [string]$BaseUrl,
        [int]$TimeoutSec = 2
    )
    try {
        $Resp = Invoke-RestMethod -Uri "$BaseUrl/health" -Method Get -TimeoutSec $TimeoutSec -ErrorAction Stop
        if ($null -ne $Resp -and $Resp.status -eq "ok") {
            return "ok"
        }
        return "loading"
    } catch {
        $StatusCode = $null
        try { $StatusCode = [int]$_.Exception.Response.StatusCode } catch { }
        if ($StatusCode -eq 503) { return "loading" }
        return "down"
    }
}

function Format-ProcessArg {
    param([string]$Arg)
    if ([string]::IsNullOrEmpty($Arg)) { return '""' }
    if ($Arg -match '[\s"]') {
        return '"' + ($Arg -replace '"', '\"') + '"'
    }
    return $Arg
}

function Start-ManagedLlamaServer {
    param(
        [PSCustomObject]$Config,
        [PSCustomObject]$Paths,
        [scriptblock]$StatusCallback = $null
    )

    $BaseUrl = "http://$($Config.host):$($Config.port)"

    if ($Config.reuse_existing_server) {
        $Health = Test-LlamaServerHealth -BaseUrl $BaseUrl -TimeoutSec 2
        if ($Health -eq "ok") {
            if ($null -ne $StatusCallback) { & $StatusCallback "Connected to existing llama-server at $BaseUrl" }
            return [PSCustomObject]@{
                BaseUrl = $BaseUrl
                Process = $null
                Reused  = $true
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace($Config.llama_server_path) -or -not (Test-Path -LiteralPath $Config.llama_server_path)) {
        throw "llama-server.exe path is not configured or does not exist. Open 'AI Settings' to select llama-server.exe."
    }
    if ([string]::IsNullOrWhiteSpace($Config.model_path) -or -not (Test-Path -LiteralPath $Config.model_path)) {
        throw "GGUF model path is not configured or does not exist. Open 'AI Settings' to select your Gemma 4 E4B .gguf file."
    }

    $ArgList = New-Object System.Collections.Generic.List[string]
    $ArgList.Add("--model");      $ArgList.Add([string]$Config.model_path)
    $ArgList.Add("--host");       $ArgList.Add([string]$Config.host)
    $ArgList.Add("--port");       $ArgList.Add([string]$Config.port)
    $ArgList.Add("--ctx-size");   $ArgList.Add([string]$Config.ctx_size)

    if (-not [string]::IsNullOrWhiteSpace([string]$Config.n_gpu_layers)) {
        $ArgList.Add("--n-gpu-layers")
        $ArgList.Add([string]$Config.n_gpu_layers)
    }

    if ($null -ne $Config.extra_args) {
        foreach ($Extra in @($Config.extra_args)) {
            if (-not [string]::IsNullOrWhiteSpace([string]$Extra)) {
                $ArgList.Add([string]$Extra)
            }
        }
    }

    $QuotedArgs = ($ArgList | ForEach-Object { Format-ProcessArg -Arg $_ }) -join " "

    if ($null -ne $StatusCallback) {
        $ModelLeaf = Split-Path -Leaf $Config.model_path
        & $StatusCallback "Starting llama-server.exe with $ModelLeaf..."
    }

    # Redirect stdout/stderr directly to files (avoids .NET ThreadPool Runspace errors in PowerShell event callbacks)
    $LogPath    = $Paths.LlamaLogPath
    $OutLogPath = "$LogPath.stdout.log"
    try { [System.IO.File]::WriteAllText($LogPath, "") } catch { }
    try { [System.IO.File]::WriteAllText($OutLogPath, "") } catch { }

    $WorkDir = Split-Path -Parent $Config.llama_server_path
    $Proc = Start-Process `
        -FilePath $Config.llama_server_path `
        -ArgumentList $QuotedArgs `
        -WorkingDirectory $WorkDir `
        -WindowStyle Hidden `
        -RedirectStandardOutput $OutLogPath `
        -RedirectStandardError $LogPath `
        -PassThru

    if ($null -eq $Proc) {
        throw "Failed to launch llama-server.exe."
    }

    $TimeoutSec = if ($Config.startup_timeout_seconds -gt 5) { [int]$Config.startup_timeout_seconds } else { 90 }
    $Deadline = [datetime]::UtcNow.AddSeconds($TimeoutSec)
    $Elapsed = 0

    while ([datetime]::UtcNow -lt $Deadline) {
        if ($Proc.HasExited) {
            Start-Sleep -Milliseconds 150
            $Tail = ""
            if (Test-Path -LiteralPath $LogPath) {
                $AllLines = @(Get-Content -LiteralPath $LogPath -Tail 12 -ErrorAction SilentlyContinue)
                $Tail = ($AllLines -join "`n")
            }
            throw "llama-server.exe exited immediately (code $($Proc.ExitCode)). Check flags/model in AI Settings.`n`nLast log lines:`n$Tail"
        }

        $Health = Test-LlamaServerHealth -BaseUrl $BaseUrl -TimeoutSec 2
        if ($Health -eq "ok") {
            if ($null -ne $StatusCallback) { & $StatusCallback "Model loaded and ready at $BaseUrl" }
            return [PSCustomObject]@{
                BaseUrl = $BaseUrl
                Process = $Proc
                Reused  = $false
            }
        }

        $Elapsed++
        if ($null -ne $StatusCallback -and ($Elapsed % 2 -eq 0)) {
            $Secs = [math]::Floor($Elapsed * 0.5)
            & $StatusCallback "Loading Gemma model into llama-server... (${Secs}s)"
        }
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 500
    }

    try { if (-not $Proc.HasExited) { $Proc.Kill() } } catch { }
    throw "Timed out after ${TimeoutSec}s waiting for llama-server.exe to load the model. Check local_data\llama_server.log."
}

function Stop-ManagedLlamaServer {
    param(
        [PSCustomObject]$ServerHandle,
        [PSCustomObject]$Config
    )

    if ($null -eq $ServerHandle -or $ServerHandle.Reused -or $null -eq $ServerHandle.Process) {
        return
    }
    if (-not $Config.auto_stop_managed_server) {
        return
    }

    try {
        if (-not $ServerHandle.Process.HasExited) {
            $ServerHandle.Process.Kill()
            $ServerHandle.Process.WaitForExit(3000) | Out-Null
        }
    } catch {
    } finally {
        try { $ServerHandle.Process.Dispose() } catch { }
    }
}

function Invoke-LlamaJsonChat {
    param(
        [string]$BaseUrl,
        [PSCustomObject]$Config,
        [string]$SystemPrompt,
        [string]$UserPrompt,
        [string]$SchemaName,
        [hashtable]$JsonSchema,
        [int]$TimeoutSec = 180
    )

    $Payload = [ordered]@{
        model           = "local-model"
        temperature     = [double]$Config.temperature
        top_p           = [double]$Config.top_p
        seed            = [int]$Config.seed
        stream          = $false
        messages        = @(
            @{ role = "system"; content = $SystemPrompt },
            @{ role = "user";   content = $UserPrompt }
        )
        response_format = @{
            type        = "json_schema"
            json_schema = @{
                name   = $SchemaName
                strict = $true
                schema = $JsonSchema
            }
        }
    }

    $JsonBody = $Payload | ConvertTo-Json -Depth 12 -Compress
    $Utf8Bytes = [System.Text.Encoding]::UTF8.GetBytes($JsonBody)

    $WebResp = Invoke-WebRequest `
        -Uri "$BaseUrl/v1/chat/completions" `
        -Method Post `
        -ContentType "application/json; charset=utf-8" `
        -Body $Utf8Bytes `
        -TimeoutSec $TimeoutSec `
        -UseBasicParsing `
        -ErrorAction Stop

    # Explicit UTF-8 decode prevents Windows PowerShell 5.1 ISO-8859-1 mojibake
    $RespText = if ($null -ne $WebResp.RawContentStream) {
        [System.Text.Encoding]::UTF8.GetString($WebResp.RawContentStream.ToArray())
    } else {
        [string]$WebResp.Content
    }
    $Resp = $RespText | ConvertFrom-Json

    $Content = $Resp.choices[0].message.content
    if ([string]::IsNullOrWhiteSpace($Content)) {
        throw "llama-server returned an empty message content."
    }

    $CleanJson = $Content.Trim()
    # Defensive fallback if an older llama-server wraps output in ```json ... ```
    if ($CleanJson -match '(?s)^```(?:json)?\s*(.+?)\s*```$') {
        $CleanJson = $Matches[1].Trim()
    }

    return ($CleanJson | ConvertFrom-Json)
}

function Get-AiCachePath {
    param([PSCustomObject]$Paths, [string]$WeekKey)
    return (Join-Path $Paths.AiCacheDir "${WeekKey}_cache.json")
}

function Read-AiCacheMap {
    param([PSCustomObject]$Paths, [string]$WeekKey)
    $Map = @{}
    $Path = Get-AiCachePath -Paths $Paths -WeekKey $WeekKey
    if (-not (Test-Path -LiteralPath $Path)) { return $Map }
    try {
        $Raw = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
        $Obj = $Raw | ConvertFrom-Json
        if ($null -ne $Obj) {
            foreach ($Prop in $Obj.PSObject.Properties) {
                $Map[$Prop.Name] = $Prop.Value
            }
        }
    } catch { }
    return $Map
}

function Save-AiCacheMap {
    param([PSCustomObject]$Paths, [string]$WeekKey, [hashtable]$CacheMap)
    $Path = Get-AiCachePath -Paths $Paths -WeekKey $WeekKey
    $Json = $CacheMap | ConvertTo-Json -Depth 8
    Write-FileAtomic -Path $Path -Content $Json
}

function Invoke-WeeklyAiSummarization {
    param(
        [PSCustomObject]$Aggregation,
        [array]$TicketCatalog,
        [PSCustomObject]$Paths,
        [PSCustomObject]$Config,
        [bool]$ForceRefresh = $false,
        [scriptblock]$StatusCallback = $null
    )

    $ModelTag = if (-not [string]::IsNullOrWhiteSpace($Config.model_path)) { Split-Path -Leaf $Config.model_path } else { "external" }
    $CacheMap = if ($ForceRefresh) { @{} } else { Read-AiCacheMap -Paths $Paths -WeekKey $Aggregation.WeekKey }

    $LinkedSystemPrompt = @"
You are a technical timesheet summarizer for an IT MSP engineer.
Convert raw work notes for a single HaloPSA ticket on a single day into a concise, client-safe HaloPSA time-entry note suitable for billing reports.
Rules:
1. Write 1 to 3 short sentences, or concise dash bullet points if there are 3 or more distinct tasks.
2. Focus on concrete actions taken, deliverables, and outcomes or next steps.
3. Strip raw logs, command outputs, IP addresses, credentials or secrets, timestamps, break mentions, and casual chatter.
4. Never invent work or details not stated in the notes.
5. Output ONLY valid JSON matching the required schema.
"@

    $LinkedSchema = @{
        type                 = "object"
        properties           = @{
            halo_note = @{ type = "string" }
        }
        required             = @("halo_note")
        additionalProperties = $false
    }

    $UnlinkedSystemPrompt = @"
You are a technical timesheet summarizer and ticket matcher for an IT MSP engineer.
Given a single work block's raw notes and a list of open HaloPSA tickets:
1. Match the work notes to the single best ticket ID from the provided Open Tickets list if there is a client, project, explicit ticket ID/URL, or topic match (including Quick Time entries like -101 for Admin and -102 for Internal Meeting when present in the list). Keep the EXACT integer ID from the list, including the leading minus sign for negative Quick Time IDs (-101, -102). Only set matched_ticket_id to null if no ticket in the list fits.
2. Set confidence accurately:
   - "high": explicit ticket ID/URL, clear client/project match, or clear Quick Time match (e.g. standup -> -102, emails/Slack/timesheets -> -101).
   - "medium": strong topic or client match to a single ticket in the list.
   - "low": plausible candidate ticket in the list, but ambiguous or needs human review (still set matched_ticket_id to that best candidate ID).
   - "unmatched": no ticket in the list fits (set matched_ticket_id to null).
3. Set category strictly based on the work type:
   - "ticket": ALWAYS use "ticket" when matched_ticket_id is a positive client/project/service ticket ID (> 0), even if the activity was a meeting, SOW discussion, or sprint planning for that ticket. Also use "ticket" for billable client work whose ticket is missing from the list.
   - "admin": general non-client admin work or Quick Time -101 (emails, Slack, timesheets).
   - "internal_meeting": internal team meetings without a client ticket or Quick Time -102 (standups, internal catchups).
   - "peer_support": helping colleagues without a client ticket.
   - "training": learning, certifications, or training without a client ticket.
   - "break": lunch, coffee breaks, personal time, or travel/AFK.
4. Write a concise, client-safe HaloPSA time-entry note (1 to 3 short sentences or brief dash bullets) focusing on concrete actions and outcomes.
5. Strip raw logs, command outputs, IP addresses, credentials or secrets, timestamps, break mentions, and casual chatter.
6. Never invent work or details not stated in the notes.
7. Output ONLY valid JSON matching the required schema.
"@

    $UnlinkedSchema = @{
        type                 = "object"
        properties           = @{
            matched_ticket_id = @{ type = @("integer", "null") }
            confidence        = @{ type = "string"; enum = @("high", "medium", "low", "unmatched") }
            category          = @{ type = "string"; enum = @("ticket", "internal_meeting", "admin", "peer_support", "training", "break") }
            halo_note         = @{ type = "string" }
            match_reason      = @{ type = "string" }
        }
        required             = @("matched_ticket_id", "confidence", "category", "halo_note", "match_reason")
        additionalProperties = $false
    }

    # Build compact Open Tickets catalog text & ID lookup for unlinked matching
    $CatalogLines = New-Object System.Collections.Generic.List[string]
    $CatalogIdSet = @{}
    foreach ($T in $TicketCatalog) {
        $CatalogIdSet[[int]$T.TicketID] = $true
        $CatalogLines.Add("$($T.TicketID) | $($T.TicketType) | $($T.ClientName) | $($T.Project) | $($T.TicketSummary)")
    }
    $CatalogText = if ($CatalogLines.Count -gt 0) { ($CatalogLines.ToArray() -join "`n") } else { "(No open tickets cached)" }

    # Plan work items and detect cache misses BEFORE spinning up llama-server
    $PendingLinked   = New-Object System.Collections.Generic.List[object]
    $PendingUnlinked = New-Object System.Collections.Generic.List[object]
    $PendingInternal = New-Object System.Collections.Generic.List[object]

    foreach ($Grp in $Aggregation.LinkedGroups) {
        $UserPrompt = "Ticket: $($Grp.TicketLabel)`nDate: $($Grp.Day) $($Grp.DateStr)`nRaw Work Notes:`n$($Grp.RawNotesCombined)"
        $Key = Get-Sha256Hex -Text "linked|$script:AiPromptVersion|$ModelTag|$UserPrompt"
        if (-not $ForceRefresh -and $CacheMap.ContainsKey($Key)) {
            $Grp.AiSummaryNote = [string]$CacheMap[$Key].halo_note
        } else {
            $PendingLinked.Add([PSCustomObject]@{ Group = $Grp; Prompt = $UserPrompt; CacheKey = $Key })
        }
    }

    foreach ($Blk in $Aggregation.UnlinkedBlocks) {
        $UserPrompt = "Open Tickets (ID | Type | Client | Project | Summary):`n$CatalogText`n`nDate: $($Blk.Day) $($Blk.DateStr) ($($Blk.StartTime)-$($Blk.EndTime))`nRaw Work Notes:`n$($Blk.Notes)"
        $Key = Get-Sha256Hex -Text "unlinked|$script:AiPromptVersion|$ModelTag|$UserPrompt"
        if (-not $ForceRefresh -and $CacheMap.ContainsKey($Key)) {
            $Cached = $CacheMap[$Key]
            $Resolved = Resolve-UnlinkedAiMatch `
                -MatchedTicketID $Cached.matched_ticket_id `
                -Confidence ([string]$Cached.confidence) `
                -Category ([string]$Cached.category) `
                -MatchReason ([string]$Cached.match_reason) `
                -RawNotes ([string]$Blk.Notes) `
                -CatalogIdSet $CatalogIdSet
            $Blk.MatchedTicketID = $Resolved.MatchedTicketID
            $Blk.Confidence      = $Resolved.Confidence
            $Blk.Category        = $Resolved.Category
            $Blk.AiSummaryNote   = [string]$Cached.halo_note
            $Blk.MatchReason     = $Resolved.MatchReason
        } else {
            $PendingUnlinked.Add([PSCustomObject]@{ Block = $Blk; Prompt = $UserPrompt; CacheKey = $Key })
        }
    }

    foreach ($IntGrp in $Aggregation.InternalGroups) {
        $UserPrompt = "Ticket: Internal / Non-Billable Work`nDate: $($IntGrp.Day) $($IntGrp.DateStr)`nRaw Work Notes:`n$($IntGrp.RawNotesCombined)"
        $Key = Get-Sha256Hex -Text "internal|$script:AiPromptVersion|$ModelTag|$UserPrompt"
        if (-not $ForceRefresh -and $CacheMap.ContainsKey($Key)) {
            $IntGrp.AiSummaryNote = [string]$CacheMap[$Key].halo_note
        } else {
            $PendingInternal.Add([PSCustomObject]@{ Group = $IntGrp; Prompt = $UserPrompt; CacheKey = $Key })
        }
    }

    $TotalCalls = $PendingLinked.Count + $PendingUnlinked.Count + $PendingInternal.Count
    if ($TotalCalls -eq 0) {
        if ($null -ne $StatusCallback) { & $StatusCallback "All notes matched cached AI summaries (0 model calls needed)." }
        return [PSCustomObject]@{
            CallsMade    = 0
            CacheHits    = $Aggregation.LinkedGroups.Count + $Aggregation.UnlinkedBlocks.Count + $Aggregation.InternalGroups.Count
            Aggregation  = $Aggregation
        }
    }

    $ServerHandle = $null
    $Completed = 0
    try {
        $ServerHandle = Start-ManagedLlamaServer -Config $Config -Paths $Paths -StatusCallback $StatusCallback

        foreach ($Item in $PendingLinked) {
            $Completed++
            if ($null -ne $StatusCallback) {
                & $StatusCallback "Summarizing ($Completed / $TotalCalls): $($Item.Group.Day) #$($Item.Group.TicketID)..."
            }
            [System.Windows.Forms.Application]::DoEvents()

            $Result = Invoke-LlamaJsonChat `
                -BaseUrl $ServerHandle.BaseUrl `
                -Config $Config `
                -SystemPrompt $LinkedSystemPrompt `
                -UserPrompt $Item.Prompt `
                -SchemaName "linked_ticket_summary" `
                -JsonSchema $LinkedSchema

            $Item.Group.AiSummaryNote = [string]$Result.halo_note
            $CacheMap[$Item.CacheKey] = @{ halo_note = [string]$Result.halo_note }
        }

        foreach ($Item in $PendingInternal) {
            $Completed++
            if ($null -ne $StatusCallback) {
                & $StatusCallback "Summarizing internal notes ($Completed / $TotalCalls): $($Item.Group.Day)..."
            }
            [System.Windows.Forms.Application]::DoEvents()

            $Result = Invoke-LlamaJsonChat `
                -BaseUrl $ServerHandle.BaseUrl `
                -Config $Config `
                -SystemPrompt $LinkedSystemPrompt `
                -UserPrompt $Item.Prompt `
                -SchemaName "internal_summary" `
                -JsonSchema $LinkedSchema

            $Item.Group.AiSummaryNote = [string]$Result.halo_note
            $CacheMap[$Item.CacheKey] = @{ halo_note = [string]$Result.halo_note }
        }

        foreach ($Item in $PendingUnlinked) {
            $Completed++
            if ($null -ne $StatusCallback) {
                & $StatusCallback "Matching & summarizing unlinked block ($Completed / $TotalCalls): $($Item.Block.Day) $($Item.Block.StartTime)..."
            }
            [System.Windows.Forms.Application]::DoEvents()

            $Result = Invoke-LlamaJsonChat `
                -BaseUrl $ServerHandle.BaseUrl `
                -Config $Config `
                -SystemPrompt $UnlinkedSystemPrompt `
                -UserPrompt $Item.Prompt `
                -SchemaName "unlinked_block_match" `
                -JsonSchema $UnlinkedSchema

            $Resolved = Resolve-UnlinkedAiMatch `
                -MatchedTicketID $Result.matched_ticket_id `
                -Confidence ([string]$Result.confidence) `
                -Category ([string]$Result.category) `
                -MatchReason ([string]$Result.match_reason) `
                -RawNotes ([string]$Item.Block.Notes) `
                -CatalogIdSet $CatalogIdSet

            $Item.Block.MatchedTicketID = $Resolved.MatchedTicketID
            $Item.Block.Confidence      = $Resolved.Confidence
            $Item.Block.Category        = $Resolved.Category
            $Item.Block.AiSummaryNote   = [string]$Result.halo_note
            $Item.Block.MatchReason     = $Resolved.MatchReason
            $CacheMap[$Item.CacheKey] = @{
                matched_ticket_id = $Resolved.MatchedTicketID
                confidence        = $Resolved.Confidence
                category          = $Resolved.Category
                halo_note         = [string]$Result.halo_note
                match_reason      = $Resolved.MatchReason
            }
        }

        Save-AiCacheMap -Paths $Paths -WeekKey $Aggregation.WeekKey -CacheMap $CacheMap

        return [PSCustomObject]@{
            CallsMade   = $TotalCalls
            CacheHits   = ($Aggregation.LinkedGroups.Count + $Aggregation.UnlinkedBlocks.Count + $Aggregation.InternalGroups.Count) - $TotalCalls
            Aggregation = $Aggregation
        }
    } finally {
        if ($null -ne $ServerHandle) {
            if ($null -ne $StatusCallback -and -not $ServerHandle.Reused -and $Config.auto_stop_managed_server) {
                & $StatusCallback "Stopping managed llama-server to free RAM..."
            }
            Stop-ManagedLlamaServer -ServerHandle $ServerHandle -Config $Config
        }
    }
}

function Show-AiSettingsDialog {
    param(
        [System.Windows.Window]$Owner,
        [PSCustomObject]$Paths
    )

    $Config = Get-AiConfig -Paths $Paths

    [xml]$SettingsXAML = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Settings — HaloPSA &amp; Local AI (llama.cpp)"
        Height="555" Width="680" WindowStartupLocation="CenterScreen"
        ResizeMode="NoResize">
    <Grid Margin="16">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <Border Grid.Row="0" Background="#1E1E1E" CornerRadius="4" Padding="12,8" Margin="0,0,0,12">
            <StackPanel>
                <TextBlock Text="HaloPSA &amp; Local llama.cpp Configuration" Foreground="White" FontSize="15" FontWeight="Bold"/>
                <TextBlock Text="All inference runs strictly on 127.0.0.1. Saved locally in local_data\config.json (gitignored)." Foreground="#B0B0B0" FontSize="11.5" Margin="0,2,0,0"/>
            </StackPanel>
        </Border>

        <Grid Grid.Row="1">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="155"/>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="85"/>
            </Grid.ColumnDefinitions>
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>

            <Label Grid.Row="0" Grid.Column="0" Content="HaloPSA Base URL:" FontWeight="Bold" VerticalAlignment="Center"/>
            <TextBox Name="HaloUrlBox" Grid.Row="0" Grid.Column="1" Grid.ColumnSpan="2" Height="26" VerticalContentAlignment="Center" Margin="0,4,0,4" ToolTip="Your HaloPSA tenant base URL, e.g. https://your-company.halopsa.com"/>

            <Label Grid.Row="1" Grid.Column="0" Content="llama-server.exe:" FontWeight="Bold" VerticalAlignment="Center"/>
            <TextBox Name="ServerPathBox" Grid.Row="1" Grid.Column="1" Height="26" VerticalContentAlignment="Center" Margin="0,4,8,4"/>
            <Button Name="BrowseServerBtn" Grid.Row="1" Grid.Column="2" Content="Browse..." Height="26" Margin="0,4,0,4"/>

            <Label Grid.Row="2" Grid.Column="0" Content="GGUF Model File:" FontWeight="Bold" VerticalAlignment="Center"/>
            <TextBox Name="ModelPathBox" Grid.Row="2" Grid.Column="1" Height="26" VerticalContentAlignment="Center" Margin="0,4,8,4"/>
            <Button Name="BrowseModelBtn" Grid.Row="2" Grid.Column="2" Content="Browse..." Height="26" Margin="0,4,0,4"/>

            <Label Grid.Row="3" Grid.Column="0" Content="Host / Port:" FontWeight="Bold" VerticalAlignment="Center"/>
            <StackPanel Grid.Row="3" Grid.Column="1" Grid.ColumnSpan="2" Orientation="Horizontal" Margin="0,4,0,4">
                <TextBox Name="HostBox" Width="130" Height="26" VerticalContentAlignment="Center" Margin="0,0,8,0"/>
                <TextBox Name="PortBox" Width="75" Height="26" VerticalContentAlignment="Center" Margin="0,0,18,0"/>
                <Label Content="Context Size:" FontWeight="Bold" VerticalAlignment="Center"/>
                <TextBox Name="CtxBox" Width="85" Height="26" VerticalContentAlignment="Center"/>
            </StackPanel>

            <Label Grid.Row="4" Grid.Column="0" Content="GPU Layers / Temp:" FontWeight="Bold" VerticalAlignment="Center"/>
            <StackPanel Grid.Row="4" Grid.Column="1" Grid.ColumnSpan="2" Orientation="Horizontal" Margin="0,4,0,4">
                <TextBox Name="GpuLayersBox" Width="80" Height="26" VerticalContentAlignment="Center" Margin="0,0,18,0" ToolTip="Use 'auto' (recommended with --fit on), blank to omit, 'all'/'99' (full GPU), or '0' (CPU only)"/>
                <Label Content="Temp:" FontWeight="Bold" VerticalAlignment="Center"/>
                <TextBox Name="TempBox" Width="60" Height="26" VerticalContentAlignment="Center" Margin="0,0,18,0"/>
                <Label Content="Seed:" FontWeight="Bold" VerticalAlignment="Center"/>
                <TextBox Name="SeedBox" Width="65" Height="26" VerticalContentAlignment="Center"/>
            </StackPanel>

            <Label Grid.Row="5" Grid.Column="0" Content="Extra CLI Args:" FontWeight="Bold" VerticalAlignment="Center"/>
            <TextBox Name="ExtraArgsBox" Grid.Row="5" Grid.Column="1" Grid.ColumnSpan="2" Height="26" VerticalContentAlignment="Center" Margin="0,4,0,4" ToolTip="Space-separated flags passed to llama-server.exe (e.g. --fit on --jinja --reasoning-budget 0 --parallel 1 -fa on -ctk q8_0 -ctv q8_0 -t 4)"/>

            <Label Grid.Row="6" Grid.Column="0" Content="Startup Timeout (s):" FontWeight="Bold" VerticalAlignment="Center"/>
            <TextBox Name="TimeoutBox" Grid.Row="6" Grid.Column="1" Width="80" HorizontalAlignment="Left" Height="26" VerticalContentAlignment="Center" Margin="0,4,0,4"/>

            <CheckBox Name="ReuseServerChk" Grid.Row="7" Grid.Column="1" Grid.ColumnSpan="2" Content="Reuse already-running llama-server on this host/port if detected" Margin="0,10,0,4"/>
            <CheckBox Name="AutoStopChk" Grid.Row="8" Grid.Column="1" Grid.ColumnSpan="2" Content="Automatically stop managed llama-server after summarization (frees RAM/VRAM)" Margin="0,4,0,4"/>
        </Grid>

        <TextBlock Name="TestStatusText" Grid.Row="2" Margin="0,8,0,8" TextWrapping="Wrap" FontSize="12" Foreground="#495057" Text="Tip: Download llama.cpp Windows binaries and a Gemma 4 E4B GGUF (Q4_K_M), then select both paths above."/>

        <DockPanel Grid.Row="3" Margin="0,8,0,0">
            <Button Name="TestBtn" DockPanel.Dock="Left" Content="Test Startup &amp; JSON Output" Padding="12,6" Background="#17A2B8" Foreground="White" FontWeight="Bold"/>
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button Name="SaveBtn" Content="Save Settings" Width="115" Height="30" Margin="0,0,10,0" Background="#28A745" Foreground="White" FontWeight="Bold" IsDefault="True"/>
                <Button Name="CancelBtn" Content="Cancel" Width="85" Height="30" IsCancel="True"/>
            </StackPanel>
        </DockPanel>
    </Grid>
</Window>
"@

    $Reader = New-Object System.Xml.XmlNodeReader $SettingsXAML
    $Dlg = [Windows.Markup.XamlReader]::Load($Reader)
    if ($null -ne $Owner -and $Owner.IsLoaded) { $Dlg.Owner = $Owner }

    $HaloUrlBox      = $Dlg.FindName("HaloUrlBox")
    $ServerPathBox   = $Dlg.FindName("ServerPathBox")
    $ModelPathBox    = $Dlg.FindName("ModelPathBox")
    $BrowseServerBtn = $Dlg.FindName("BrowseServerBtn")
    $BrowseModelBtn  = $Dlg.FindName("BrowseModelBtn")
    $HostBox         = $Dlg.FindName("HostBox")
    $PortBox         = $Dlg.FindName("PortBox")
    $CtxBox          = $Dlg.FindName("CtxBox")
    $GpuLayersBox    = $Dlg.FindName("GpuLayersBox")
    $TempBox         = $Dlg.FindName("TempBox")
    $SeedBox         = $Dlg.FindName("SeedBox")
    $ExtraArgsBox    = $Dlg.FindName("ExtraArgsBox")
    $TimeoutBox      = $Dlg.FindName("TimeoutBox")
    $ReuseServerChk  = $Dlg.FindName("ReuseServerChk")
    $AutoStopChk     = $Dlg.FindName("AutoStopChk")
    $TestStatusText  = $Dlg.FindName("TestStatusText")
    $TestBtn         = $Dlg.FindName("TestBtn")
    $SaveBtn         = $Dlg.FindName("SaveBtn")

    $HaloUrlBox.Text    = [string]$Config.halo_url
    $ServerPathBox.Text = [string]$Config.llama_server_path
    $ModelPathBox.Text  = [string]$Config.model_path
    $HostBox.Text       = [string]$Config.host
    $PortBox.Text       = [string]$Config.port
    $CtxBox.Text        = [string]$Config.ctx_size
    $GpuLayersBox.Text  = [string]$Config.n_gpu_layers
    $TempBox.Text       = [string]$Config.temperature
    $SeedBox.Text       = [string]$Config.seed
    $ExtraArgsBox.Text  = (@($Config.extra_args) -join " ")
    $TimeoutBox.Text    = [string]$Config.startup_timeout_seconds
    $ReuseServerChk.IsChecked = [bool]$Config.reuse_existing_server
    $AutoStopChk.IsChecked    = [bool]$Config.auto_stop_managed_server

    $BuildConfigFromUI = {
        $PortVal = 8089; [int]::TryParse($PortBox.Text, [ref]$PortVal) | Out-Null
        $CtxVal  = 8192; [int]::TryParse($CtxBox.Text, [ref]$CtxVal) | Out-Null
        $TempVal = 0.1; [double]::TryParse($TempBox.Text, [ref]$TempVal) | Out-Null
        $SeedVal = 42; [int]::TryParse($SeedBox.Text, [ref]$SeedVal) | Out-Null
        $ToVal   = 90; [int]::TryParse($TimeoutBox.Text, [ref]$ToVal) | Out-Null
        $ExtraArr = @($ExtraArgsBox.Text.Trim() -split '\s+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })

        return [PSCustomObject]@{
            halo_url                 = $HaloUrlBox.Text.Trim().TrimEnd('/')
            llama_server_path        = $ServerPathBox.Text.Trim()
            model_path               = $ModelPathBox.Text.Trim()
            host                     = if ([string]::IsNullOrWhiteSpace($HostBox.Text)) { "127.0.0.1" } else { $HostBox.Text.Trim() }
            port                     = $PortVal
            ctx_size                 = $CtxVal
            n_gpu_layers             = $GpuLayersBox.Text.Trim()
            temperature              = $TempVal
            top_p                    = if ($null -ne $Config.top_p) { [double]$Config.top_p } else { 0.9 }
            seed                     = $SeedVal
            extra_args               = $ExtraArr
            reuse_existing_server    = [bool]$ReuseServerChk.IsChecked
            auto_stop_managed_server = [bool]$AutoStopChk.IsChecked
            startup_timeout_seconds  = $ToVal
        }
    }

    $BrowseServerBtn.Add_Click({
        $Ofd = New-Object Microsoft.Win32.OpenFileDialog
        $Ofd.Title = "Select llama-server.exe"
        $Ofd.Filter = "llama-server.exe|llama-server.exe|Executable files (*.exe)|*.exe|All files (*.*)|*.*"
        if ($Ofd.ShowDialog() -eq $true) { $ServerPathBox.Text = $Ofd.FileName }
    })

    $BrowseModelBtn.Add_Click({
        $Ofd = New-Object Microsoft.Win32.OpenFileDialog
        $Ofd.Title = "Select GGUF Model File (e.g. Gemma 4 E4B)"
        $Ofd.Filter = "GGUF Models (*.gguf)|*.gguf|All files (*.*)|*.*"
        if ($Ofd.ShowDialog() -eq $true) { $ModelPathBox.Text = $Ofd.FileName }
    })

    $TestBtn.Add_Click({
        $TestBtn.IsEnabled = $false
        $TestStatusText.Foreground = "#0056B3"
        $TestCfg = &$BuildConfigFromUI
        $Handle = $null
        $Sw = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            $Handle = Start-ManagedLlamaServer -Config $TestCfg -Paths $Paths -StatusCallback {
                param($Msg)
                $TestStatusText.Text = $Msg
                [System.Windows.Forms.Application]::DoEvents()
            }
            $TestStatusText.Text = "Server healthy! Testing strict JSON Schema response..."
            [System.Windows.Forms.Application]::DoEvents()

            $Schema = @{
                type = "object"
                properties = @{ status = @{ type = "string" } }
                required = @("status")
                additionalProperties = $false
            }
            $Res = Invoke-LlamaJsonChat -BaseUrl $Handle.BaseUrl -Config $TestCfg -SystemPrompt "Reply with JSON setting status to ok." -UserPrompt "Ping" -SchemaName "ping" -JsonSchema $Schema -TimeoutSec 45
            $Sw.Stop()
            $TestStatusText.Foreground = "#155724"
            $TestStatusText.Text = "Success in $([math]::Round($Sw.Elapsed.TotalSeconds, 1))s! JSON response: status='$($Res.status)'."
        } catch {
            $Sw.Stop()
            $TestStatusText.Foreground = "#721C24"
            $TestStatusText.Text = "Test failed: $($_.Exception.Message)"
        } finally {
            if ($null -ne $Handle) { Stop-ManagedLlamaServer -ServerHandle $Handle -Config $TestCfg }
            $TestBtn.IsEnabled = $true
        }
    })

    $SaveBtn.Add_Click({
        $NewCfg = &$BuildConfigFromUI
        Save-AiConfig -Paths $Paths -Config $NewCfg
        $Dlg.DialogResult = $true
    })

    return ($Dlg.ShowDialog() -eq $true)
}
