param(
    [int]$Port = 8770
)
# b963: loopback HTTP server for the native MSXML fixture.
# Handles one request per connection: /text (GET), /echo (POST), /xml (GET), else 404.
$listener = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, $Port)
$listener.Start()
Write-Output "LISTENING $Port"
while ($true) {
    $client = $listener.AcceptTcpClient()
    try {
        $stream = $client.GetStream()
        $reader = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::ASCII, $false, 1024, $true)
        $reqLine = $reader.ReadLine()
        $contentLength = 0
        $x = ""
        $cookie = ""
        while ($true) {
            $h = $reader.ReadLine()
            if ($null -eq $h -or $h -eq '') { break }
            if ($h -like 'Content-Length:*') { $contentLength = [int]$h.Substring(15).Trim() }
            if ($h -like 'X-B962:*') { $x = $h.Substring($h.IndexOf(':') + 1).Trim() }
            if ($h -like 'Cookie:*') { $cookie = $h.Substring($h.IndexOf(':') + 1).Trim() }
        }
        $path = ''
        if ($reqLine) {
            $parts = $reqLine.Split(' ')
            if ($parts.Length -ge 2) { $path = $parts[1] }
        }
        $reqBody = ''
        if ($contentLength -gt 0) {
            $buf = New-Object char[] $contentLength
            $got = 0
            while ($got -lt $contentLength) {
                $n = $reader.Read($buf, $got, $contentLength - $got)
                if ($n -le 0) { break }
                $got += $n
            }
            if ($got -gt 0) { $reqBody = -join $buf[0..($got - 1)] }
        }
        $bodyBytes = $null
        $extraHead = ""
        if ($path -eq '/text') {
            $body = 'B962-HELLO'
            $ctype = 'text/plain; charset=utf-8'
            $code = '200 OK'
        } elseif ($path -eq '/echo') {
            $body = 'ECHO:' + $reqBody + '|X-B962=' + $x
            $ctype = 'text/plain; charset=utf-8'
            $code = '200 OK'
        } elseif ($path -eq '/xml') {
            $body = '<r><v>42</v></r>'
            $ctype = 'text/xml; charset=utf-8'
            $code = '200 OK'
        } elseif ($path -eq '/slow') {
            Start-Sleep -Milliseconds 400
            $body = 'B962-HELLO'
            $ctype = 'text/plain; charset=utf-8'
            $code = '200 OK'
        } elseif ($path -eq '/gzip') {
            Add-Type -AssemblyName System.IO.Compression
            $ms = New-Object System.IO.MemoryStream
            $gz = New-Object System.IO.Compression.GZipStream($ms, [System.IO.Compression.CompressionMode]::Compress)
            $raw = [System.Text.Encoding]::ASCII.GetBytes('B967-GZIP-OK')
            $gz.Write($raw, 0, $raw.Length)
            $gz.Close()
            $bodyBytes = $ms.ToArray()
            $body = ""
            $ctype = 'text/plain; charset=utf-8'
            $code = '200 OK'
            $extraHead = "Content-Encoding: gzip`r`n"
        } elseif ($path -eq '/setcookie') {
            $body = 'COOKIE-SET'
            $ctype = 'text/plain; charset=utf-8'
            $code = '200 OK'
            $extraHead = "Set-Cookie: b967=1; Path=/`r`n"
        } elseif ($path -eq '/getcookie') {
            $body = 'COOKIE:' + $cookie
            $ctype = 'text/plain; charset=utf-8'
            $code = '200 OK'
        } else {
            $body = 'NOTFOUND'
            $ctype = 'text/plain; charset=utf-8'
            $code = '404 Not Found'
        }
        if ($null -eq $bodyBytes) { $bodyBytes = [System.Text.Encoding]::ASCII.GetBytes($body) }
        $head = "HTTP/1.1 $code`r`nContent-Type: $ctype`r`nX-B962-R: yes`r`n$($extraHead)Content-Length: $($bodyBytes.Length)`r`nConnection: close`r`n`r`n"
        $hb = [System.Text.Encoding]::ASCII.GetBytes($head)
        $bb = $bodyBytes
        $stream.Write($hb, 0, $hb.Length)
        $stream.Write($bb, 0, $bb.Length)
        $stream.Flush()
    } catch {
        # one bad connection must not stop the server
    } finally {
        $client.Close()
    }
}
