# Atualiza o Consolidador CBA em todas as copias deste usuario, onde quer que estejam: a que esta aberta,
# as dos atalhos (barra de tarefas, Area de Trabalho, menu Iniciar), a instalada e as da pasta do usuario
# (OneDrive incluido). Da 1.8 em diante o app se atualiza sozinho; isto so e preciso uma vez.
# Uso (Win+R ou cmd):
#   powershell -nop -c "[Net.ServicePointManager]::SecurityProtocol=3072;irm https://github.com/GabrielHG77/service-desk-fullstack/raw/refs/heads/claude/understand-query-code-yv85xs/consolidador-cba/dist/atualizar.ps1|iex"
& {
    $ErrorActionPreference = 'Stop'
    $base = 'https://github.com/GabrielHG77/service-desk-fullstack/raw/refs/heads/claude/understand-query-code-yv85xs/consolidador-cba/dist/'
    $skip = 'antigo|novo|atualizacao|baixando'

    function Test-Ours([string]$p) {
        if (-not $p) { return $false }
        $name = [IO.Path]::GetFileName($p)
        if ($name -notlike 'Consolidador*.exe' -or $name -match $skip) { return $false }
        if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { return $false }
        $prod = ''
        try { $prod = [Diagnostics.FileVersionInfo]::GetVersionInfo($p).ProductName } catch {}
        return (-not $prod) -or ($prod -like '*Consolidador*')
    }

    $found = New-Object 'System.Collections.Generic.List[string]'
    function Add-Copy([string]$p) {
        if (-not (Test-Ours $p)) { return }
        $full = [IO.Path]::GetFullPath($p)
        foreach ($f in $found) { if ($f -ieq $full) { return } }
        $found.Add($full)
    }

    try {
        Write-Host ''
        Write-Host 'Consolidador CBA: procurando as copias deste computador...'

        # 1. a que esta aberta agora
        $running = @(Get-Process -Name 'Consolidador*' -ErrorAction SilentlyContinue | Where-Object { $_.Path -and (Test-Ours $_.Path) })
        foreach ($pr in $running) { Add-Copy $pr.Path }

        # 2. as dos atalhos: barra de tarefas, Area de Trabalho, menu Iniciar
        $dirs = @(
            (Join-Path $env:APPDATA 'Microsoft\Internet Explorer\Quick Launch\User Pinned\TaskBar'),
            [Environment]::GetFolderPath('Desktop'),
            [Environment]::GetFolderPath('CommonDesktopDirectory'),
            [Environment]::GetFolderPath('Programs')
        )
        try {
            $sh = New-Object -ComObject WScript.Shell
            foreach ($d in $dirs) {
                if (-not $d -or -not (Test-Path -LiteralPath $d)) { continue }
                foreach ($lnk in @(Get-ChildItem -LiteralPath $d -Filter '*.lnk' -Recurse -ErrorAction SilentlyContinue)) {
                    try { Add-Copy $sh.CreateShortcut($lnk.FullName).TargetPath } catch {}
                }
            }
        } catch {}

        # 3. a instalada (Configuracoes > Aplicativos)
        try {
            $loc = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\ConsolidadorCBA' -ErrorAction Stop).InstallLocation
            if ($loc) { Add-Copy (Join-Path $loc 'ConsolidadorCBA.exe') }
        } catch {}

        # 4. qualquer outra na pasta do usuario (Downloads, Documentos, OneDrive...); AppData fica de fora (so cache)
        Write-Host 'Olhando a pasta do usuario (pode levar um minuto)...'
        try {
            Get-ChildItem -LiteralPath $env:USERPROFILE -Filter 'Consolidador*.exe' -File -ErrorAction SilentlyContinue |
                ForEach-Object { Add-Copy $_.FullName }
            Get-ChildItem -LiteralPath $env:USERPROFILE -Directory -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -ne 'AppData' } |
                ForEach-Object { Get-ChildItem -LiteralPath $_.FullName -Filter 'Consolidador*.exe' -Recurse -File -ErrorAction SilentlyContinue } |
                ForEach-Object { Add-Copy $_.FullName }
        } catch {}

        if ($found.Count -eq 0) {
            Write-Host ''
            Write-Host 'Nenhuma copia do Consolidador CBA foi encontrada.' -ForegroundColor Yellow
            Write-Host 'Abra o Consolidador (do jeito que voce sempre abre) e rode este comando de novo com ele aberto.'
            return
        }

        # baixa a versao publicada e confere com o SHA-256 do version.txt
        Write-Host 'Baixando a versao nova...'
        $wc = New-Object Net.WebClient
        $wc.UseDefaultCredentials = $true
        if ($wc.Proxy) { $wc.Proxy.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials }
        $wc.Headers.Add('Cache-Control', 'no-cache')
        $info = @(($wc.DownloadString($base + 'version.txt')) -split '\s+' | Where-Object { $_ })
        if ($info.Count -lt 2) { throw 'nao consegui ler a versao publicada (version.txt)' }
        $tmp = Join-Path $env:TEMP 'ConsolidadorCBA.novo.exe'
        $wc.DownloadFile($base + 'ConsolidadorCBA.exe', $tmp)
        if ((Get-FileHash -LiteralPath $tmp -Algorithm SHA256).Hash -ne $info[1]) {
            throw 'o download veio incompleto (talvez a versao nova ainda esteja sendo publicada). Rode de novo daqui a alguns minutos.'
        }

        # fecha as copias abertas, troca todas e abre de novo a que estava aberta
        $wasOpen = @($running | ForEach-Object { [IO.Path]::GetFullPath($_.Path) } | Select-Object -Unique)
        if ($running.Count -gt 0) {
            $running | Stop-Process -Force -ErrorAction SilentlyContinue
            Start-Sleep -Seconds 2
        }

        Write-Host ''
        $done = New-Object 'System.Collections.Generic.List[string]'
        foreach ($p in $found) {
            try {
                try {
                    Copy-Item -LiteralPath $tmp -Destination $p -Force
                } catch {
                    # em uso: o Windows deixa renomear um programa aberto, nao sobrescrever
                    $old = Join-Path (Split-Path -Parent $p) 'ConsolidadorCBA.antigo.exe'
                    Remove-Item -LiteralPath $old -Force -ErrorAction SilentlyContinue
                    Rename-Item -LiteralPath $p -NewName 'ConsolidadorCBA.antigo.exe'
                    Copy-Item -LiteralPath $tmp -Destination $p -Force
                }
                Unblock-File -LiteralPath $p -ErrorAction SilentlyContinue
                $done.Add($p)
                Write-Host ('  OK   versao {0}  ->  {1}' -f $info[0], $p) -ForegroundColor Green
            } catch {
                Write-Host ('  ERRO {0}: {1}' -f $p, $_.Exception.Message) -ForegroundColor Red
            }
        }
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue

        $open = @($wasOpen | Where-Object { $done -contains $_ })
        if ($open.Count -eq 0 -and $done.Count -gt 0) { $open = @($done[0]) }
        foreach ($p in $open) { Start-Process -FilePath $p -WorkingDirectory (Split-Path -Parent $p) }

        Write-Host ''
        if ($done.Count -gt 0) {
            Write-Host ('Pronto: Consolidador CBA {0}. Daqui pra frente ele se atualiza sozinho.' -f $info[0]) -ForegroundColor Green
        }
    } catch {
        Write-Host ''
        Write-Host ('Nao deu certo: ' + $_.Exception.Message) -ForegroundColor Red
    } finally {
        Write-Host ''
        Read-Host 'Pressione Enter para fechar' | Out-Null
    }
}
