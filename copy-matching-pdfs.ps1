# 设置 UTF-8 编码：输入/输出/文件操作都统一为 UTF-8
[System.Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$PSDefaultParameterValues['*:Encoding'] = 'UTF8'
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8

# 检查 target 目录
$targetDir = ".\target"
if (-not (Test-Path $targetDir)) {
    New-Item -ItemType Directory -Path $targetDir | Out-Null
    Write-Host "已创建 target 目录。"
}

# 检查 name.txt
if (-not (Test-Path .\name.txt)) {
    # 使用 UTF-8 无 BOM 编码创建 name.txt，避免乱码
    $utf8NoBom = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText(".\name.txt", "请在此文件中填写姓名，每行一个姓名", $utf8NoBom)
    Write-Host "未检测到 name.txt，已为您创建。"
    Write-Host "请将所有需要匹配的姓名复制到 name.txt，每行一个姓名。"
    Write-Host "编辑完成后请重新运行本程序。"
    Write-Host ""
    Write-Host "按任意键退出..."
    $x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit
}

# 始终用 UTF8 编码读取 name.txt，支持中文和 Unicode
# 以 UTF8 编码读取并去掉空行/首尾空格，避免空行或 BOM 导致的问题
$userNames = Get-Content -Path .\name.txt -Encoding UTF8 | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" }

# 检查重复姓名
$duplicateNames = $userNames | Group-Object | Where-Object { $_.Count -gt 1 }
if ($duplicateNames) {
    Write-Host "发现重复姓名："
    foreach ($dup in $duplicateNames) {
        Write-Host ("  " + $dup.Name + " 出现 " + $dup.Count + " 次")
    }
}
if (-not $duplicateNames) {
    Write-Host "没有重复姓名。"
}

# 唯一姓名列表
$uniqueNames = $userNames | Sort-Object | Get-Unique

Write-Host ("姓名总数：" + $userNames.Count)
Write-Host ("唯一姓名数：" + $uniqueNames.Count)

# 清空 target 目录
if (Test-Path $targetDir) {
    Get-ChildItem $targetDir | Remove-Item -Force
    Write-Host "已清空 target 目录。"
}

# 获取所有 pdf 文件（仅文件，包括所有子目录，但排除 target 目录）并列出数量
$pdfFiles = Get-ChildItem -Path . -Filter *.pdf -File -Recurse | Where-Object {
    -not ($_.FullName -like "*\target\*" -or $_.FullName -like "*/target/*")
}
Write-Host ("当前目录及子目录下 PDF 文件数（已排除 target 目录）：" + $pdfFiles.Count)

# 匹配并复制（模糊匹配：文件名（不含扩展）只要包含目标姓名即视为匹配，忽略大小写）
$matchedNames = @()
$namesWithMultipleMatches = @()

foreach ($name in $uniqueNames) {
    # 跳过空名称（多余保险）
    if ([string]::IsNullOrWhiteSpace($name)) { continue }

    # 使用 BaseName（不含扩展名）进行包含匹配
    # 对中文和 Unicode 字符，使用 Contains（内置的 .NET 字符串包含）避免编码问题
    $matched = $pdfFiles | Where-Object {
        try {
            $_.BaseName.ToLower().Contains($name.ToLower())
        } catch {
            $false
        }
    }

    if ($matched.Count -gt 0) {
        foreach ($file in $matched) {
            Copy-Item $file.FullName -Destination $targetDir -Force
            # 显示相对路径（源位置）和文件名
            $relativePath = Resolve-Path -Path $file.FullName -Relative
            Write-Host ("已复制：$relativePath")
        }
        $matchedNames += $name

        if ($matched.Count -gt 1) {
            # 记录匹配到多个 PDF 的姓名和对应文件名（含相对路径）
            $fileInfo = $matched | ForEach-Object { 
                (Resolve-Path -Path $_.FullName -Relative)
            }
            $namesWithMultipleMatches += @{ Name = $name; Files = $fileInfo }
        }
    }
}

# 统计未命中的姓名
$notFoundNames = $uniqueNames | Where-Object { $matchedNames -notcontains $_ }

Write-Host ("命中的姓名数：" + $matchedNames.Count)
Write-Host ("未找到对应 PDF 的姓名数：" + $notFoundNames.Count)

if ($notFoundNames.Count -gt 0) {
    Write-Host "未找到对应 PDF 的姓名如下："
    foreach ($n in $notFoundNames) {
        Write-Host ("  " + $n)
    }
}

# 输出那些匹配到多个 PDF 的姓名（以及匹配到的文件列表）
if ($namesWithMultipleMatches.Count -gt 0) {
    Write-Host "`n以下姓名匹配到多个 PDF（姓名 => 匹配到的文件）："
    foreach ($entry in $namesWithMultipleMatches) {
        Write-Host ("- " + $entry.Name + " （数量：" + $entry.Files.Count + ")：")
        foreach ($f in $entry.Files) {
            Write-Host ("    " + $f)
        }
    }
}

Write-Host ""
Write-Host "按任意键退出..."
$x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")