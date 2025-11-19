# 设置 UTF-8 编码：输入/输出/文件操作都统一为 UTF-8
[System.Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$PSDefaultParameterValues['*:Encoding'] = 'UTF8'
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8

# 定义路径
$targetDir = ".\target"
$renameXlsxPath = ".\rename.xlsx"

# 检查 rename.xlsx 文件是否存在
if (-not (Test-Path $renameXlsxPath)) {
    Write-Host "错误：rename.xlsx 文件不存在。"
    Write-Host "请创建 rename.xlsx 文件，第一列为原文件名（不含扩展名），第二列为新文件名（不含扩展名）。"
    Write-Host "按任意键退出..."
    $x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit
}

# 检查 target 目录是否存在
if (-not (Test-Path $targetDir)) {
    Write-Host "错误：target 目录不存在。"
    Write-Host "按任意键退出..."
    $x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit
}

# 读取 Excel 文件
# 需要 Excel COM 对象，如果未安装 Office 可能失败
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $workbook = $excel.Workbooks.Open((Get-Item $renameXlsxPath).FullName)
    $worksheet = $workbook.Sheets.Item(1)
    
    # 读取所有非空行
    $renameMap = @{}
    $row = 1
    while ($true) {
        $oldName = $worksheet.Cells.Item($row, 1).Value()
        $newName = $worksheet.Cells.Item($row, 2).Value()
        
        if ([string]::IsNullOrWhiteSpace($oldName)) {
            break
        }
        
        # 去掉首尾空格
        $oldName = $oldName.Trim()
        $newName = $newName.Trim()
        
        if (-not [string]::IsNullOrWhiteSpace($newName)) {
            $renameMap[$oldName] = $newName
        }
        
        $row++
    }
    
    # 关闭 Excel
    $workbook.Close($false)
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    
} catch {
    Write-Host "错误：无法读取 Excel 文件。请确保已安装 Microsoft Excel。"
    Write-Host "错误信息：$($_.Exception.Message)"
    Write-Host "按任意键退出..."
    $x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit
}

Write-Host ("从 rename.xlsx 读取到 " + $renameMap.Count + " 个重命名映射。")

if ($renameMap.Count -eq 0) {
    Write-Host "rename.xlsx 中没有有效的映射数据。"
    Write-Host "按任意键退出..."
    $x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit
}

# 获取 target 目录中所有 PDF 文件
$pdfFiles = Get-ChildItem -Path $targetDir -Filter *.pdf -File
Write-Host ("target 目录中 PDF 文件数：" + $pdfFiles.Count)

if ($pdfFiles.Count -eq 0) {
    Write-Host "target 目录中没有 PDF 文件。"
    Write-Host "按任意键退出..."
    $x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit
}

# 执行重命名
$renamedCount = 0
$notFoundNames = @()
$renameResults = @()

foreach ($oldName in $renameMap.Keys) {
    $newName = $renameMap[$oldName]
    
    # 查找匹配的 PDF 文件
    $matchedFile = $pdfFiles | Where-Object { $_.BaseName -eq $oldName }
    
    if ($matchedFile) {
        $oldFilePath = $matchedFile.FullName
        $newFileName = $newName + ".pdf"
        $newFilePath = Join-Path $targetDir $newFileName
        
        try {
            # 检查新文件名是否已存在
            if (Test-Path $newFilePath) {
                Write-Host ("警告：目标文件已存在，跳过：$oldName -> $newName")
                $notFoundNames += $oldName
            } else {
                # 执行重命名
                Rename-Item -Path $oldFilePath -NewName $newFileName -Force
                Write-Host ("已重命名：$oldName => $newName")
                $renameResults += @{ OldName = $oldName; NewName = $newName }
                $renamedCount++
            }
        } catch {
            Write-Host ("错误：重命名失败 - $oldName，错误信息：$($_.Exception.Message)")
            $notFoundNames += $oldName
        }
    } else {
        Write-Host ("未找到：$oldName.pdf（跳过）")
        $notFoundNames += $oldName
    }
}

# 总结
Write-Host ""
Write-Host ("="*50)
Write-Host ("重命名完成：共成功重命名 " + $renamedCount + " 个文件。")

if ($renameResults.Count -gt 0) {
    Write-Host ""
    Write-Host "已重命名的文件列表（原名 => 新名）："
    foreach ($result in $renameResults) {
        Write-Host ("  " + $result.OldName + " => " + $result.NewName)
    }
}

if ($notFoundNames.Count -gt 0) {
    Write-Host ""
    Write-Host ("未处理的名字（共 " + $notFoundNames.Count + " 个）：")
    foreach ($name in $notFoundNames) {
        Write-Host ("  " + $name)
    }
}

Write-Host ("="*50)
Write-Host ""
Write-Host "按任意键退出..."
$x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
