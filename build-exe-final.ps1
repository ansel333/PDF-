# 使用 ps2exe 将 PowerShell 脚本转换为 EXE
# 前置要求：已安装 ps2exe

Write-Host "=====================================" -ForegroundColor Cyan
Write-Host "PowerShell 脚本 → EXE 转换工具" -ForegroundColor Cyan
Write-Host "=====================================" -ForegroundColor Cyan
Write-Host ""

# 检查 ps2exe 是否已安装
try {
    $ps2exeCmd = Get-Command ps2exe -ErrorAction Stop
    Write-Host "✓ 检测到 ps2exe：$($ps2exeCmd.Source)" -ForegroundColor Green
} catch {
    Write-Host "❌ 未检测到 ps2exe" -ForegroundColor Red
    Write-Host ""
    Write-Host "请先安装 ps2exe：" -ForegroundColor Yellow
    Write-Host "  以管理员身份打开 PowerShell，运行：" -ForegroundColor Yellow
    Write-Host "  Install-Script -Name ps2exe -Force" -ForegroundColor Yellow
    Write-Host ""
    exit 1
}

Write-Host ""

# 定义要转换的脚本
$scripts = @(
    @{
        PsFile = "copy-matching-pdfs.ps1"
        ExeFile = "copy-matching-pdfs.exe"
        Title = "按姓名复制PDF"
        Description = "从 name.txt 读取姓名，查找并复制 PDF 到 target 目录"
    },
    @{
        PsFile = "extract-names.ps1"
        ExeFile = "extract-names.exe"
        Title = "提取文件名到CSV"
        Description = "从 target 目录提取所有 PDF 文件名到 extracted.csv"
    },
    @{
        PsFile = "rename-pdfs.ps1"
        ExeFile = "rename-pdfs.exe"
        Title = "批量重命名PDF"
        Description = "根据 rename.xlsx 映射批量重命名 target 目录中的 PDF"
    }
)

$scriptDir = Get-Location
Write-Host "脚本位置：$scriptDir" -ForegroundColor Gray
Write-Host ""

# 转换脚本
$successCount = 0
$failureCount = 0

foreach ($script in $scripts) {
    $psFile = Join-Path $scriptDir $script.PsFile
    $exeFile = Join-Path $scriptDir $script.ExeFile
    
    if (-not (Test-Path $psFile)) {
        Write-Host "❌ 找不到：$($script.PsFile)" -ForegroundColor Red
        $failureCount++
        continue
    }
    
    Write-Host "正在转换：$($script.Title)" -ForegroundColor Yellow
    Write-Host "  源文件：$($script.PsFile)" -ForegroundColor Gray
    Write-Host "  目标文件：$($script.ExeFile)" -ForegroundColor Gray
    
    try {
        # 调用 ps2exe
        ps2exe -inputFile $psFile `
               -outputFile $exeFile `
               -title $script.Title `
               -description $script.Description `
               -version "1.0.0.0"
        
        if (Test-Path $exeFile) {
            Write-Host "✓ 转换成功！" -ForegroundColor Green
            $fileSize = (Get-Item $exeFile).Length / 1MB
            Write-Host "  文件大小：$([math]::Round($fileSize, 2)) MB" -ForegroundColor Gray
            $successCount++
        } else {
            Write-Host "❌ 转换失败：输出文件未生成" -ForegroundColor Red
            $failureCount++
        }
    } catch {
        Write-Host "❌ 转换失败：$($_.Exception.Message)" -ForegroundColor Red
        $failureCount++
    }
    
    Write-Host ""
}

Write-Host "=====================================" -ForegroundColor Cyan
Write-Host "转换完成" -ForegroundColor Cyan
Write-Host "=====================================" -ForegroundColor Cyan
Write-Host "成功：$successCount 个" -ForegroundColor Green
Write-Host "失败：$failureCount 个" -ForegroundColor $(if ($failureCount -gt 0) { 'Red' } else { 'Green' })
Write-Host ""

if ($successCount -gt 0) {
    Write-Host "✓ 已生成的 EXE 文件：" -ForegroundColor Green
    foreach ($script in $scripts) {
        $exeFile = Join-Path $scriptDir $script.ExeFile
        if (Test-Path $exeFile) {
            Write-Host "  • $($script.ExeFile)" -ForegroundColor Green
        }
    }
}

Write-Host ""
Write-Host "💡 使用方法：" -ForegroundColor Cyan
Write-Host "  双击 .exe 文件即可运行，无需 PowerShell" -ForegroundColor White
Write-Host ""
Write-Host "按任意键退出..."
$x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
