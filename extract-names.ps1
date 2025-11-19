# 设置 UTF-8 编码：输入/输出/文件操作都统一为 UTF-8
[System.Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$PSDefaultParameterValues['*:Encoding'] = 'UTF8'
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8

# 定义 target 目录和输出 CSV 文件路径
$targetDir = ".\target"
$csvFilePath = ".\extracted.csv"

# 检查 target 目录是否存在
if (-not (Test-Path $targetDir)) {
    Write-Host "错误：target 目录不存在。"
    Write-Host "按任意键退出..."
    $x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit
}

# 获取 target 目录中所有 PDF 文件（不递归）
$pdfFiles = Get-ChildItem -Path $targetDir -Filter *.pdf -File
Write-Host ("target 目录中 PDF 文件数：" + $pdfFiles.Count)

if ($pdfFiles.Count -eq 0) {
    Write-Host "target 目录中没有 PDF 文件。"
    Write-Host "按任意键退出..."
    $x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit
}

# 提取文件名（不含扩展名）
$fileNames = $pdfFiles | ForEach-Object { $_.BaseName }

# 每次运行都清空并重建 CSV 文件（使用 UTF-8 with BOM 编码，兼容 Excel 和其他软件）
if (Test-Path $csvFilePath) {
    Remove-Item $csvFilePath -Force
}

# 使用 UTF-8 with BOM 编码写入 CSV，Excel 能正确识别
# BOM（字节顺序标记）告诉 Excel 这是 UTF-8 文件
$utf8WithBom = New-Object System.Text.UTF8Encoding $true
$csvContent = $fileNames -join "`r`n"
[System.IO.File]::WriteAllText($csvFilePath, $csvContent, $utf8WithBom)

Write-Host ("已成功创建/更新 extracted.csv，共写入 " + $fileNames.Count + " 个文件名。")

# 显示已写入的文件名
Write-Host ""
Write-Host "已写入的文件名如下："
$fileNames | ForEach-Object {
    Write-Host ("  " + $_)
}

Write-Host ""
Write-Host "按任意键退出..."
$x = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
