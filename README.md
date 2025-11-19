# PDF 批量处理工具 - 项目文件夹

## 📁 文件清单

### 🎯 可执行程序 (EXE)
- **按姓名复制PDF.exe** (29.5 KB)
  - 按照 name.txt 中的姓名查找并复制 PDF 文件
  - 支持模糊匹配，递归扫描子目录
  
- **提取文件名到CSV.exe** (26.5 KB)
  - 从 target 目录提取所有 PDF 文件名
  - 导出为 UTF-8 with BOM 格式的 CSV（Excel 兼容）
  
- **批量重命名PDF.exe** (29.5 KB)
  - 根据 rename.xlsx 中的规则批量重命名 PDF
  - 需要 Excel 安装支持

### 📝 源代码 (PowerShell)
- **copy-matching-pdfs.ps1** (4.7 KB)
  - 按姓名复制 PDF 的 PowerShell 源脚本
  
- **extract-names.ps1** (1.9 KB)
  - 提取文件名的 PowerShell 源脚本
  
- **rename-pdfs.ps1** (4.9 KB)
  - 批量重命名的 PowerShell 源脚本
  
- **build-exe-final.ps1** (4.0 KB)
  - 使用 ps2exe 将 PS1 脚本转换为 EXE 的编译脚本

### 📚 文档
- **使用手册.md** (13.4 KB)
  - Markdown 格式的使用手册
  - 包含详细说明、常见问题、故障排除
  
- **使用手册.pdf** (173.5 KB)
  - 美化版 PDF 格式使用手册
  - 适合打印和交付给用户
  - 带彩色排版、表格、代码块

### 🎨 样式文件
- **styles.css** (2.2 KB)
  - HTML 到 PDF 转换时使用的 CSS 样式表
  - 定义排版、颜色、字体等

## 🚀 快速开始

### 方式 1：使用 EXE（推荐）
直接双击相应的 EXE 文件即可运行，无需安装任何软件。

### 方式 2：使用 PowerShell 脚本
```powershell
cd C:\Users\malcom\Documents\PDF小工具
.\copy-matching-pdfs.ps1
```

### 方式 3：重新编译 EXE
修改 PS1 脚本后，运行编译脚本重新生成 EXE：
```powershell
.\build-exe-final.ps1
```

## 📋 工作流

1. **第一步**：编辑 `name.txt`，输入需要查找的姓名（每行一个）
2. **第二步**：运行 `按姓名复制PDF.exe`
3. **第三步**（可选）：运行 `提取文件名到CSV.exe` 查看提取的文件名
4. **第四步**（可选）：编辑 `rename.xlsx`，运行 `批量重命名PDF.exe` 进行重命名

## 🔧 改进和维护

### 修改功能
1. 编辑对应的 `.ps1` 源脚本
2. 运行 `build-exe-final.ps1` 重新编译
3. 更新 `使用手册.md` 中的说明

### 更新 PDF 文档
1. 编辑 `使用手册.md`
2. 运行以下命令重新生成 PDF：
   ```powershell
   pandoc "使用手册.md" -o "使用手册.pdf" -s --css styles.css
   wkhtmltopdf --dpi 300 --enable-local-file-access "使用手册.html" "使用手册.pdf"
   ```

## 📦 依赖项

### 系统要求
- Windows 7 或更高版本
- 不需要安装 PowerShell（内置）

### 可选软件（仅用于开发）
- **Scoop**：包管理器（用于安装工具）
- **Pandoc**：文档转换工具
- **wkhtmltopdf**：HTML 到 PDF 转换工具
- **ps2exe**：PowerShell 到 EXE 转换工具
- **Excel**：用于编辑 rename.xlsx（不是必需）

## 📞 文件位置

所有文件位于：`C:\Users\malcom\Documents\PDF小工具\`

## 🎓 技术栈

- **语言**：PowerShell (Windows)
- **编码**：UTF-8
- **文档**：Markdown + PDF
- **打包**：ps2exe
- **PDF 生成**：wkhtmltopdf + Pandoc

## ✅ 功能特性

- ✅ 中文完全支持
- ✅ 递归目录扫描
- ✅ 模糊字符串匹配
- ✅ 自动 UTF-8 编码处理
- ✅ 详细的错误报告
- ✅ 无需外部依赖（EXE 已打包）
- ✅ 专业的 PDF 文档

---

**更新日期**：2025 年 11 月 19 日  
**版本**：1.0
