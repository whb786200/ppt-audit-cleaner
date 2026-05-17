# 百度文库PPT审核清洗自动化工作流
# 功能：上传、清理、美化全流程自动化
# 日期：2026-05-05

param(
    [switch]$UploadOnly,
    [switch]$CleanOnly,
    [switch]$BeautifyOnly,
    [switch]$FullWorkflow
)

# 配置路径
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$SkillDir = Split-Path -Parent $ScriptDir
$PythonScript = "$SkillDir\scripts\audit_clean.py"
$RenameScript = "$SkillDir\scripts\rename_helper.py"

# 百度文库文件夹配置
$BaseDir = "C:\百度文库"
$UploadDir = "$BaseDir\待上传"
$PPTGarageDir = "$BaseDir\PPT仓库"
$BeautifiedDir = "$BaseDir\已美化"
$BackupDir = "$BaseDir\备份"
$CleanedDir = "$BaseDir\已清洗"

# 创建目录
function Ensure-Directories {
    @($UploadDir, $PPTGarageDir, $BeautifiedDir, $BackupDir, $CleanedDir) | ForEach-Object {
        if (!(Test-Path $_)) {
            New-Item -ItemType Directory -Force -Path $_ | Out-Null
            Write-Host "[创建目录] $_" -ForegroundColor Cyan
        }
    }
}

# 日志函数
function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logMessage = "[$timestamp] [$Level] $Message"
    
    switch ($Level) {
        "ERROR" { Write-Host $logMessage -ForegroundColor Red }
        "SUCCESS" { Write-Host $logMessage -ForegroundColor Green }
        "WARNING" { Write-Host $logMessage -ForegroundColor Yellow }
        default { Write-Host $logMessage }
    }
    
    # 写入日志文件
    $logFile = "$BaseDir\logs\workflow_$(Get-Date -Format 'yyyyMMdd').log"
    $logDir = Split-Path -Parent $logFile
    if (!(Test-Path $logDir)) { New-Item -ItemType Directory -Force -Path $logDir | Out-Null }
    Add-Content -Path $logFile -Value $logMessage -Encoding UTF8
}

# 模块1：上传文档
function Invoke-UploadModule {
    Write-Host "`n========================================" -ForegroundColor Magenta
    Write-Host "模块1：文档上传" -ForegroundColor Magenta
    Write-Host "========================================" -ForegroundColor Magenta
    
    Ensure-Directories
    
    # 检查待上传文件夹
    $files = Get-ChildItem -Path $UploadDir -File | Where-Object { 
        $_.Extension -in @('.pdf', '.pptx', '.docx') 
    }
    
    if ($files.Count -eq 0) {
        Write-Log "待上传文件夹为空" "WARNING"
        return
    }
    
    Write-Log "找到 $($files.Count) 个待上传文件"
    
    # 显示待上传文件列表
    $files | ForEach-Object { 
        Write-Host "  - $($_.Name) ($([math]::Round($_.Length/1KB, 2)) KB)" 
    }
    
    # 审核预检
    Write-Host "`n[审核预检]" -ForegroundColor Yellow
    $passCount = 0
    $failCount = 0
    
    foreach ($file in $files) {
        $issues = @()
        
        # 检查文件名
        if ($file.BaseName.Length -lt 10) {
            $issues += "文件名过短"
        }
        
        # 检查文件大小
        if ($file.Length -lt 100KB) {
            $issues += "文件过小"
        }
        if ($file.Length -gt 50MB) {
            $issues += "文件过大"
        }
        
        # 检查关键词
        $requiredKeywords = @('方案', '标准', '规范', '指南', '流程', '技术', '施工')
        $hasKeyword = $false
        foreach ($keyword in $requiredKeywords) {
            if ($file.BaseName -match $keyword) {
                $hasKeyword = $true
                break
            }
        }
        if (!$hasKeyword) {
            $issues += "缺少专业关键词"
        }
        
        if ($issues.Count -eq 0) {
            Write-Host "  [通过] $($file.Name)" -ForegroundColor Green
            $passCount++
        } else {
            Write-Host "  [需优化] $($file.Name)" -ForegroundColor Yellow
            $issues | ForEach-Object { Write-Host "         - $_" -ForegroundColor Yellow }
            $failCount++
        }
    }
    
    Write-Host "`n预检结果：通过 $passCount 个，需优化 $failCount 个" -ForegroundColor Cyan
    
    # 询问是否继续上传
    $confirm = Read-Host "`n是否开始上传？(y/n)"
    if ($confirm -ne 'y') {
        Write-Log "用户取消上传" "WARNING"
        return
    }
    
    # 执行上传（这里需要根据实际百度文库上传方式实现）
    Write-Log "开始上传文件..." "INFO"
    Write-Host "[提示] 请在浏览器中手动完成上传操作" -ForegroundColor Yellow
    Write-Host "上传地址：https://cuttlefish.baidu.com/shopmis#/commodityManage/documentation" -ForegroundColor Cyan
    
    # 上传成功后移动文件
    # Move-Item -Path "$UploadDir\$($file.Name)" -Destination "$BackupDir\$($file.Name)"
}

# 模块2：清理未通过文档
function Invoke-CleanModule {
    Write-Host "`n========================================" -ForegroundColor Magenta
    Write-Host "模块2：未通过文档清理" -ForegroundColor Magenta
    Write-Host "========================================" -ForegroundColor Magenta
    
    Write-Log "开始清理未通过文档..." "INFO"
    
    # 调用浏览器自动化清理脚本
    $cleanScript = "$SkillDir\..\baidu-wenku-cleaner\scripts\auto-clean.ps1"
    
    if (Test-Path $cleanScript) {
        & $cleanScript -MaxPages 30
    } else {
        Write-Log "清理脚本不存在：$cleanScript" "ERROR"
    }
}

# 模块3：PPT清洗美化
function Invoke-BeautifyModule {
    Write-Host "`n========================================" -ForegroundColor Magenta
    Write-Host "模块3：PPT清洗美化" -ForegroundColor Magenta
    Write-Host "========================================" -ForegroundColor Magenta
    
    Ensure-Directories
    
    # 检查PPT仓库
    $pptFiles = Get-ChildItem -Path $PPTGarageDir -File -Filter "*.pptx"
    
    if ($pptFiles.Count -eq 0) {
        Write-Log "PPT仓库为空" "WARNING"
        return
    }
    
    Write-Log "找到 $($pptFiles.Count) 个PPT文件待处理"
    
    # 备份原始文件
    Write-Host "`n[备份原始文件]" -ForegroundColor Yellow
    foreach ($ppt in $pptFiles) {
        $backupPath = "$BackupDir\$($ppt.Name)"
        if (!(Test-Path $backupPath)) {
            Copy-Item -Path $ppt.FullName -Destination $backupPath
            Write-Host "  [备份] $($ppt.Name) -> $BackupDir" -ForegroundColor Cyan
        }
    }
    
    # 执行敏感词检测和清洗
    Write-Host "`n[敏感词检测与清洗]" -ForegroundColor Yellow
    
    foreach ($ppt in $pptFiles) {
        Write-Host "  处理：$($ppt.Name)" 
        
        # 调用Python脚本进行审核清洗
        $outputFile = "$CleanedDir\$($ppt.Name)"
        
        python $PythonScript --input $ppt.FullName --output $CleanedDir
        
        # 调用重命名脚本
        python $RenameScript --input "$CleanedDir\$($ppt.Name)" --output $BeautifiedDir --rule baidu_wenku
    }
    
    Write-Log "PPT清洗美化完成" "SUCCESS"
}

# 主流程
function Start-MainWorkflow {
    Write-Host "`n########################################" -ForegroundColor Magenta
    Write-Host "#  百度文库PPT审核清洗自动化工作流  #" -ForegroundColor Magenta
    Write-Host "########################################" -ForegroundColor Magenta
    
    $startTime = Get-Date
    
    Ensure-Directories
    
    if ($FullWorkflow) {
        # 完整工作流
        Invoke-UploadModule
        Invoke-CleanModule
        Invoke-BeautifyModule
    } elseif ($UploadOnly) {
        Invoke-UploadModule
    } elseif ($CleanOnly) {
        Invoke-CleanModule
    } elseif ($BeautifyOnly) {
        Invoke-BeautifyModule
    } else {
        # 默认执行完整工作流
        Invoke-UploadModule
        Invoke-CleanModule
        Invoke-BeautifyModule
    }
    
    $endTime = Get-Date
    $duration = $endTime - $startTime
    
    Write-Host "`n========================================" -ForegroundColor Magenta
    Write-Host "工作流执行完成！" -ForegroundColor Magenta
    Write-Host "耗时：$($duration.ToString('mm\ss\秒'))" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Magenta
    
    Write-Log "工作流执行完成，耗时：$($duration.ToString('mm\ss\秒'))" "SUCCESS"
}

# 执行主流程
Start-MainWorkflow