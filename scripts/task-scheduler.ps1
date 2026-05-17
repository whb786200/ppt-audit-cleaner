# 定时任务配置脚本
# 功能：设置Windows计划任务，自动执行PPT审核清洗工作流
# 日期：2026-05-05

param(
    [switch]$Setup,
    [switch]$Remove,
    [switch]$View
)

# 配置
$TaskPrefix = "PPTAudit"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$WorkflowScript = "$ScriptDir\workflow.ps1"

# 任务时间配置
$Schedule = @{
    UploadTime = "07:30"      # 上传任务执行时间
    BeautifyTime = "18:30"    # 美化任务执行时间
    CleanInterval = 30         # 清理任务间隔（分钟）
}

# 任务名称
$UploadTaskName = "$TaskPrefix_Upload"
$CleanTaskName = "$TaskPrefix_Clean"
$BeautifyTaskName = "$TaskPrefix_Beautify"

# 创建上传任务
function New-UploadTask {
    Write-Host "[创建] 上传任务：$UploadTaskName" -ForegroundColor Cyan
    
    $action = New-ScheduledTaskAction -Execute "PowerShell.exe" -Argument "-NoExit -ExecutionPolicy Bypass -File `"$WorkflowScript`" -UploadOnly"
    $trigger = New-ScheduledTaskTrigger -Daily -At $Schedule.UploadTime
    
    $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable
    
    try {
        Register-ScheduledTask -TaskName $UploadTaskName -Action $action -Trigger $trigger -Settings $settings -Description "百度文库PPT上传任务，每天执行" -Force
        Write-Host "  [成功] 任务已创建" -ForegroundColor Green
    } catch {
        Write-Host "  [失败] $($_.Exception.Message)" -ForegroundColor Red
    }
}

# 创建清理任务
function New-CleanTask {
    Write-Host "[创建] 清理任务：$CleanTaskName" -ForegroundColor Cyan
    
    $action = New-ScheduledTaskAction -Execute "PowerShell.exe" -Argument "-NoExit -ExecutionPolicy Bypass -File `"$WorkflowScript`" -CleanOnly"
    $trigger = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes $Schedule.CleanInterval) -RepetitionDuration ([TimeSpan]::MaxValue)
    
    $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable
    
    try {
        Register-ScheduledTask -TaskName $CleanTaskName -Action $action -Trigger $trigger -Settings $settings -Description "百度文库清理任务，持续执行" -Force
        Write-Host "  [成功] 任务已创建" -ForegroundColor Green
    } catch {
        Write-Host "  [失败] $($_.Exception.Message)" -ForegroundColor Red
    }
}

# 创建美化任务
function New-BeautifyTask {
    Write-Host "[创建] 美化任务：$BeautifyTaskName" -ForegroundColor Cyan
    
    $action = New-ScheduledTaskAction -Execute "PowerShell.exe" -Argument "-NoExit -ExecutionPolicy Bypass -File `"$WorkflowScript`" -BeautifyOnly"
    $trigger = New-ScheduledTaskTrigger -Daily -At $Schedule.BeautifyTime
    
    $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable
    
    try {
        Register-ScheduledTask -TaskName $BeautifyTaskName -Action $action -Trigger $trigger -Settings $settings -Description "百度文库PPT美化任务，每天执行" -Force
        Write-Host "  [成功] 任务已创建" -ForegroundColor Green
    } catch {
        Write-Host "  [失败] $($_.Exception.Message)" -ForegroundColor Red
    }
}

# 删除所有任务
function Remove-AllTasks {
    Write-Host "`n[删除所有PPT审核清洗相关任务]" -ForegroundColor Yellow
    
    $tasks = @($UploadTaskName, $CleanTaskName, $BeautifyTaskName)
    
    foreach ($taskName in $tasks) {
        try {
            $task = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
            if ($task) {
                Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
                Write-Host "  [删除] $taskName" -ForegroundColor Green
            } else {
                Write-Host "  [跳过] $taskName 不存在" -ForegroundColor Gray
            }
        } catch {
            Write-Host "  [失败] 删除 $taskName ：$($_.Exception.Message)" -ForegroundColor Red
        }
    }
}

# 查看所有任务
function View-AllTasks {
    Write-Host "`n[查看PPT审核清洗相关任务]" -ForegroundColor Cyan
    
    $tasks = Get-ScheduledTask | Where-Object { $_.TaskName -like "$TaskPrefix*" }
    
    if ($tasks.Count -eq 0) {
        Write-Host "  没有找到相关任务" -ForegroundColor Gray
        return
    }
    
    foreach ($task in $tasks) {
        Write-Host "`n任务名称：$($task.TaskName)" -ForegroundColor White
        Write-Host "  状态：$($task.State)"
        
        $info = Get-ScheduledTaskInfo -TaskName $task.TaskName
        if ($info) {
            Write-Host "  下次执行：$($info.NextRunTime)"
            Write-Host "  上次执行：$($info.LastRunTime)"
            Write-Host "  上次结果：$($info.LastTaskResult)"
        }
    }
}

# 主函数
function Main {
    Write-Host "`n########################################" -ForegroundColor Magenta
    Write-Host "#  PPT审核清洗定时任务配置工具  #" -ForegroundColor Magenta
    Write-Host "########################################" -ForegroundColor Magenta
    
    if ($Setup) {
        Write-Host "`n[设置定时任务]" -ForegroundColor Cyan
        Write-Host "上传时间：$($Schedule.UploadTime)" -ForegroundColor Gray
        Write-Host "美化时间：$($Schedule.BeautifyTime)" -ForegroundColor Gray
        Write-Host "清理间隔：$($Schedule.CleanInterval) 分钟" -ForegroundColor Gray
        
        New-UploadTask
        New-CleanTask
        New-BeautifyTask
        
        Write-Host "`n[设置完成]" -ForegroundColor Green
        Write-Host "任务列表：" -ForegroundColor White
        Get-ScheduledTask | Where-Object { $_.TaskName -like "$TaskPrefix*" } | Select-Object TaskName, State | Format-Table
        
    } elseif ($Remove) {
        Remove-AllTasks
        
    } elseif ($View) {
        View-AllTasks
        
    } else {
        Write-Host "`n用法：" -ForegroundColor Yellow
        Write-Host "  -Setup    : 创建定时任务" -ForegroundColor White
        Write-Host "  -Remove   : 删除所有定时任务" -ForegroundColor White
        Write-Host "  -View     : 查看定时任务状态" -ForegroundColor White
        Write-Host ""
        Write-Host "示例：" -ForegroundColor Yellow
        Write-Host "  .\task-scheduler.ps1 -Setup" -ForegroundColor White
        Write-Host "  .\task-scheduler.ps1 -View" -ForegroundColor White
        Write-Host "  .\task-scheduler.ps1 -Remove" -ForegroundColor White
    }
}

Main