# PowerShell脚本：批量转换PPT格式
Add-Type -AssemblyName Microsoft.Office.Interop.PowerPoint
Add-Type -AssemblyName Office

$folder = 'C:\Users\19586\Desktop\PPT美化处理'
$outputDir = 'C:\Users\19586\Desktop\PPT美化处理\已审核'

if (!(Test-Path $outputDir)) { 
    New-Item -ItemType Directory -Force -Path $outputDir | Out-Null 
}

$pptFiles = Get-ChildItem -Path $folder -Filter '*.ppt*' -File

Write-Host "找到 $($pptFiles.Count) 个PPT文件"
Write-Host ""

$ppSaveAsFormat = @{pptx = 24; ppt = 16}

foreach ($file in $pptFiles) {
    Write-Host "[处理] $($file.Name)" -ForegroundColor Cyan
    
    try {
        $ppt = $null
        $ppt = New-Object -ComObject PowerPoint.Application
        $ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
        
        $sourcePath = $file.FullName
        $destName = [System.IO.Path]::GetFileNameWithoutExtension($file.Name) + '.pptx'
        $destPath = Join-Path $outputDir $destName
        
        Write-Host "  转换中..." -NoNewline
        
        if ($file.Extension -eq '.ppt') {
            $presentation = $ppt.Presentations.Open($sourcePath, $false, $false, $false)
            $presentation.SaveAs($destPath, $ppSaveAsFormat['pptx'])
            $presentation.Close()
        } else {
            Copy-Item $sourcePath -Destination $destPath -Force
        }
        
        Write-Host " 完成" -ForegroundColor Green
        Write-Host "  输出: $destName"
        
        if ($ppt) { $ppt.Quit() }
        $ppt = $null
        
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject([System.__ComObject]$ppt) | Out-Null
        
        Start-Sleep -Milliseconds 500
        
    } catch {
        Write-Host "  失败: $($_.Exception.Message)" -ForegroundColor Red
        if ($ppt) { 
            try { $ppt.Quit() } catch {}
            $ppt = $null
        }
    }
}

Write-Host ""
Write-Host "批量转换完成！"