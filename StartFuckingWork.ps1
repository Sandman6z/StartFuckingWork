# 1. 查找微信路径 - 优先执行微信多开
$wechatPath = $null
$possibleWechatPaths = @(
    # 标准英文名路径
    "${env:ProgramFiles(x86)}\Tencent\WeChat\WeChat.exe",
    "${env:ProgramFiles}\Tencent\WeChat\WeChat.exe",
    
    # 中文拼音名路径
    "${env:ProgramFiles}\Tencent\Weixin\Weixin.exe",
    "${env:ProgramFiles(x86)}\Tencent\Weixin\Weixin.exe",
    
    # 其他可能路径
    "$env:LOCALAPPDATA\Programs\Tencent\WeChat\WeChat.exe",
    "$env:APPDATA\Tencent\WeChat\WeChat.exe",
    "$env:LOCALAPPDATA\Programs\Tencent\Weixin\Weixin.exe",
    "$env:APPDATA\Tencent\Weixin\Weixin.exe"
)

foreach ($path in $possibleWechatPaths) {
    if (Test-Path $path) {
        $wechatPath = $path
        break
    }
}

# 2. 直接尝试启动微信，不操作其他窗口。
if ($wechatPath) {
    try {
        Start-Process -FilePath $wechatPath -ErrorAction Stop
        Start-Process -FilePath $wechatPath -ErrorAction Stop
    }
    catch {
    }
}
# 3. 查找飞书路径 - 在微信之后执行
$feishuPath = $null
$possibleFeishuPaths = @(
    "$env:LOCALAPPDATA\Feishu\Feishu.exe",
    "$env:APPDATA\Feishu\Feishu.exe",
    "${env:ProgramFiles(x86)}\Feishu\Feishu.exe"

)

foreach ($path in $possibleFeishuPaths) {
    if (Test-Path $path) {
        $feishuPath = $path
        break
    }
}

# 4. 查找并启动Teams（支持桌面版和Windows App版）
$teamsStarted = $false

# 方法1：尝试查找桌面版Teams
$desktopTeamsPaths = @(
    "$env:LOCALAPPDATA\Microsoft\Teams\current\Teams.exe",
    "$env:APPDATA\Microsoft\Teams\current\Teams.exe",
    "${env:ProgramFiles(x86)}\Microsoft\Teams\current\Teams.exe",
    "${env:ProgramFiles}\Microsoft\Teams\current\Teams.exe"
)

foreach ($path in $desktopTeamsPaths) {
    if (Test-Path $path) {
        try {
            Start-Process $path -ErrorAction Stop
        }
        catch {
            continue
        }
        $teamsStarted = $true
        break
    }
}

# 方法2：如果桌面版没找到，尝试启动Windows App版
if (-not $teamsStarted) {
    try {
        # 使用Teams的URI协议启动
        Start-Process "msteams:" -ErrorAction Stop
        $teamsStarted = $true
    }
    catch {
    }
}

# 方法3：如果URI协议失败，尝试通过AppxPackage启动
if (-not $teamsStarted) {
    try {
        # 获取Teams的AppxPackage
        $teamsPackage = Get-AppxPackage -Name MicrosoftTeams
        
        if ($teamsPackage) {
            # 构造启动命令
            $teamsAppId = $teamsPackage.PackageFamilyName + "!MSTeams"
            Start-Process "explorer.exe" -ArgumentList "shell:AppsFolder\$teamsAppId" -ErrorAction Stop
            $teamsStarted = $true
        }
    }
    catch {
    }
}


# 5. 启动飞书 - 最后执行
if ($feishuPath) {
    try {
        Start-Process $feishuPath -ErrorAction Stop
    }
    catch {
    }

}
