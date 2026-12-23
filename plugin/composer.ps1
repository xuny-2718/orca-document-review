# Current is read-only. Only an explicit draft request can write to the composer.
param([switch]$Current)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
$exe = Join-Path $env:LOCALAPPDATA 'Programs\orca\Orca.exe'
$windows = @(Get-Process -Name Orca | Where-Object { $_.MainWindowHandle -ne 0 -and $_.Path -eq $exe })
if ($windows.Count -ne 1) { return 'unavailable' }
$window = [System.Windows.Automation.AutomationElement]::FromHandle($windows[0].MainWindowHandle)
$filter = [System.Windows.Automation.PropertyCondition]::new(
    [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
    [System.Windows.Automation.ControlType]::Edit)
$fields = @($window.FindAll([System.Windows.Automation.TreeScope]::Descendants, $filter) | Where-Object {
    $info = $_.Current
    $info.IsEnabled -and !$info.IsOffscreen -and $info.Name -and
        $info.ClassName -match 'tiptap ProseMirror .*text-chat-foreground' -and
        $info.ClassName.Contains('data-native-chat-dock')
})
if ($fields.Count -ne 1) { return 'unavailable' }
$field = $fields[0]
if ($Current) {
    # One visible native chat and exactly one active chat tab. Editor tabs
    # have a generic close button without the session title.
    $buttons = [System.Windows.Automation.PropertyCondition]::new(
        [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
        [System.Windows.Automation.ControlType]::Button)
    $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
    $tabs = @($window.FindAll([System.Windows.Automation.TreeScope]::Descendants, $buttons) | Where-Object {
        $_.Current.ClassName -match '(?:^| )bg-pill-active-bg(?: |$)' -and !$_.Current.IsOffscreen
    })
    $titles = @(foreach ($tab in $tabs) {
        $child = $walker.GetFirstChild($tab)
        while ($child) {
            if ($child.Current.ControlType -eq [System.Windows.Automation.ControlType]::Button -and
                $child.Current.Name -match '^(?:Close tab|\u5173\u95ed\u9009\u9879\u5361) (.+)$') {
                $Matches[1]
            }
            $child = $walker.GetNextSibling($child)
        }
    })
    if ($titles.Count -ne 1 -or $field.Current.IsOffscreen) { return 'unavailable' }
    return [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($titles[0]))
}
$pattern = $field.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern)
if ($pattern.Current.IsReadOnly) { return 'unavailable' }
$message = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([Console]::ReadLine()))
if (!$message) { return 'unavailable' }
# Chromium exposes the CSS placeholder and a final line break in an empty Tiptap editor.
$old = $pattern.Current.Value
if ($old -and $old -cne ($field.Current.Name + [char]10) -and $old -cne ([string][char]10)) {
    return 'occupied'
}
if ($field.Current.IsOffscreen -or $pattern.Current.Value -cne $old) { return 'occupied' }
$pattern.SetValue($message)
Start-Sleep -Milliseconds 250
if ($pattern.Current.Value.TrimEnd([char]13,[char]10) -cne $message) { return 'check' }
return 'inserted'
