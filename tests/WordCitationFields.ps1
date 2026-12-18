param([switch]$InstalledRibbon)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
if ($InstalledRibbon) {
    Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
    $ribbon = [xml](Get-Content -Raw -Encoding UTF8 (Join-Path $root 'src\Ribbon.xml'))
    $buttons = $ribbon.customUI.ribbon.tabs.tab.group[2].button
    function Find-RibbonControl($name) {
        $condition = [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::NameProperty,$name)
        $control = $window.FindFirst([Windows.Automation.TreeScope]::Descendants,$condition)
        if (!$control) { throw "Missing ribbon control $name" }
        return $control
    }
} else {
    $dll = Join-Path $root 'dist\EZOffice\EZOffice.dll'
    $type = [Reflection.Assembly]::LoadFrom($dll).GetType('EZOffice.OfficeHost', $true)
    $hostAdapter = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($type)
}
$word = New-Object -ComObject Word.Application
$path = Join-Path ([IO.Path]::GetTempPath()) ("EZOffice-{0}.doc" -f [guid]::NewGuid())
$doc = $null
try {
    if ($word.Documents.Count) { throw 'Expected a separate empty Word instance' }
    $doc = $word.Documents.Add()
    $doc.Content.Text = "Author`r[11] plain [4] "
    $list = $doc.ListTemplates.Add($false)
    $level = $list.ListLevels.Item(1)
    $level.NumberStyle = 0
    $level.NumberFormat = '[%1]'
    $level.StartAt = 11
    $doc.Paragraphs.Item(1).Range.ListFormat.ApplyListTemplate($list,$false,2)
    $null = $doc.Bookmarks.Add('Entry', $doc.Range(0,6))
    $null = $doc.Bookmarks.Add('Source', $doc.Range(7,11))
    foreach ($code in @('REF Entry \r \h', 'REF Source \h', 'REF Source \h \* CHARFORMAT', 'REF Source \h \* MERGEFORMAT')) {
        $end = $doc.Content.End - 1
        $field = $doc.Fields.Add($doc.Range($end,$end), -1, $code, $false)
        if ($field.Result.Text -ne '[11]') { throw "Invalid test reference $code, got $($field.Result.Text)" }
        $doc.Range($doc.Content.End-1,$doc.Content.End-1).InsertAfter(' tail [5] ')
    }
    $doc.GetType().InvokeMember('SaveAs2', [Reflection.BindingFlags]::InvokeMethod, $null, $doc, [object[]]@([string]$path,0,$false,'',$false))
    if ($doc.SaveFormat -ne 0) { throw 'Expected Word 97-2003 compatibility mode' }
    'Created compatibility-mode document'
    if ($InstalledRibbon) {
        $word.Visible = $true
        if (!$word.COMAddIns.Item('EZOffice.AddIn').Connect) { throw 'Add-in disconnected' }
        $window = [Windows.Automation.AutomationElement]::FromHandle([IntPtr][int]$word.ActiveWindow.Hwnd)
        (Find-RibbonControl 'EZOffice').GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Select()
    } else {
        $type.GetField('application','Instance,NonPublic').SetValue($hostAdapter,$word)
    }
    $doc.Range(12,$doc.Content.End-1).Select()
    $start = $word.Selection.Start
    $selected = $word.Selection.Text
    foreach ($super in @($true,$false)) {
        $scriptFont = if ($super) { 'Superscript' } else { 'Subscript' }
        if ($InstalledRibbon) {
            $button = if ($super) { $buttons[0] } else { $buttons[1] }
            (Find-RibbonControl $button.label).GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
            Start-Sleep -Milliseconds 400
            "Clicked $($button.label)"
        } else {
            $type.GetMethod('FormatSelectedCitations').Invoke($hostAdapter, [object[]]@($super))
        }
        if ($word.Selection.Start -ne $start -or $word.Selection.Text -ne $selected) { throw 'Selection moved' }
        foreach ($f in $doc.Fields) {
            if ($f.Type -ne 3 -or !$f.Code.Text.Contains('\h')) { throw 'REF link lost' }
            if ($f.Result.Font.$scriptFont -ne -1) { throw "Field result missed ($scriptFont): $($f.Code.Text)" }
            $null = $f.Update()
            if ($f.Result.Text -ne '[11]' -or $f.Result.Font.$scriptFont -ne -1) { throw "Field update lost $scriptFont : $($f.Code.Text)" }
        }
        if ($doc.Range(7,11).Font.$scriptFont -ne 0 -or $doc.Range(12,17).Font.$scriptFont -ne 0) { throw 'Unrelated text changed' }
        foreach ($index in @(18,($doc.Content.End-5))) {
            $plain = $doc.Range($index,$index+3)
            if ($plain.Font.$scriptFont -ne -1) { throw "Plain citation missed $($plain.Text) at $index, $scriptFont" }
        }
        if ($doc.Fields.Count -ne 4 -or !$doc.Bookmarks.Exists('Source')) { throw 'Cross-reference structure changed' }
    }
    'PASS: .doc cross-references, field refresh, mixed plain text, selection and both formatting directions'
}
finally {
    if ($doc) { $doc.Close([ref]0); $word.Quit([ref]0) }
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path }
}
