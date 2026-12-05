# Window parts added in 1.1.0, dot-sourced by Start-SmtpMigrationGui.ps1 (they share its
# $window, $ui and $state): the built-in help guide, the "How to fix" dialog, the Microsoft 365
# comparison, the report builder, Entra Connect detection and tick-box confirmations.
# Windows PowerShell 3.0 compatible. Nothing in this file writes to a directory.
#
# Event handlers read their sender from param($src, $e), never from the automatic 'this'
# variable: with it, every handler made by the same line of code acted on the first control
# (the 1.1.0 'Copied' bug).
#
# PowerShell variable names are not case-sensitive: never name a local like a parameter
# ($Label / $label), or the parameter is overwritten.

# -----------------------------------------------------------------------------
# Small element builders
# -----------------------------------------------------------------------------

function New-GuiText {
    param([string]$Value, [string]$Brush = 'B.Text', [double]$Size = 13, [string]$Weight = 'Normal', [string]$Space = '0')
    $tb = New-Object System.Windows.Controls.TextBlock
    $tb.Text = $Value
    $tb.TextWrapping = 'Wrap'
    $tb.FontSize = $Size
    $tb.FontWeight = $Weight
    $tb.Margin = $Space
    $tb.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $Brush)
    return $tb
}

function New-GuiPanel {
    # A rounded box. $Fill and $Edge are brush keys.
    param([string]$Fill = 'B.Surface', [string]$Edge = 'B.Line', [string]$Pad = '12', [string]$Space = '0,0,0,10', [double]$Radius = 8)
    $bd = New-Object System.Windows.Controls.Border
    $bd.CornerRadius = New-Object System.Windows.CornerRadius $Radius
    $bd.BorderThickness = New-Object System.Windows.Thickness 1
    $bd.Padding = $Pad
    $bd.Margin = $Space
    $bd.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, $Fill)
    $bd.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, $Edge)
    return $bd
}

function New-GuiSelectableText {
    # Read-only text that can be selected and copied.
    param([string]$Value)
    $box = New-Object System.Windows.Controls.TextBox
    $box.Text = $Value
    $box.IsReadOnly = $true
    $box.TextWrapping = 'Wrap'
    $box.AcceptsReturn = $true
    $box.VerticalScrollBarVisibility = 'Auto'
    $box.MaxHeight = 120
    return $box
}

function Save-DetachedImage {
    # Renders an element that is not on screen (a dialog's content) to a PNG.
    param([string]$Path, $Element, [double]$Width = 900, [double]$Height = 640)
    # An element outside a window has no theme resources of its own: give it the window's.
    foreach ($k in $window.Resources.Keys) { $Element.Resources[$k] = $window.Resources[$k] }
    $size = New-Object System.Windows.Size($Width, $Height)
    $Element.Measure($size)
    $Element.Arrange((New-Object System.Windows.Rect(0, 0, $Width, $Height)))
    Save-WindowImage -Path $Path -Visual $Element
}

# -----------------------------------------------------------------------------
# Messages and confirmations in the app's own style (instead of Windows message boxes)
# -----------------------------------------------------------------------------

function Show-AppDialog {
    # One window for every message and question. Returns $true when the main button was used.
    #   -Kind        Information, Warning, Error or Question (the coloured mark beside the title)
    #   -CancelText  adds a second button; without it there is only the main button
    #   -Danger      the main button is red (something that cannot be undone)
    #   -Rows        changes to list: objects with Name, Before and After
    #   -Path        a file to show with Copy and Open folder (for example the backup)
    #   -Badge       a small label beside the title (for example DEMO)
    #   -Owner       the window it belongs to (default: the main window)
    #   -NoShow      returns the window without opening it (window test)
    param(
        [string]$Title = 'SMTP Migration Utility', [string]$Text,
        [ValidateSet('Information', 'Warning', 'Error', 'Question')][string]$Kind = 'Information',
        [string]$OkText = 'OK', [string]$CancelText, [switch]$Danger,
        [object[]]$Rows, [string]$RowsTitle, [string]$Path, [string]$PathLabel = 'Backup saved to', [string]$Badge,
        $Owner, [switch]$NoShow
    )
    $list = @($Rows | Where-Object { $null -ne $_ })
    $d = New-DialogWindow -Title $Title -Width $(if ($list.Count) { 760 } else { 520 }) -Height 300
    if ($Owner) { $d.Owner = $Owner }
    $d.SizeToContent = 'Height'
    $d.MaxHeight = [Math]::Max(360, [System.Windows.SystemParameters]::WorkArea.Height - 40)
    $d.ResizeMode = 'NoResize'
    $layout = New-Object System.Windows.Controls.DockPanel
    $layout.Margin = '24,22,24,20'

    # Buttons along the bottom.
    $buttons = New-Object System.Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'; $buttons.HorizontalAlignment = 'Right'; $buttons.Margin = '0,20,0,0'
    [System.Windows.Controls.DockPanel]::SetDock($buttons, 'Bottom')
    $cancel = $null
    if ($CancelText) {
        $cancel = New-DialogButton $CancelText
        $cancel.IsCancel = $true; $cancel.MinWidth = 88
        [void]$buttons.Children.Add($cancel)
    }
    $ok = New-DialogButton $OkText -Primary
    $ok.MinWidth = 88; $ok.Tag = 'Main'
    if (-not $CancelText) { $ok.IsCancel = $true }
    if ($Danger) {
        $ok.SetResourceReference([System.Windows.Controls.Control]::BackgroundProperty, 'B.Red')
        $ok.SetResourceReference([System.Windows.Controls.Control]::BorderBrushProperty, 'B.Red')
    }
    else { $ok.IsDefault = $true }
    [void]$buttons.Children.Add($ok)
    [void]$layout.Children.Add($buttons)

    # Title row: a coloured mark, the title and an optional badge.
    $head = New-Object System.Windows.Controls.DockPanel
    $head.Margin = '0,0,0,12'
    [System.Windows.Controls.DockPanel]::SetDock($head, 'Top')
    $tone = @{ Information = 'B.Accent'; Question = 'B.Accent'; Warning = 'B.Amber'; Error = 'B.Red' }[$Kind]
    $soft = @{ Information = 'B.AccentSoft'; Question = 'B.AccentSoft'; Warning = 'B.AmberSoft'; Error = 'B.RedSoft' }[$Kind]
    $mark = New-Object System.Windows.Controls.Border
    $mark.Width = 36; $mark.Height = 36; $mark.CornerRadius = New-Object System.Windows.CornerRadius 18
    $mark.Margin = '0,0,14,0'; $mark.VerticalAlignment = 'Top'
    $mark.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, $soft)
    $glyph = New-GuiText -Value (@{ Information = 'i'; Question = '?'; Warning = '!'; Error = '!' }[$Kind]) -Brush $tone -Size 19 -Weight 'Bold'
    $glyph.HorizontalAlignment = 'Center'; $glyph.VerticalAlignment = 'Center'
    $mark.Child = $glyph
    [System.Windows.Controls.DockPanel]::SetDock($mark, 'Left')
    [void]$head.Children.Add($mark)
    if ($Badge) {
        $chip = New-GuiPanel -Fill 'B.AmberSoft' -Edge 'B.AmberSoft' -Pad '8,2' -Space '10,4,0,0' -Radius 10
        $chip.VerticalAlignment = 'Top'
        $chip.Child = New-GuiText -Value $Badge -Brush 'B.Amber' -Size 11 -Weight 'SemiBold'
        [System.Windows.Controls.DockPanel]::SetDock($chip, 'Right')
        [void]$head.Children.Add($chip)
    }
    $titleText = New-GuiText -Value $Title -Size 19 -Weight 'SemiBold'
    $titleText.VerticalAlignment = 'Center'
    [void]$head.Children.Add($titleText)
    [void]$layout.Children.Add($head)

    # The file path with Copy and Open folder.
    if ($Path) {
        $box = New-GuiPanel -Fill 'B.Surface2' -Edge 'B.Line' -Pad '12,8' -Space '0,14,0,0'
        [System.Windows.Controls.DockPanel]::SetDock($box, 'Bottom')
        $row = New-Object System.Windows.Controls.DockPanel
        $openFolder = New-Object System.Windows.Controls.Button
        $openFolder.Content = 'Open folder'; $openFolder.Style = $window.Resources['Quiet']; $openFolder.Padding = '8,2'; $openFolder.Margin = '4,0,0,0'; $openFolder.Tag = $Path
        $copy = New-Object System.Windows.Controls.Button
        $copy.Content = 'Copy'; $copy.Style = $window.Resources['Quiet']; $copy.Padding = '8,2'; $copy.Margin = '8,0,0,0'; $copy.Tag = $Path
        [System.Windows.Controls.DockPanel]::SetDock($openFolder, 'Right'); [System.Windows.Controls.DockPanel]::SetDock($copy, 'Right')
        [void]$row.Children.Add($openFolder); [void]$row.Children.Add($copy)
        $pathPanel = New-Object System.Windows.Controls.StackPanel
        [void]$pathPanel.Children.Add((New-GuiText -Value $PathLabel -Brush 'B.Muted' -Size 11 -Weight 'SemiBold'))
        $pathText = New-GuiText -Value $Path -Size 12
        $pathText.TextWrapping = 'Wrap'; $pathText.ToolTip = $Path
        [void]$pathPanel.Children.Add($pathText)
        [void]$row.Children.Add($pathPanel)
        $box.Child = $row
        [void]$layout.Children.Add($box)
        $copy.Add_Click({ param($src, $e) Copy-TextToClipboard ([string]$src.Tag) 'the path'; $src.Content = $(if ($script:LastCopyOk) { 'Copied' } else { "Couldn't copy" }) })
        $openFolder.Add_Click({ param($src, $e)
                try { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"{0}"' -f [string]$src.Tag) } catch { }
            })
    }

    # The message, then the list of changes (which takes the height that is left).
    if ($Text) {
        $body = New-GuiText -Value $Text -Size 14
        $body.LineHeight = 21
        if ($list.Count) { $body.Margin = '0,0,0,12' }
        [System.Windows.Controls.DockPanel]::SetDock($body, 'Top')
        if (-not $list.Count) {
            $scrollText = New-Object System.Windows.Controls.ScrollViewer
            $scrollText.VerticalScrollBarVisibility = 'Auto'; $scrollText.HorizontalScrollBarVisibility = 'Disabled'
            $scrollText.Content = $body
            [void]$layout.Children.Add($scrollText)
        }
        else { [void]$layout.Children.Add($body) }
    }
    if ($list.Count) {
        $frame = New-GuiPanel -Fill 'B.Surface' -Edge 'B.Line' -Pad '0' -Space '0'
        $inner = New-Object System.Windows.Controls.DockPanel
        $cap = 200
        if ($list.Count -gt $cap) {
            $more = New-GuiText -Value "...and $($list.Count - $cap) more. All of them are marked 'Will change' in the list." -Brush 'B.Muted' -Space '14,8'
            [System.Windows.Controls.DockPanel]::SetDock($more, 'Bottom')
            [void]$inner.Children.Add($more)
        }
        $scroll = New-Object System.Windows.Controls.ScrollViewer
        $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'; $scroll.MaxHeight = 320
        $grid = New-Object System.Windows.Controls.Grid
        $grid.Margin = '14,6,14,8'
        foreach ($w in @('1.1*', '1.6*', 'Auto', '1.6*')) {
            $c = New-Object System.Windows.Controls.ColumnDefinition
            $c.Width = (New-Object System.Windows.GridLengthConverter).ConvertFromInvariantString($w)
            [void]$grid.ColumnDefinitions.Add($c)
        }
        $r = 0
        $add = {
            param($Value, [int]$Col, [string]$Brush, [string]$Weight, [double]$Size)
            $t = New-GuiText -Value ([string]$Value) -Brush $Brush -Size $Size -Weight $Weight -Space '0,5,12,5'
            $t.TextWrapping = 'NoWrap'; $t.TextTrimming = 'CharacterEllipsis'; $t.ToolTip = [string]$Value
            [System.Windows.Controls.Grid]::SetRow($t, $r); [System.Windows.Controls.Grid]::SetColumn($t, $Col)
            [void]$grid.Children.Add($t)
        }
        [void]$grid.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition))
        & $add 'Name' 0 'B.Muted' 'SemiBold' 11
        & $add 'Now' 1 'B.Muted' 'SemiBold' 11
        & $add 'After' 3 'B.Muted' 'SemiBold' 11
        foreach ($item in @($list | Select-Object -First $cap)) {
            $r++
            [void]$grid.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition))
            $line = New-Object System.Windows.Controls.Border
            $line.BorderThickness = '0,1,0,0'
            $line.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'B.Line')
            [System.Windows.Controls.Grid]::SetRow($line, $r); [System.Windows.Controls.Grid]::SetColumnSpan($line, 4)
            [void]$grid.Children.Add($line)
            & $add $item.Name 0 'B.Text' 'SemiBold' 13
            & $add $item.Before 1 'B.Muted' 'Normal' 13
            & $add ([string][char]0x2192) 2 'B.Green' 'Bold' 14
            & $add $item.After 3 'B.Text' 'Normal' 13
        }
        $scroll.Content = $grid
        [void]$inner.Children.Add($scroll)
        $frame.Child = $inner
        [void]$layout.Children.Add($frame)
    }
    $d.Content = $layout
    $ok.Add_Click({ $d.Tag = 'Yes'; $d.Close() })
    if ($cancel) { $cancel.Add_Click({ $d.Close() }) }
    if ($NoShow) { return $d }
    [void]$d.ShowDialog()
    return ([string]$d.Tag -eq 'Yes')
}

# -----------------------------------------------------------------------------
# Built-in help guide
# -----------------------------------------------------------------------------

function New-HelpJourney {
    # The six stages as numbered circles joined by lines; $Current is highlighted.
    param([int]$Current = -1)
    $strip = New-Object System.Windows.Controls.WrapPanel
    $strip.Margin = '0,0,0,14'
    $stages = @(Get-HelpGuideStages)
    for ($n = 0; $n -lt $stages.Count; $n++) {
        $item = New-Object System.Windows.Controls.StackPanel
        $item.Orientation = 'Horizontal'
        $item.Margin = '0,0,0,6'
        if ($n -gt 0) {
            $line = New-Object System.Windows.Shapes.Rectangle
            $line.Width = 18; $line.Height = 2; $line.VerticalAlignment = 'Center'; $line.Margin = '6,0,6,0'
            $line.SetResourceReference([System.Windows.Shapes.Shape]::FillProperty, $(if ($n -le $Current) { 'B.Accent' } else { 'B.Line' }))
            [void]$item.Children.Add($line)
        }
        $dot = New-Object System.Windows.Controls.Border
        $dot.Width = 26; $dot.Height = 26
        $dot.CornerRadius = New-Object System.Windows.CornerRadius 13
        $dot.VerticalAlignment = 'Center'
        $fill = $(if ($n -eq $Current) { 'B.Accent' } elseif ($n -lt $Current) { 'B.AccentSoft' } else { 'B.Surface2' })
        $ink = $(if ($n -eq $Current) { 'B.OnAccent' } elseif ($n -lt $Current) { 'B.AccentText' } else { 'B.Muted' })
        $dot.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, $fill)
        $num = New-GuiText -Value ([string]($n + 1)) -Brush $ink -Size 12 -Weight 'SemiBold'
        $num.HorizontalAlignment = 'Center'; $num.VerticalAlignment = 'Center'
        $dot.Child = $num
        [void]$item.Children.Add($dot)
        $name = New-GuiText -Value $stages[$n] -Brush $(if ($n -eq $Current) { 'B.Text' } else { 'B.Muted' }) -Weight $(if ($n -eq $Current) { 'SemiBold' } else { 'Normal' }) -Space '7,0,0,0'
        $name.VerticalAlignment = 'Center'
        [void]$item.Children.Add($name)
        [void]$strip.Children.Add($item)
    }
    return $strip
}

function New-HelpTopicView {
    # One topic drawn as: journey strip, title, intro, numbered steps with the control to use, tips.
    param([hashtable]$Topic)
    $root = New-Object System.Windows.Controls.StackPanel
    $root.Margin = '4,0,8,8'
    [void]$root.Children.Add((New-HelpJourney -Current ([int]$Topic.Stage)))
    [void]$root.Children.Add((New-GuiText -Value ([string]$Topic.Title) -Size 20 -Weight 'SemiBold' -Space '0,0,0,6'))
    [void]$root.Children.Add((New-GuiText -Value ([string]$Topic.Intro) -Brush 'B.Muted' -Space '0,0,0,14'))

    $n = 0
    foreach ($step in @($Topic.Steps)) {
        $n++
        $card = New-GuiPanel -Pad '12,10' -Space '0,0,0,8'
        $grid = New-Object System.Windows.Controls.Grid
        $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = [System.Windows.GridLength]::Auto
        $c1 = New-Object System.Windows.Controls.ColumnDefinition
        $grid.ColumnDefinitions.Add($c0); $grid.ColumnDefinitions.Add($c1)

        $badge = New-Object System.Windows.Controls.Border
        $badge.Width = 24; $badge.Height = 24
        $badge.CornerRadius = New-Object System.Windows.CornerRadius 12
        $badge.VerticalAlignment = 'Top'
        $badge.Margin = '0,2,12,0'
        $badge.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'B.AccentSoft')
        $bn = New-GuiText -Value ([string]$n) -Brush 'B.AccentText' -Size 12 -Weight 'SemiBold'
        $bn.HorizontalAlignment = 'Center'; $bn.VerticalAlignment = 'Center'
        $badge.Child = $bn
        [void]$grid.Children.Add($badge)

        $body = New-Object System.Windows.Controls.StackPanel
        [System.Windows.Controls.Grid]::SetColumn($body, 1)
        # The control to use, drawn like a button so it is easy to find in the window.
        $chip = New-GuiPanel -Fill 'B.Surface2' -Pad '10,3' -Space '0,0,0,6' -Radius 7
        $chip.HorizontalAlignment = 'Left'
        $chip.Child = (New-GuiText -Value ([string]$step.Click) -Weight 'SemiBold')
        [void]$body.Children.Add($chip)
        [void]$body.Children.Add((New-GuiText -Value ([string]$step.Text)))
        [void]$grid.Children.Add($body)
        $card.Child = $grid
        [void]$root.Children.Add($card)
    }

    foreach ($tip in @($Topic.Tips)) {
        $box = New-GuiPanel -Fill 'B.AmberSoft' -Edge 'B.AmberSoft' -Pad '12,8' -Space '0,2,0,8'
        $line = New-Object System.Windows.Controls.TextBlock
        $line.TextWrapping = 'Wrap'
        $line.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'B.Text')
        $lead = New-Object System.Windows.Documents.Run 'Tip  '
        $lead.FontWeight = 'SemiBold'
        $line.Inlines.Add($lead)
        $line.Inlines.Add((New-Object System.Windows.Documents.Run ([string]$tip)))
        $box.Child = $line
        [void]$root.Children.Add($box)
    }
    return $root
}

function Get-HelpTopic {
    param([string]$Key)
    $topics = @(Get-HelpGuideTopics)
    foreach ($t in $topics) { if ($t.Key -eq $Key) { return $t } }
    return $topics[0]
}

function Show-HelpGuide {
    # Topic list on the left, the chosen topic on the right. -NoShow returns the window
    # without opening it (for the window test). The handlers use this function's variables,
    # so the window must be shown from here.
    param([string]$Key = 'welcome', [switch]$NoShow)
    $d = New-DialogWindow -Title 'SMTP Migration Utility guide' -Width 940 -Height 700
    $d.MinWidth = 640; $d.MinHeight = 420
    $grid = New-Object System.Windows.Controls.Grid
    $grid.Margin = '16'
    $g0 = New-Object System.Windows.Controls.ColumnDefinition; $g0.Width = New-Object System.Windows.GridLength 210
    $g1 = New-Object System.Windows.Controls.ColumnDefinition
    $grid.ColumnDefinitions.Add($g0); $grid.ColumnDefinitions.Add($g1)

    $menu = New-Object System.Windows.Controls.StackPanel
    $menu.Margin = '0,0,12,0'
    [void]$menu.Children.Add((New-GuiText -Value 'Guide' -Size 15 -Weight 'SemiBold' -Space '12,2,0,8'))
    $viewer = New-Object System.Windows.Controls.ScrollViewer
    $viewer.VerticalScrollBarVisibility = 'Auto'
    $viewer.HorizontalScrollBarVisibility = 'Disabled'
    [System.Windows.Controls.Grid]::SetColumn($viewer, 1)

    foreach ($t in @(Get-HelpGuideTopics)) {
        $b = New-Object System.Windows.Controls.Button
        $b.Content = [string]$t.Title
        $b.Style = $window.FindResource('Quiet')
        $b.HorizontalContentAlignment = 'Left'
        $b.Margin = '0,0,0,2'
        $b.Tag = [string]$t.Key
        $b.Add_Click({
                param($src, $e)
                $viewer.Content = New-HelpTopicView -Topic (Get-HelpTopic -Key ([string]$src.Tag))
                $viewer.ScrollToTop()
            })
        [void]$menu.Children.Add($b)
    }
    $close = New-DialogButton 'Close' -Primary
    $close.Add_Click({ $d.Close() })
    $guideFooter = New-Object System.Windows.Controls.StackPanel
    $guideFooter.Orientation = 'Horizontal'
    [void]$guideFooter.Children.Add($close)

    $viewer.Content = New-HelpTopicView -Topic (Get-HelpTopic -Key $Key)
    [void]$grid.Children.Add($menu)
    [void]$grid.Children.Add($viewer)
    $grid.Margin = '0'
    Set-DialogFrame -Dialog $d -Body $grid -Footer $guideFooter -FooterLeft (New-GuiText -Value 'Every "?" button in the app opens the page about that part.' -Brush 'B.Muted')
    if ($NoShow) { return $d }
    [void]$d.ShowDialog()
}

# -----------------------------------------------------------------------------
# "How to fix" for a row of the check
# -----------------------------------------------------------------------------

function Use-FixCandidate {
    # Puts the chosen account's logon name (or address) in place of the name that did not resolve.
    param($Row, $Candidate)
    $new = [string]$Candidate.SamAccountName
    if (-not $new) { $new = [string]$Candidate.Mail }
    if (-not $new) { Set-Status 'That entry has no logon name or address to use.' 0; return $false }
    $old = [string]$Row.InputIdentifier
    if ($ui.UseListRadio.IsChecked) {
        $lines = @($ui.IdentityListBox.Text -split "`r?`n")
        $hit = $false
        $out = foreach ($l in $lines) { if (-not $hit -and $l.Trim() -ieq $old) { $hit = $true; $new } else { $l } }
        if ($hit) {
            $ui.IdentityListBox.Text = (@($out) -join "`r`n")
            Write-Log "Replaced '$old' with '$new' in the list. Run the check again."
            Set-Status "Replaced '$old' with '$new'. Run the check again." 100
            return $true
        }
    }
    Copy-TextToClipboard $new "the logon name '$new'"
    Write-Log "Copied '$new'. Put it in place of '$old' in your list, then run the check again."
    return $true
}

$script:FixFieldLabels = @{ Why = 'Why'; SamAccountName = 'Logon name'; Mail = 'Email'; UserPrincipalName = 'Sign-in name'; DistinguishedName = 'Where it is'; ObjectClass = 'Type'; Type = 'Type'; Directory = 'Directory'; DisplayName = 'Display name' }
# Values a found object carries for the fix buttons only; they are not shown or copied.
$script:FixHiddenFields = @('ObjectGUID', 'Address')

function Get-FixCandidateText {
    # One found object as plain text (for Copy and Copy all).
    param($Candidate)
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($p in $Candidate.PSObject.Properties) {
        $v = [string]$p.Value
        if (-not $v -or $script:FixHiddenFields -contains $p.Name) { continue }
        $label = $(if ($script:FixFieldLabels.ContainsKey($p.Name)) { $script:FixFieldLabels[$p.Name] } else { $p.Name })
        $lines.Add("${label}: $v")
    }
    return ($lines -join "`r`n")
}

function New-FixCandidateCard {
    # One found object as a card: its name, then each value with a plain-word label. Every value
    # can be selected and has its own Copy; the card has a Copy for all of it. Handlers read
    # only the sender's Tag, so each button copies its own value.
    # -OwnerFix adds "Remove this address from it" (and, for a contact, "Delete this contact");
    # their Tag holds the object and the action, and Show-FixDialog wires them up.
    param($Candidate, [switch]$AllowUse, [switch]$OwnerFix)
    $card = New-GuiCard
    $card.Card.Margin = '0,8,0,0'; $card.Card.Padding = '14,10'
    $head = New-Object System.Windows.Controls.DockPanel
    $copyCard = New-Object System.Windows.Controls.Button
    $copyCard.Content = 'Copy'; $copyCard.Style = $window.FindResource('Quiet'); $copyCard.Padding = '9,1'; $copyCard.MinHeight = 24; $copyCard.Margin = '8,0,0,0'
    $copyCard.ToolTip = 'Copy everything on this card'
    $copyCard.Tag = Get-FixCandidateText $Candidate
    $copyCard.Add_Click({ param($src, $e); Copy-TextToClipboard ([string]$src.Tag) 'the details' })
    [System.Windows.Controls.DockPanel]::SetDock($copyCard, 'Right')
    [void]$head.Children.Add($copyCard)
    $useButton = $null
    if ($AllowUse) {
        $useButton = New-Object System.Windows.Controls.Button
        $useButton.Content = 'Use this account'; $useButton.Style = $window.FindResource('Primary'); $useButton.Padding = '12,2'; $useButton.MinHeight = 26; $useButton.Margin = '8,0,0,0'
        $useButton.ToolTip = 'Puts this account in place of the name that was not found'
        $useButton.Tag = $Candidate
        [System.Windows.Controls.DockPanel]::SetDock($useButton, 'Right')
        [void]$head.Children.Add($useButton)
    }
    $title = [string](Get-RowValue $Candidate 'Name')
    if (-not $title) { $title = [string](Get-RowValue $Candidate 'SamAccountName') }
    if (-not $title) { $title = [string](Get-RowValue $Candidate 'Mail') }
    $name = New-GuiText -Value $title -Weight 'SemiBold' -Size 14
    $name.VerticalAlignment = 'Center'
    [void]$head.Children.Add($name)
    [void]$card.Panel.Children.Add($head)

    $grid = New-Object System.Windows.Controls.Grid
    $grid.Margin = '0,6,0,0'
    foreach ($w in @('Auto', '*', 'Auto')) { $c = New-Object System.Windows.Controls.ColumnDefinition; $c.Width = $w; [void]$grid.ColumnDefinitions.Add($c) }
    $copies = New-Object System.Collections.Generic.List[object]
    foreach ($p in $Candidate.PSObject.Properties) {
        $v = [string]$p.Value
        if (-not $v -or $p.Name -eq 'Name' -or $script:FixHiddenFields -contains $p.Name) { continue }
        $r = $grid.RowDefinitions.Count
        $def = New-Object System.Windows.Controls.RowDefinition; $def.Height = 'Auto'; [void]$grid.RowDefinitions.Add($def)
        $labelText = $(if ($script:FixFieldLabels.ContainsKey($p.Name)) { $script:FixFieldLabels[$p.Name] } else { $p.Name })
        $label = New-GuiText -Value $labelText -Brush 'B.Muted' -Space '0,3,14,3'
        $label.VerticalAlignment = 'Top'; $label.ToolTip = $p.Name
        [System.Windows.Controls.Grid]::SetRow($label, $r)
        $value = New-Object System.Windows.Controls.TextBox
        $value.Text = $v; $value.IsReadOnly = $true; $value.TextWrapping = 'Wrap'
        $value.BorderThickness = '0'; $value.Background = [System.Windows.Media.Brushes]::Transparent; $value.Padding = '0'; $value.MinHeight = 0; $value.Margin = '0,3,0,3'
        $value.VerticalAlignment = 'Top'; $value.ToolTip = 'You can select this text, or use Copy'
        [System.Windows.Controls.Grid]::SetRow($value, $r); [System.Windows.Controls.Grid]::SetColumn($value, 1)
        $copy = New-Object System.Windows.Controls.Button
        $copy.Content = 'Copy'; $copy.Style = $window.FindResource('Quiet'); $copy.Padding = '8,0'; $copy.MinHeight = 22; $copy.Margin = '8,0,0,0'; $copy.FontSize = 12
        $copy.VerticalAlignment = 'Top'
        $copy.ToolTip = "Copy the $($labelText.ToLower())"
        $copy.Tag = @{ Text = $v; What = "the $($labelText.ToLower())" }
        $copy.Add_Click({ param($src, $e); Copy-TextToClipboard ([string]$src.Tag.Text) ([string]$src.Tag.What) })
        [System.Windows.Controls.Grid]::SetRow($copy, $r); [System.Windows.Controls.Grid]::SetColumn($copy, 2)
        foreach ($x in @($label, $value, $copy)) { [void]$grid.Children.Add($x) }
        $copies.Add($copy)
    }
    [void]$card.Panel.Children.Add($grid)
    $fixes = New-Object System.Collections.Generic.List[object]
    $address = [string](Get-RowValue $Candidate 'Address')
    if ($OwnerFix -and $address -and [string](Get-RowValue $Candidate 'ObjectGUID')) {
        $bar = New-Object System.Windows.Controls.WrapPanel
        $bar.Margin = '0,10,0,0'
        $acts = @(@{ Action = 'RemoveAddress'; Text = 'Remove this address from it'; Tip = "Takes $address off this object. You see what changes and type APPLY first; a backup is saved and it can be undone." })
        if ([string](Get-RowValue $Candidate 'Type') -ieq 'contact') {
            $acts += @{ Action = 'DeleteContact'; Text = 'Delete this contact'; Tip = 'For an old or duplicate contact. You type DELETE first; its name, addresses and groups are saved, and Undo can make it again.' }
        }
        foreach ($a in $acts) {
            $b = New-Object System.Windows.Controls.Button
            $b.Content = $a.Text; $b.ToolTip = $a.Tip; $b.Padding = '12,2'; $b.MinHeight = 26; $b.Margin = '0,0,8,0'
            $b.Tag = @{ Candidate = $Candidate; Action = $a.Action }
            [void]$bar.Children.Add($b)
            $fixes.Add($b)
        }
        [void]$card.Panel.Children.Add($bar)
    }
    $card.Card.Tag = @{ CopyCard = $copyCard; Use = $useButton; Copies = $copies; Grid = $grid; Fixes = $fixes.ToArray() }
    return $card.Card
}

function Show-FixDialog {
    # -NoShow returns the window without opening it (for the window test).
    param($Row, [switch]$NoShow)
    if ($null -eq $Row) { $Row = $ui.PlanGrid.SelectedItem }
    if ($null -eq $Row) { Set-Status 'Select a row in the list first.' 0; return }
    $g = Get-SmtpMigrationFixGuidance -Row $Row
    $after = @{ Recheck = $false }
    $d = New-DialogWindow -Title 'How to fix' -Width 760 -Height 660
    $scroll = New-Object System.Windows.Controls.ScrollViewer
    $scroll.VerticalScrollBarVisibility = 'Auto'
    $scroll.HorizontalScrollBarVisibility = 'Disabled'
    $root = New-Object System.Windows.Controls.StackPanel
    $root.Margin = '20'
    $scroll.Content = $root

    $who = [string](Get-RowValue $Row 'Name')
    if (-not $who) { $who = [string](Get-RowValue $Row 'InputIdentifier') }
    $state1 = [string](Get-RowValue $Row 'Status')
    if (-not $state1) { $state1 = [string](Get-RowValue $Row 'Result') }
    [void]$root.Children.Add((New-GuiText -Value "$who  ($state1)" -Brush 'B.Muted' -Space '0,0,0,2'))
    [void]$root.Children.Add((New-GuiText -Value $g.Title -Size 19 -Weight 'SemiBold' -Space '0,0,0,10'))

    if ($g.Reason) {
        $head = New-Object System.Windows.Controls.DockPanel
        $copy = New-Object System.Windows.Controls.Button
        $copy.Content = 'Copy'
        $copy.Style = $window.FindResource('Quiet')
        $copy.Tag = [string]$g.Reason
        $copy.Add_Click({ param($src, $e); Copy-TextToClipboard ([string]$src.Tag) 'the reason' })
        [System.Windows.Controls.DockPanel]::SetDock($copy, 'Right')
        [void]$head.Children.Add($copy)
        [void]$head.Children.Add((New-GuiText -Value 'Full reason' -Weight 'SemiBold' -Space '0,6,0,4'))
        [void]$root.Children.Add($head)
        [void]$root.Children.Add((New-GuiSelectableText -Value $g.Reason))
    }

    [void]$root.Children.Add((New-GuiText -Value 'What this means' -Weight 'SemiBold' -Space '0,14,0,4'))
    [void]$root.Children.Add((New-GuiText -Value $g.Meaning))
    if ($g.Checked) {
        [void]$root.Children.Add((New-GuiText -Value 'What was checked' -Weight 'SemiBold' -Space '0,14,0,4'))
        [void]$root.Children.Add((New-GuiText -Value $g.Checked))
    }
    [void]$root.Children.Add((New-GuiText -Value 'How to fix it' -Weight 'SemiBold' -Space '0,14,0,6'))
    $n = 0
    foreach ($s in @($g.Steps)) {
        $n++
        [void]$root.Children.Add((New-GuiText -Value "$n.  $s" -Space '0,0,0,5'))
    }
    # Use a different address: for a row whose new address is taken or cannot be used.
    $addressCard = $null
    $context = Get-FixAddressContext -Row $Row -Key $g.Key
    if ($context) {
        $addressCard = New-AddressChoiceCard -Row $Row -Context $context -Dialog $d -After $after
        [void]$root.Children.Add($addressCard)
    }

    # What was found: one card per object, in the app's own look, with everything copyable.
    $results = New-Object System.Windows.Controls.StackPanel
    $results.Visibility = 'Collapsed'
    $foundRow = New-Object System.Windows.Controls.DockPanel
    $foundRow.Margin = '0,14,0,0'; $foundRow.Visibility = 'Collapsed'
    $copyAll = New-Object System.Windows.Controls.Button
    $copyAll.Content = 'Copy all'; $copyAll.Style = $window.FindResource('Quiet'); $copyAll.Padding = '9,1'; $copyAll.MinHeight = 24; $copyAll.Margin = '8,0,0,0'
    $copyAll.ToolTip = 'Copy every object found, as text'
    $copyAll.Add_Click({ param($src, $e); if ($src.Tag) { Copy-TextToClipboard ([string]$src.Tag) 'everything found' } })
    [System.Windows.Controls.DockPanel]::SetDock($copyAll, 'Right')
    [void]$foundRow.Children.Add($copyAll)
    $found = New-GuiText -Value '' -Brush 'B.Muted'
    $found.VerticalAlignment = 'Center'
    [void]$foundRow.Children.Add($found)

    $buttons = New-Object System.Windows.Controls.WrapPanel
    if ($g.Action) {
        $find = New-Object System.Windows.Controls.Button
        $find.Style = $window.FindResource('Primary')
        $findText = 'Find close matches'
        if ($g.Action -eq 'ShowOwner') { $findText = 'Show who has it' } elseif ($g.Action -eq 'PickAccount') { $findText = 'Show matching accounts' }
        $find.Content = $findText
        # The handlers read everything from the sender's Tag (they also run after this function returns).
        $find.Tag = @{ Row = $Row; Action = [string]$g.Action; Results = $results; CopyAll = $copyAll; FoundRow = $foundRow; Found = $found; Dialog = $d; After = $after }
        $find.Add_Click({
                param($src, $e)
                $v = $src.Tag
                try {
                    $window.Cursor = [System.Windows.Input.Cursors]::Wait
                    $list = @(Get-SmtpMigrationFixCandidates -Row $v.Row -Action $v.Action)
                    $v.Results.Children.Clear()
                    foreach ($item in $list) {
                        $one = New-FixCandidateCard -Candidate $item -AllowUse:($v.Action -ne 'ShowOwner') -OwnerFix:($v.Action -eq 'ShowOwner' -and $null -ne $state.Preflight)
                        if ($one.Tag.Use) {
                            $one.Tag.Use.Tag = @{ Candidate = $item; Row = $v.Row; Dialog = $v.Dialog }
                            $one.Tag.Use.Add_Click({ param($src, $e); $t = $src.Tag; if (Use-FixCandidate -Row $t.Row -Candidate $t.Candidate) { $t.Dialog.Close() } })
                        }
                        foreach ($fb in @($one.Tag.Fixes)) {
                            $fb.Tag.Row = $v.Row; $fb.Tag.Dialog = $v.Dialog; $fb.Tag.After = $v.After
                            $fb.Add_Click({
                                    param($src, $e)
                                    $t = $src.Tag
                                    if (Start-OwnerFix -Row $t.Row -Candidate $t.Candidate -Action $t.Action -Owner $t.Dialog) { $t.After.Recheck = $true; $t.Dialog.Close() }
                                })
                        }
                        [void]$v.Results.Children.Add($one)
                    }
                    $v.CopyAll.Tag = (@($list | ForEach-Object { Get-FixCandidateText $_ }) -join "`r`n`r`n")
                    $v.CopyAll.Visibility = $(if ($list.Count) { 'Visible' } else { 'Collapsed' })
                    $v.Results.Visibility = 'Visible'
                    $v.FoundRow.Visibility = 'Visible'
                    $v.Found.Text = $(if ($list.Count) { "$($list.Count) found. Nothing was changed." } else { 'Nothing found. Check the spelling, or look in the other directory (Step 2).' })
                }
                catch { $v.FoundRow.Visibility = 'Visible'; $v.CopyAll.Visibility = 'Collapsed'; $v.Found.Text = "The lookup failed: $($_.Exception.Message)" }
                finally { $window.Cursor = $null }
            })
        [void]$buttons.Children.Add($find)
    }
    $guide = New-Object System.Windows.Controls.Button
    $guide.Content = 'Open the guide'
    $guide.Style = $window.FindResource('Quiet')
    $guide.Add_Click({ Show-HelpGuide -Key 'check' })
    [void]$buttons.Children.Add($guide)
    $close = New-DialogButton 'Close'
    $close.Add_Click({ $d.Close() })
    [void]$buttons.Children.Add($close)

    [void]$root.Children.Add($foundRow)
    [void]$root.Children.Add($results)
    if ($buttons.Children.Count -gt 2) { $mainButton = $buttons.Children[0]; $buttons.Children.RemoveAt(0); $mainButton.Margin = '8,0,0,0'; [void]$buttons.Children.Add($mainButton) }
    $buttons.HorizontalAlignment = 'Right'
    Set-DialogFooter -Dialog $d -Scroll $scroll -Footer @($buttons)
    $d.Tag = @{ AddressCard = $addressCard; After = $after; Results = $results; Find = $(if ($g.Action) { $find } else { $null }) }
    if ($NoShow) { return $d }
    [void]$d.ShowDialog()
    # A fix changed the picture: check the list again so the row shows where it stands now.
    if ($after.Recheck) { Start-PlanCheck }
}

$script:AddressChoiceKeys = @('AddressInUse', 'ListClash', 'BadAddress', 'ChosenAddress')
$script:LastOwnerFix = $null

function Get-FixAddressContext {
    # When How to fix can give a row an address of its own: an email address change, a row that
    # was found, and a reason about its new address (or an address chosen for it before).
    # Returns its list entry, the check's domains and directory and the address chosen, or $null.
    param($Row, [string]$Key)
    if ($null -eq $Row -or -not $state.Preflight) { return $null }
    $set = $state.Preflight.Settings
    $id = [string](Get-RowValue $Row 'InputIdentifier')
    if ([string](Get-RowValue $set 'Change') -ne 'Smtp' -or -not $id -or -not [string](Get-RowValue $Row 'ObjectGUID')) { return $null }
    $ctx = @{
        Identifier = $id; OldDomain = [string](Get-RowValue $set 'OldDomain'); NewDomain = [string](Get-RowValue $set 'NewDomain')
        Directory = [string](Get-RowValue $set 'Directory'); Chosen = ''
    }
    if (-not $ctx.Directory) { $ctx.Directory = 'AD' }
    $map = Get-SmtpMigrationAddressChoiceMap -Text ([string]$script:AppSettings.AddressChoices) -OldDomain $ctx.OldDomain -NewDomain $ctx.NewDomain -Directory $ctx.Directory
    if ($map.ContainsKey($id.ToLowerInvariant())) { $ctx.Chosen = [string]$map[$id.ToLowerInvariant()] }
    if (-not $ctx.Chosen -and $script:AddressChoiceKeys -notcontains $Key) { return $null }
    return $ctx
}

function New-AddressChoiceCard {
    # How to fix > Use a different address: type an address, check it (read-only), then keep it
    # for this account and check the list again. The address is only written when you apply.
    # Handlers use only the sender's Tag, so the card also works in a window that is not modal.
    param($Row, [hashtable]$Context, $Dialog, [hashtable]$After)
    $card = New-GuiCard
    $card.Card.Margin = '0,16,0,0'
    [void]$card.Panel.Children.Add((New-GuiText -Value 'Use a different address' -Weight 'SemiBold' -Size 14 -Space '0,0,0,4'))
    $proposed = [string](Get-RowValue $Row 'ProposedPrimarySMTP')
    $intro = $(if ($Context.Chosen) { "This account gets $($Context.Chosen), chosen here. Type another address, or stop using it." }
        elseif ($proposed) { "Give this account an address of your own instead of $proposed. The app keeps it for this account (no CSV edit); nothing is changed until you apply." }
        else { 'Give this account an address of your own. The app keeps it for this account (no CSV edit); nothing is changed until you apply.' })
    [void]$card.Panel.Children.Add((New-GuiText -Value $intro -Brush 'B.Muted' -Space '0,0,0,8'))
    $line = New-Object System.Windows.Controls.DockPanel
    $check = New-Object System.Windows.Controls.Button
    $check.Content = 'Check address'; $check.Margin = '8,0,0,0'; $check.Padding = '12,2'
    $check.ToolTip = 'Checks the address and that nothing else has it. Nothing is changed.'
    [System.Windows.Controls.DockPanel]::SetDock($check, 'Right')
    $box = New-Object System.Windows.Controls.TextBox
    $box.Text = $(if ($Context.Chosen) { $Context.Chosen } else { $proposed })
    $box.ToolTip = "The whole address, for example first.last@$(if ($Context.NewDomain) { $Context.NewDomain } else { 'example.org' })"
    [void]$line.Children.Add($check); [void]$line.Children.Add($box)
    [void]$card.Panel.Children.Add($line)
    $result = New-GuiText -Value '' -Space '0,8,0,0'
    $result.Visibility = 'Collapsed'
    [void]$card.Panel.Children.Add($result)
    $actions = New-Object System.Windows.Controls.WrapPanel
    $actions.Margin = '0,10,0,0'
    $use = New-Object System.Windows.Controls.Button
    $use.Content = 'Use it and check again'; $use.Style = $window.FindResource('Primary'); $use.Padding = '12,2'; $use.Margin = '0,0,8,0'
    $use.ToolTip = 'Keeps this address for this account and runs the check again. Nothing is changed until you apply.'
    [void]$actions.Children.Add($use)
    $stop = $null
    if ($Context.Chosen) {
        $stop = New-Object System.Windows.Controls.Button
        $stop.Content = 'Stop using this address'; $stop.Padding = '12,2'
        $stop.ToolTip = 'Goes back to the address the check works out, and runs the check again'
        [void]$actions.Children.Add($stop)
    }
    [void]$card.Panel.Children.Add($actions)
    $view = @{ Row = $Row; Context = $Context; Box = $box; Result = $result; Dialog = $Dialog; After = $After; Check = $check; Use = $use; Stop = $stop; Last = $null }
    foreach ($b in @($check, $use, $stop)) { if ($b) { $b.Tag = $view } }
    $check.Add_Click({ param($src, $e); [void](Test-AddressChoice -View $src.Tag) })
    $use.Add_Click({ param($src, $e); if (Save-AddressChoice -View $src.Tag) { $src.Tag.After.Recheck = $true; $src.Tag.Dialog.Close() } })
    if ($stop) { $stop.Add_Click({ param($src, $e); if (Save-AddressChoice -View $src.Tag -Remove) { $src.Tag.After.Recheck = $true; $src.Tag.Dialog.Close() } }) }
    $card.Card.Tag = $view
    return $card.Card
}

function Test-AddressChoice {
    # Checks the typed address (read-only) and shows the answer under the box.
    param([hashtable]$View)
    $View.Last = $null
    try { $r = Test-SmtpMigrationNewAddress -Row $View.Row -Address ([string]$View.Box.Text) -Plan @($state.Preflight.Plan) }
    catch {
        $View.Result.Text = "The address could not be checked: $($_.Exception.Message)"
        $View.Result.Foreground = Get-Brush 'B.Red'; $View.Result.Visibility = 'Visible'
        return $null
    }
    $text = [string]$r.Reason
    if (@($r.Owners).Count) { $text += "`n" + (@($r.Owners) -join "`n") }
    $View.Result.Text = $text
    $View.Result.Foreground = Get-Brush $(if ($r.Ok) { 'B.Green' } else { 'B.Red' })
    $View.Result.Visibility = 'Visible'
    $View.Last = $r
    return $r
}

function Save-AddressChoice {
    # Keeps (or, with -Remove, forgets) the address for this account. It is used by the next check
    # of the same domains and directory, and survives a restart and an update (AddressChoices).
    param([hashtable]$View, [switch]$Remove)
    $c = $View.Context
    if ($Remove) {
        $script:AppSettings.AddressChoices = Set-SmtpMigrationAddressChoice -Text ([string]$script:AppSettings.AddressChoices) -Identifier $c.Identifier -OldDomain $c.OldDomain -NewDomain $c.NewDomain -Directory $c.Directory -Remove
        if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }
        Write-Log "How to fix: '$($c.Identifier)' goes back to the address the check works out. Checking the list again."
        return $true
    }
    $r = Test-AddressChoice -View $View
    if ($null -eq $r -or -not $r.Ok) { return $false }
    $script:AppSettings.AddressChoices = Set-SmtpMigrationAddressChoice -Text ([string]$script:AppSettings.AddressChoices) -Identifier $c.Identifier -Address $r.Address -OldDomain $c.OldDomain -NewDomain $c.NewDomain -Directory $c.Directory
    if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }
    Write-Log "How to fix: '$($c.Identifier)' gets $($r.Address). Nothing was changed; checking the list again."
    return $true
}

function Start-OwnerFix {
    # How to fix > Remove this address from it / Delete this contact: the preview, the typed word
    # (APPLY or DELETE) and the pop-up, then the change with its backup. $true when it was done.
    param($Row, $Candidate, [ValidateSet('RemoveAddress', 'DeleteContact')][string]$Action, $Owner)
    if ($state.Busy) { return $false }
    $dir = [string](Get-RowValue $Candidate 'Directory')
    if (-not $dir) { $dir = 'AD' }
    try { $plan = Get-SmtpMigrationOwnerFixPlan -Row $Row -ObjectGUID ([string]$Candidate.ObjectGUID) -Directory $dir -Address ([string]$Candidate.Address) -Action $Action }
    catch { Show-Error "Could not read that object. $($_.Exception.Message)"; return $false }
    if ($plan.Status -ne 'READY') { Show-Message -Title 'This cannot be done here' -Icon 'Warning' -Text "$($plan.Reason)`n`nNothing was changed."; return $false }
    $type = ([string]$plan.ObjectType).ToLowerInvariant()
    $where = $(if ($dir -eq 'EXO') { 'Exchange Online' } else { 'Active Directory' })
    if ($Action -eq 'DeleteContact') {
        $word = 'DELETE'; $title = 'Delete this contact'; $button = 'Delete contact'
        $text = "Delete the contact '$($plan.Name)' in $where? It has $($plan.Address), which $($plan.ForRow) needs."
        if (@($plan.Groups).Count) { $text += " It is in: $(@($plan.Groups) -join ', ')." }
        $text += "`n`nIts name, addresses and groups are saved to a backup first. Undo can make it again, as a new object."
        $rows = @([pscustomobject]@{ Name = [string]$plan.Name; Before = "Contact with $($plan.Address)"; After = 'Deleted' })
    }
    else {
        $word = 'APPLY'; $title = 'Remove this address'; $button = 'Remove address'
        $text = "Remove $($plan.Address) from the $type '$($plan.Name)' in $where, so $($plan.ForRow) can have it? Its other addresses stay as they are.`n`nA backup is saved first, and it can be undone on the Undo page."
        $rows = @([pscustomobject]@{ Name = [string]$plan.Name; Before = [string]$plan.Address; After = 'Removed' })
    }
    if (-not (Show-TypedConfirm -Title $title -Word $word -ActionText $button -Text $text)) { Write-Log 'How to fix: cancelled. Nothing was changed.'; return $false }
    $sure = Confirm-Action -Title "${title}?" -Text "$text$(if ($state.Demo) { "`n`nDemo: nothing real is changed." })" -OkText $button -Danger:($Action -eq 'DeleteContact') -Rows $rows `
        -Path $ui.OutputBox.Text.Trim() -PathLabel 'Backups are saved in' -Badge $(if ($state.Demo) { 'DEMO' } else { '' }) -Owner $Owner
    if (-not $sure) { Write-Log 'How to fix: cancelled. Nothing was changed.'; return $false }
    return (Invoke-OwnerFixChange -Plan $plan -Word $word)
}

function Invoke-OwnerFixChange {
    # The change itself (the window test calls this with the word). The module saves the backup,
    # re-reads the object just before the write and reads it again afterwards.
    param($Plan, [string]$Word)
    $out = @{ Done = $false }
    $script:LastOwnerFix = $null
    Invoke-Guarded 'The fix did not work.' {
        $r = Invoke-SmtpMigrationOwnerFix -Plan @($Plan) -Confirmation $Word -OutputRoot $ui.OutputBox.Text.Trim() -OnProgress $progressCallback
        $script:LastOwnerFix = $r
        $res = @($r.Results)[0]
        $what = $(if ([string]$Plan.Action -eq 'DeleteContact') { "Deleted the contact '$($Plan.Name)'" } else { "Removed $($Plan.Address) from '$($Plan.Name)'" })
        Write-Log "How to fix: $(if ($res.Result -eq 'SUCCESS') { $what } else { "$($res.Result): $($res.Error)" }). Backup: $($r.Paths.BackupJson)"
        try { Update-RunHistory } catch { }
        if ([string]$res.Result -eq 'SUCCESS') {
            $out.Done = $true
            Set-Status "$what. Checking the list again." 100
            Show-Message -Title 'Done' -Text "$what and checked it. Undo is on the Undo page, from this backup:`n$($r.Paths.BackupJson)"
        }
        else {
            Set-Status 'The fix did not work.' 0
            Show-Error "$($res.Error)`n`nPartly changed: $($res.PartialChange). Backup: $($r.Paths.BackupJson)"
        }
    }
    return $out.Done
}

function Get-RowValue {
    # Property read that is safe under StrictMode for rows of different shapes.
    param($Row, [string]$Name)
    if ($null -eq $Row) { return $null }
    $p = $Row.PSObject.Properties[$Name]
    if ($null -eq $p) { return $null }
    return $p.Value
}

# -----------------------------------------------------------------------------
# Report builder
# -----------------------------------------------------------------------------

function Get-ReportDataSets {
    # Every list the window currently holds, as @{ Name; Rows; File }.
    $sets = New-Object System.Collections.Generic.List[object]
    $add = {
        param([string]$Name, $Rows, [string]$File)
        $list = @($Rows | Where-Object { $null -ne $_ })
        if ($list.Count -gt 0) { $sets.Add(@{ Name = $Name; Rows = $list; File = $File }) }
    }
    if ($state.Preflight) {
        $plan = @($state.Preflight.Plan)
        & $add 'Check: every account' $plan 'Check-All-Accounts'
        & $add 'Check: accounts that will change' @($plan | Where-Object { $_.Status -eq 'READY' }) 'Check-Will-Change'
        & $add 'Check: skipped, left out and errors' @($plan | Where-Object { $_.Status -ne 'READY' }) 'Check-Skipped-And-Errors'
        $people = @($plan | Where-Object { $_.Status -eq 'READY' } | ForEach-Object {
                New-Object PSObject -Property ([ordered]@{ Name = $_.Name; CurrentAddress = $_.CurrentPrimarySMTP; NewAddress = $_.ProposedPrimarySMTP; NewSignIn = $_.ProposedUPN })
            })
        & $add 'People to notify' $people 'People-To-Notify'
    }
    if ($state.ContainsKey('WorkbookRows') -and $state.WorkbookRows) { & $add 'Review workbook: every row' @($state.WorkbookRows) 'Review-Workbook-Rows' }
    if ($state.Results) { & $add 'Apply: results' @($state.Results) 'Apply-Results' }
    if ($state.Reconciliation) { & $add 'Microsoft 365 comparison' @($state.Reconciliation) 'Microsoft-365-Comparison' }
    if ($state.RollbackPlan) { & $add 'Undo: preview' @($state.RollbackPlan) 'Undo-Preview' }
    if ($state.RollbackResults) { & $add 'Undo: results' @($state.RollbackResults) 'Undo-Results' }
    if ($state.DomainInfo) {
        $i = $state.DomainInfo
        $rows = New-Object System.Collections.Generic.List[object]
        $rows.Add((New-Object PSObject -Property ([ordered]@{ Kind = 'Active Directory domain'; Value = [string]$i.DomainName; Accounts = '' })))
        foreach ($s in @($i.UpnSuffixes)) { if ($s) { $rows.Add((New-Object PSObject -Property ([ordered]@{ Kind = 'Sign-in (UPN) suffix'; Value = [string]$s; Accounts = '' }))) } }
        foreach ($m in @($i.MailDomains)) { if ($m) { $rows.Add((New-Object PSObject -Property ([ordered]@{ Kind = 'Email domain in use'; Value = [string]$m.Domain; Accounts = [string]$m.Accounts }))) } }
        foreach ($a in @($i.AcceptedDomains)) { if ($a) { $rows.Add((New-Object PSObject -Property ([ordered]@{ Kind = 'Exchange accepted domain'; Value = [string]$a; Accounts = '' }))) } }
        & $add 'Domains and sign-in suffixes' $rows 'Domains-And-Suffixes'
    }
    $sendLog = @(Get-SmtpMigrationNoticeSendLog -LogPath (Get-NoticeSendLogPath))
    if ($sendLog.Count) { & $add 'Notices: send log' $sendLog 'Notices-Send-Log' }
    if ($state.SyncServers) { & $add 'Entra Connect servers found' @($state.SyncServers) 'Entra-Connect-Servers' }
    try {
        $annSendLog = @(Get-SmtpMigrationNoticeSendLog -LogPath (Get-NoticeSendLogPath -Announcement))
        if ($annSendLog.Count) { & $add 'Announcement: send log' $annSendLog 'Announcement-Send-Log' }
    }
    catch { }
    try { if ($state['Batch'] -and [string]$state['Batch'].SetPath) { & $add 'Batches' @(Get-SmtpMigrationBatches -SetPath ([string]$state['Batch'].SetPath) | Select-Object Name, Accounts, Status, When, Changed, Failed, Run) 'Batches' } } catch { }
    try { if ($state['Runs']) { & $add 'Past runs (undo history)' @($state['Runs'] | Select-Object When, Type, Where, Accounts, Changed, State, Undone, Folder) 'Past-Runs' } } catch { }
    $logLines = @($ui.LogBox.Text -split "`r?`n" | Where-Object { $_ } | ForEach-Object { New-Object PSObject -Property @{ Line = $_ } })
    & $add 'Activity log (includes sync)' $logLines 'Activity-Log'
    return $sets.ToArray()
}

function Get-ReportStatusValues {
    param($Rows)
    $seen = New-Object System.Collections.Generic.List[string]
    foreach ($r in @($Rows)) {
        $s = [string](Get-RowValue $r 'Status')
        if (-not $s) { $s = [string](Get-RowValue $r 'Result') }
        if ($s -and -not $seen.Contains($s)) { $seen.Add($s) }
    }
    return [string[]]$seen
}

function Save-ReportOrganization {
    param([string]$Name)
    if ([string]$script:AppSettings.ReportOrganization -ne $Name) {
        $script:AppSettings.ReportOrganization = $Name
        Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings
        try { $ui.ReportOrgBox.Text = $Name } catch { }
    }
}

function New-GuiChip {
    # A pill that is on or off. -Tag carries the value behind the friendly text.
    param([string]$Text, [string]$Tag, [bool]$On = $true, [string]$Tip)
    $c = New-Object System.Windows.Controls.Primitives.ToggleButton
    $c.Style = $window.FindResource('Chip')
    $c.Content = $Text; $c.Tag = $Tag; $c.IsChecked = $On
    if ($Tip) { $c.ToolTip = $Tip }
    return $c
}

function Get-ReportStatusLabel {
    # Plain words for the status values a report can be filtered by.
    param([string]$Status)
    $known = @{ READY = 'Will change'; SKIP = 'No change (skipped)'; ERROR = 'Errors'; SUCCESS = 'Changed'; FAILED = 'Failed'; RESTORED = 'Restored'; RESTORE = 'Will be restored'; WARN = 'Warnings'; OK = 'OK'; SENT = 'Sent'; DEMO = 'Demo (not sent)'; 'NOT SENT' = 'Not sent'; 'ALREADY SENT' = 'Already sent' }
    if ($known.ContainsKey($Status)) { return [string]$known[$Status] }
    return $Status
}

function Get-ReportOpenFolder {
    # Where a report goes when it is opened without being saved: a folder of this user's
    # temporary files. Reports older than a week are cleared out each time.
    $folder = Join-Path ([System.IO.Path]::GetTempPath()) 'SmtpMigrationUtility\Reports'
    if (-not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
    try {
        $old = (Get-Date).AddDays(-7)
        foreach ($f in @(Get-ChildItem -LiteralPath $folder -File -ErrorAction SilentlyContinue)) {
            if ($f.LastWriteTime -lt $old) { Remove-Item -LiteralPath $f.FullName -Force -ErrorAction SilentlyContinue }
        }
    }
    catch { }
    return $folder
}

function Show-ReportBuilder {
    # Choose a list, its columns and filters, the format (web page, PDF, Word, Excel, CSV), and a heading.
    # The choices are chips with plain-word names, the preview shows the report as it will be,
    # and the buttons stay at the bottom. -NoShow returns the window (window test).
    param([string]$Preferred, [switch]$NoShow)
    $sets = @(Get-ReportDataSets)
    if ($sets.Count -eq 0) { Show-Message 'There is nothing to report yet. Run a check first.'; return }

    $d = New-DialogWindow -Title 'Build a report' -Width 1040 -Height ([Math]::Max(560, [Math]::Min(780, [System.Windows.SystemParameters]::WorkArea.Height - 40)))
    $d.MinWidth = 720; $d.MinHeight = 520
    $layout = New-Object System.Windows.Controls.DockPanel
    $layout.Margin = '20'

    $top = New-Object System.Windows.Controls.StackPanel
    [System.Windows.Controls.DockPanel]::SetDock($top, 'Top')
    [void]$top.Children.Add((New-GuiText -Value 'Build a report' -Size 19 -Weight 'SemiBold' -Space '0,0,0,4'))
    [void]$top.Children.Add((New-GuiText -Value 'Reports only save what is already on screen. Nothing in the directory is read or changed.' -Brush 'B.Muted' -Space '0,0,0,14'))
    [void]$layout.Children.Add($top)

    # Footer: always visible, whatever the size of the window.
    $footer = New-Object System.Windows.Controls.DockPanel
    $footer.Margin = '0,14,0,0'
    [System.Windows.Controls.DockPanel]::SetDock($footer, 'Bottom')
    $buttons = New-Object System.Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'
    [System.Windows.Controls.DockPanel]::SetDock($buttons, 'Right')
    $cancel = New-DialogButton 'Close'
    $open = New-DialogButton 'Open'
    $open.Name = 'ReportOpen'
    $open.ToolTip = 'Opens the report now in its usual app (browser, PDF viewer, Word or Excel) without asking where to save it. It is kept in a temporary folder for a week; use Save report... to keep it.'
    $save = New-DialogButton 'Save report...' -Primary
    [void]$buttons.Children.Add($cancel); [void]$buttons.Children.Add($open); [void]$buttons.Children.Add($save)
    [void]$footer.Children.Add($buttons)
    $count = New-GuiText -Value '' -Brush 'B.Muted'
    $count.VerticalAlignment = 'Center'
    [void]$footer.Children.Add($count)
    [void]$layout.Children.Add($footer)

    # Options: two cards side by side. Left: what and how. Right: which rows and columns.
    $options = New-Object System.Windows.Controls.Grid
    [System.Windows.Controls.DockPanel]::SetDock($options, 'Top')
    foreach ($w in @('5*', '16', '7*')) { $cd = New-Object System.Windows.Controls.ColumnDefinition; $cd.Width = $w; [void]$options.ColumnDefinitions.Add($cd) }
    $mkCard = {
        param([int]$Column)
        $card = New-Object System.Windows.Controls.Border
        $card.Background = Get-Brush 'B.Surface'; $card.BorderBrush = Get-Brush 'B.Line'; $card.BorderThickness = '1'; $card.CornerRadius = '10'; $card.Padding = '16,14'
        [System.Windows.Controls.Grid]::SetColumn($card, $Column)
        $panel = New-Object System.Windows.Controls.StackPanel
        $card.Child = $panel
        [void]$options.Children.Add($card)
        $panel
    }
    $left = & $mkCard 0
    $right = & $mkCard 2
    [void]$layout.Children.Add($options)

    [void]$left.Children.Add((New-GuiText -Value 'What to include' -Weight 'SemiBold' -Space '0,0,0,4'))
    $pick = New-Object System.Windows.Controls.ComboBox
    foreach ($s in $sets) { [void]$pick.Items.Add("$($s.Name)  ($($s.Rows.Count))") }
    $start = 0
    for ($n = 0; $n -lt $sets.Count; $n++) { if ($Preferred -and $sets[$n].Name -eq $Preferred) { $start = $n } }
    [void]$left.Children.Add($pick)
    [void]$left.Children.Add((New-GuiText -Value 'Heading' -Weight 'SemiBold' -Space '0,12,0,4'))
    $titleBox = New-Object System.Windows.Controls.TextBox
    $titleBox.ToolTip = 'The title at the top of the report'
    [void]$left.Children.Add($titleBox)
    [void]$left.Children.Add((New-GuiText -Value 'Organization name' -Weight 'SemiBold' -Space '0,12,0,4'))
    $orgBox = New-Object System.Windows.Controls.TextBox
    $orgBox.Text = [string]$script:AppSettings.ReportOrganization
    $orgBox.ToolTip = 'Optional. Shown above the title, and remembered.'
    [void]$left.Children.Add($orgBox)
    [void]$left.Children.Add((New-GuiText -Value 'Format' -Weight 'SemiBold' -Space '0,12,0,6'))
    $formats = New-Object System.Windows.Controls.WrapPanel
    $asHtml = New-GuiSegment -Text 'Web page' -Group 'ReportFormat' -Tag 'Html' -On $true -Tip 'An HTML page that opens in your browser, ready to print'
    $asPdf = New-GuiSegment -Text 'PDF' -Group 'ReportFormat' -Tag 'Pdf' -Tip 'A PDF on landscape pages. Made by the app itself: no printer or Office needed'
    $asDocx = New-GuiSegment -Text 'Word' -Group 'ReportFormat' -Tag 'Docx' -Tip 'A Word document (.docx) you can edit. No Office needed to make it'
    $asXlsx = New-GuiSegment -Text 'Excel' -Group 'ReportFormat' -Tag 'Xlsx' -Tip 'An Excel workbook (.xlsx) with filter buttons on the headings. No Office needed to make it'
    $asCsv = New-GuiSegment -Text 'CSV' -Group 'ReportFormat' -Tag 'Csv' -Tip 'A plain CSV file for Excel or another program'
    $formatChoices = @($asHtml, $asPdf, $asDocx, $asXlsx, $asCsv)
    foreach ($f in $formatChoices) { [void]$formats.Children.Add($f) }
    [void]$left.Children.Add($formats)

    [void]$right.Children.Add((New-GuiText -Value 'Rows' -Weight 'SemiBold' -Space '0,0,0,6'))
    $statusPanel = New-Object System.Windows.Controls.WrapPanel
    [void]$right.Children.Add($statusPanel)
    $containsBox = New-Object System.Windows.Controls.TextBox
    $containsBox.Margin = '0,2,0,0'
    $containsBox.ToolTip = 'Only rows that contain this text, for example an OU, a batch name or a domain. Leave empty for all rows.'
    [void]$right.Children.Add((New-GuiText -Value 'Only rows containing (optional)' -Brush 'B.Muted' -Space '0,2,0,4'))
    [void]$right.Children.Add($containsBox)
    $colHead = New-Object System.Windows.Controls.DockPanel
    $colHead.Margin = '0,12,0,6'
    $none = New-Object System.Windows.Controls.Button; $none.Content = 'None'; $none.Style = $window.FindResource('Quiet'); $none.Padding = '8,2'; $none.MinHeight = 24; $none.Margin = '0'
    $all = New-Object System.Windows.Controls.Button; $all.Content = 'All'; $all.Style = $window.FindResource('Quiet'); $all.Padding = '8,2'; $all.MinHeight = 24; $all.Margin = '0'
    [System.Windows.Controls.DockPanel]::SetDock($none, 'Right'); [System.Windows.Controls.DockPanel]::SetDock($all, 'Right')
    [void]$colHead.Children.Add($none); [void]$colHead.Children.Add($all)
    [void]$colHead.Children.Add((New-GuiText -Value 'Columns' -Weight 'SemiBold'))
    [void]$right.Children.Add($colHead)
    $colPanel = New-Object System.Windows.Controls.WrapPanel
    [void]$right.Children.Add($colPanel)

    # Preview: the report's own rows and headings, in whatever height is left.
    $previewHead = New-GuiText -Value 'Preview' -Weight 'SemiBold' -Space '0,14,0,6'
    [System.Windows.Controls.DockPanel]::SetDock($previewHead, 'Top')
    [void]$layout.Children.Add($previewHead)
    $preview = New-Object System.Windows.Controls.DataGrid
    $preview.AutoGenerateColumns = $false; $preview.IsReadOnly = $true; $preview.MinHeight = 90
    $preview.RowStyle = $window.FindResource('StatusRows')
    [void]$layout.Children.Add($preview)

    $view = @{ Sets = $sets; Pick = $pick; StatusPanel = $statusPanel; ColumnPanel = $colPanel; Preview = $preview; Count = $count; Footer = $footer; Html = $asHtml; Csv = $asCsv; Labels = @{} }
    $d.Tag = $view
    $chosen = { param($Panel) @($Panel.Children | Where-Object { $_ -is [System.Windows.Controls.Primitives.ToggleButton] -and $_.IsChecked } | ForEach-Object { [string]$_.Tag }) }
    $recount = {
        $set = $sets[$pick.SelectedIndex]
        $cols = @(& $chosen $colPanel)
        $rows = @(Select-SmtpMigrationReportRows -Rows $set.Rows -Status (& $chosen $statusPanel) -Contains $containsBox.Text.Trim())
        $count.Text = "$($rows.Count) of $($set.Rows.Count) row(s), $($cols.Count) column(s)."
        $preview.Columns.Clear()
        foreach ($c in $cols) {
            $col = New-Object System.Windows.Controls.DataGridTextColumn
            $col.Header = [string]$view.Labels[$c]
            $col.Binding = New-Object System.Windows.Data.Binding $c
            $col.MaxWidth = 320
            [void]$preview.Columns.Add($col)
        }
        # The preview shows plain text, so a list of addresses reads as text too. Status and
        # Result are always there, because the row colours follow them.
        $shown = @($rows | Select-Object -First 50 | ForEach-Object {
                $r = $_; $t = New-Object PSObject
                foreach ($c in @($cols) + @('Status', 'Result')) {
                    if ($t.PSObject.Properties[$c]) { continue }
                    $v = Get-RowValue $r $c
                    if ($null -ne $v -and $v -is [System.Collections.IEnumerable] -and -not ($v -is [string])) { $v = @($v) -join '; ' }
                    $t | Add-Member -NotePropertyName $c -NotePropertyValue ([string]$v)
                }
                $t
            })
        $preview.ItemsSource = $shown
        $previewHead.Text = $(if ($rows.Count -gt 50) { "Preview (first 50 of $($rows.Count) rows)" } else { 'Preview' })
        $save.IsEnabled = ($cols.Count -gt 0)
        $open.IsEnabled = ($cols.Count -gt 0)
    }
    $fill = {
        $set = $sets[$pick.SelectedIndex]
        $titleBox.Text = [string]$set.Name
        $statusPanel.Children.Clear()
        foreach ($v in @(Get-ReportStatusValues $set.Rows)) {
            $chip = New-GuiChip -Text (Get-ReportStatusLabel $v) -Tag $v -Tip "Rows whose status is $v"
            $chip.Add_Click({ & $recount })
            [void]$statusPanel.Children.Add($chip)
        }
        if ($statusPanel.Children.Count -eq 0) { [void]$statusPanel.Children.Add((New-GuiText -Value 'Every row is included: this list has no status to choose by.' -Brush 'B.Muted' -Space '0,0,0,6')) }
        $names = @(Get-SmtpMigrationReportColumns -Rows $set.Rows)
        $view.Labels = Get-SmtpMigrationReportColumnLabel -Columns $names -AsTable
        $colPanel.Children.Clear()
        foreach ($c in $names) {
            # Internal identifiers are off unless asked for.
            $chip = New-GuiChip -Text ([string]$view.Labels[$c]) -Tag $c -On (@('ObjectGUID', 'DistinguishedName', 'BackupProxyAddresses') -notcontains $c) -Tip "Field: $c"
            $chip.Add_Click({ & $recount })
            [void]$colPanel.Children.Add($chip)
        }
        & $recount
    }
    $pick.Add_SelectionChanged({ & $fill })
    $containsBox.Add_TextChanged({ & $recount })
    $all.Add_Click({ foreach ($c in $colPanel.Children) { $c.IsChecked = $true }; & $recount })
    $none.Add_Click({ foreach ($c in $colPanel.Children) { $c.IsChecked = $false }; & $recount })
    $cancel.Add_Click({ $d.Close() })
    $writeReport = {
        # Writes the report as the window is set. -Path '' means: open it straight away from a
        # temporary folder, without asking where to save.
        param([string]$Path)
        $set = $sets[$pick.SelectedIndex]
        $cols = @(& $chosen $colPanel)
        if ($cols.Count -eq 0) { Show-Message 'Choose at least one column.'; return $null }
        $format = 'Html'
        foreach ($f in $formatChoices) { if ($f.IsChecked) { $format = [string]$f.Tag } }
        $kinds = @{ Html = @('Web page', '.html'); Pdf = @('PDF document', '.pdf'); Docx = @('Word document', '.docx'); Xlsx = @('Excel workbook', '.xlsx'); Csv = @('CSV file', '.csv') }
        $name = "$($set.File)-$(Get-Date -Format 'yyyyMMdd-HHmmss')$($kinds[$format][1])"
        if (-not $Path) { $Path = Join-Path (Get-ReportOpenFolder) $name }
        elseif ($Path -eq '?') {
            $dialog = New-Object Microsoft.Win32.SaveFileDialog
            $dialog.Title = 'Save report'
            $dialog.Filter = "$($kinds[$format][0]) (*$($kinds[$format][1]))|*$($kinds[$format][1])"
            $dialog.FileName = $name
            $folder = $(if ($state.Paths) { [string]$state.Paths.Folder } else { $ui.OutputBox.Text.Trim() })
            try { if ($folder -and (Test-Path -LiteralPath $folder)) { $dialog.InitialDirectory = $folder } } catch { }
            if (-not $dialog.ShowDialog($d)) { return $null }
            $Path = $dialog.FileName
        }
        $org = $orgBox.Text.Trim()
        $r = Export-SmtpMigrationCustomReport -Rows $set.Rows -Path $Path -Format $format -Columns $cols -Labels $view.Labels `
            -Status (& $chosen $statusPanel) -Contains $containsBox.Text.Trim() -Title $titleBox.Text.Trim() -Organization $org -Subtitle $(if ($state.Demo) { 'Demo data' } else { '' })
        Save-ReportOrganization $org
        return $r
    }
    $view.Write = $writeReport
    $open.Add_Click({
            try {
                $r = & $writeReport ''
                if ($null -eq $r) { return }
                Write-Log "Report opened: $($r.Path) ($($r.Rows) row(s))"
                try { Start-Process -FilePath $r.Path }
                catch { Show-AppDialog -Title 'No app opens this kind of file here' -Text "The report was made, but this computer has no app set for it. Open the folder to find it, or choose another format (a web page opens in any browser)." -Kind 'Warning' -Path $r.Path -PathLabel 'Report' -Owner $d | Out-Null }
            }
            catch { Show-Error "Could not make the report: $($_.Exception.Message)" }
        })
    $save.Add_Click({
            try {
                $r = & $writeReport '?'
                if ($null -eq $r) { return }
                Write-Log "Report saved: $($r.Path) ($($r.Rows) row(s), $(@($r.Columns).Count) column(s))"
                if (Confirm-Action -Text "Saved $($r.Rows) row(s)." -Title 'Report saved' -OkText 'Open it' -CancelText 'Close' -Kind 'Information' -Path $r.Path -PathLabel 'Saved to' -Owner $d) {
                    try { Start-Process -FilePath $r.Path } catch { Show-Error "Could not open the report: $($_.Exception.Message)" }
                }
            }
            catch { Show-Error "Could not save the report: $($_.Exception.Message)" }
        })

    $d.Content = $layout
    $pick.SelectedIndex = $start
    if ($NoShow) { return $d }
    [void]$d.ShowDialog()
}

# -----------------------------------------------------------------------------
# Notice on outgoing mail: one Exchange Online mail flow rule, with the full safety path.
# -----------------------------------------------------------------------------

function New-GuiSegment {
    # One of a few choices, as a joined button. -Tag carries the value.
    param([string]$Text, [string]$Group, [string]$Tag, [bool]$On = $false, [string]$Tip)
    $r = New-Object System.Windows.Controls.RadioButton
    $r.Style = $window.FindResource('Segment')
    $r.Content = $Text; $r.GroupName = $Group; $r.Tag = $Tag; $r.IsChecked = $On
    if ($Tip) { $r.ToolTip = $Tip }
    return $r
}

function Set-DialogFrame {
    # The one frame for a window: a heading at the top, the content in the middle, and the main
    # buttons in a footer with a line above it, always in sight. -FooterLeft is a count or note
    # shown at the left of the footer.
    param($Dialog, $Top, $Body, $Footer, $FooterLeft)
    $dock = New-Object System.Windows.Controls.DockPanel
    $dock.LastChildFill = $true
    $bar = New-Object System.Windows.Controls.Border
    $bar.Name = 'DialogFooter'
    $bar.Background = Get-Brush 'B.Surface'; $bar.BorderBrush = Get-Brush 'B.Line'; $bar.BorderThickness = '0,1,0,0'; $bar.Padding = '20,12,20,12'
    $row = New-Object System.Windows.Controls.DockPanel
    if ($null -ne $Footer) {
        $Footer.Margin = '0,0,0,0'; $Footer.HorizontalAlignment = 'Right'
        [System.Windows.Controls.DockPanel]::SetDock($Footer, 'Right')
        [void]$row.Children.Add($Footer)
    }
    if ($null -ne $FooterLeft) { $FooterLeft.Margin = '0,0,12,0'; $FooterLeft.VerticalAlignment = 'Center'; [void]$row.Children.Add($FooterLeft) }
    $bar.Child = $row
    [System.Windows.Controls.DockPanel]::SetDock($bar, 'Bottom')
    [void]$dock.Children.Add($bar)
    if ($null -ne $Top) {
        $Top.Margin = '20,18,20,10'
        [System.Windows.Controls.DockPanel]::SetDock($Top, 'Top')
        [void]$dock.Children.Add($Top)
    }
    $Body.Margin = $(if ($null -ne $Top) { '20,0,20,16' } else { '20,18,20,16' })
    [void]$dock.Children.Add($Body)
    $Dialog.Content = $dock
}

function Convert-PanelToCards {
    # Groups the children of a panel into cards. A card starts at each line of text that matches
    # one of -Headings (wildcards allowed) and runs to the next such line; what comes before the
    # first heading stays as it is. The controls themselves are only moved, so their handlers
    # and the variables that hold them keep working.
    param($Panel, [string[]]$Headings)
    $items = @($Panel.Children)
    $Panel.Children.Clear()
    $current = $null
    $made = 0
    foreach ($el in $items) {
        $isHead = $false
        if ($el -is [System.Windows.Controls.TextBlock]) { foreach ($h in $Headings) { if ([string]$el.Text -like $h) { $isHead = $true } } }
        if ($isHead) {
            $c = New-GuiCard
            $c.Card.Margin = '0,0,0,10'
            $el.FontWeight = 'SemiBold'; $el.Margin = '0,0,0,6'
            [void]$Panel.Children.Add($c.Card)
            $current = $c.Panel
            $made++
        }
        if ($null -ne $current) { [void]$current.Children.Add($el) } else { [void]$Panel.Children.Add($el) }
    }
    return $made
}

function New-DialogHeading {
    # Title and one line of explanation, as at the top of Build a report.
    param([string]$Title, [string]$Intro)
    $top = New-Object System.Windows.Controls.StackPanel
    [void]$top.Children.Add((New-GuiText -Value $Title -Size 19 -Weight 'SemiBold' -Space '0,0,0,4'))
    if ($Intro) { [void]$top.Children.Add((New-GuiText -Value $Intro -Brush 'B.Muted' -Space '0,0,0,2')) }
    return $top
}

function Set-DialogFooter {
    # The one layout for a dialog that scrolls: the main buttons sit in a footer docked to the
    # bottom of the window, outside the part that scrolls, so they are never out of sight.
    param($Dialog, $Scroll, [object[]]$Footer)
    $dock = New-Object System.Windows.Controls.DockPanel
    $dock.LastChildFill = $true
    $bar = New-Object System.Windows.Controls.Border
    $bar.Background = Get-Brush 'B.Surface'; $bar.BorderBrush = Get-Brush 'B.Line'; $bar.BorderThickness = '0,1,0,0'; $bar.Padding = '20,12,20,12'
    $stack = New-Object System.Windows.Controls.StackPanel
    foreach ($f in $Footer) { if ($null -ne $f) { $f.Margin = $(if ($stack.Children.Count) { '0,10,0,0' } else { '0,0,0,0' }); [void]$stack.Children.Add($f) } }
    $bar.Child = $stack
    [System.Windows.Controls.DockPanel]::SetDock($bar, 'Bottom')
    [void]$dock.Children.Add($bar)
    [void]$dock.Children.Add($Scroll)
    $bar.Name = 'DialogFooter'
    $Dialog.Content = $dock
}

function New-GuiCard {
    # A rounded panel like the cards of the main window. Returns @{ Card; Panel }.
    $card = New-Object System.Windows.Controls.Border
    $card.Background = Get-Brush 'B.Surface'; $card.BorderBrush = Get-Brush 'B.Line'; $card.BorderThickness = '1'; $card.CornerRadius = '10'; $card.Padding = '16,14'
    $panel = New-Object System.Windows.Controls.StackPanel
    $card.Child = $panel
    return @{ Card = $card; Panel = $panel }
}

function Get-BannerPresetDate {
    # The date a preset button of the outgoing-mail notice stands for, as year-month-day
    # ('' for Now and None). -Base is the day counted from: today, or the first day.
    param([string]$Preset, [datetime]$Base = [datetime]::Today)
    $day = $null
    switch -Regex ($Preset) {
        '^Tomorrow$' { $day = $Base.AddDays(1) }
        '^NextMonday$' { $day = $Base.AddDays(((8 - [int]$Base.DayOfWeek) % 7)); if ($day -eq $Base) { $day = $Base.AddDays(7) } }
        '^Days(\d+)$' { $day = $Base.AddDays([int]$Matches[1]) }
        '^Months(\d+)$' { $day = $Base.AddMonths([int]$Matches[1]) }
    }
    if ($null -eq $day) { return '' }
    return ([datetime]$day).ToString('yyyy-MM-dd')
}

function Get-BannerColorChoice {
    # The colour chosen in the outgoing-mail notice window: a name, or what is typed for Custom.
    param($View)
    foreach ($k in @($View.Colors.Keys)) {
        if ($View.Colors[$k].IsChecked) { if ($k -eq 'Custom') { return ([string]$View.ColorBox.Text).Trim() } else { return [string]$k } }
    }
    return 'Green'
}

function Set-BannerColorChoice {
    # Ticks the colour in the window: a named one, or Custom with its code in the box.
    param($View, [string]$Color)
    $p = $null
    try { $p = Get-SmtpMigrationBannerPalette -Color $Color } catch { $p = Get-SmtpMigrationBannerPalette -Color 'Green' }
    if ($p.Name -eq 'Custom') { $View.ColorBox.Text = [string]$p.Accent }
    $View.Colors[[string]$p.Name].IsChecked = $true
}

function Update-BannerColorView {
    # Paints the preview in the chosen colour, shows the box for your own colour only when
    # Custom is chosen, and remembers the choice. Uses only what is in the view.
    param($View)
    $custom = [bool]$View.Colors['Custom'].IsChecked
    $View.ColorBox.Visibility = $(if ($custom) { 'Visible' } else { 'Collapsed' }); $View.ColorHint.Visibility = $View.ColorBox.Visibility
    $choice = Get-BannerColorChoice $View
    $p = $null
    try { $p = Get-SmtpMigrationBannerPalette -Color $choice }
    catch { $View.Problem.Text = [string]$_.Exception.Message; return }
    $brush = { param($hex) New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($hex)) }
    $View.SampleBorder.Background = (& $brush $p.Background)
    $View.SampleBorder.BorderBrush = (& $brush $p.Accent)
    $View.Sample.Foreground = (& $brush $p.Text)
    if ($custom) { $View.CustomDot.Fill = (& $brush $p.Accent) }
    $keep = $(if ($p.Name -eq 'Custom') { [string]$p.Accent } else { [string]$p.Name })
    if ([string]$script:AppSettings.BannerColor -ne $keep) {
        $script:AppSettings.BannerColor = $keep
        if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }
    }
}

function Show-BannerRule {
    # Create, change, remove or undo the notice that Exchange Online adds to mail sent to
    # outside recipients. Every change: look first, backup, typed word and a pop-up, re-check,
    # check afterwards, undo from the backup. -NoShow returns the window (window test).
    param([switch]$NoShow)
    $about = Get-AnnouncementDomains
    $d = New-DialogWindow -Title 'Notice on outgoing mail' -Width 980 -Height ([Math]::Max(560, [Math]::Min(720, [System.Windows.SystemParameters]::WorkArea.Height - 40)))
    $d.MinWidth = 760; $d.MinHeight = 520
    $layout = New-Object System.Windows.Controls.DockPanel
    $top = New-Object System.Windows.Controls.StackPanel
    [void]$top.Children.Add((New-GuiText -Value 'Notice on outgoing mail' -Size 19 -Weight 'SemiBold' -Space '0,0,0,4'))
    [void]$top.Children.Add((New-GuiText -Value 'Exchange Online can add a short notice to messages your people send to anyone outside the organization, saying that the address is new and should be updated in their contacts. It is one mail flow rule; nothing is changed until you confirm.' -Brush 'B.Muted' -Space '0,0,0,14'))

    $footer = New-Object System.Windows.Controls.DockPanel
    $footer.Margin = '0,14,0,0'
    [System.Windows.Controls.DockPanel]::SetDock($footer, 'Bottom')
    $buttons = New-Object System.Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'
    $close = New-DialogButton 'Close'
    $undo = New-DialogButton 'Undo the last change...'
    $remove = New-DialogButton 'Remove the notice...'
    $apply = New-DialogButton 'Add the notice...' -Primary
    foreach ($b in @($close, $undo, $remove, $apply)) { [void]$buttons.Children.Add($b) }
    $result = New-GuiText -Value '' -Brush 'B.Muted'
    $result.VerticalAlignment = 'Center'

    $body = New-Object System.Windows.Controls.Grid
    foreach ($w in @('6*', '16', '5*')) { $cd = New-Object System.Windows.Controls.ColumnDefinition; $cd.Width = $w; [void]$body.ColumnDefinitions.Add($cd) }
    $l = New-GuiCard; $r = New-GuiCard
    [System.Windows.Controls.Grid]::SetColumn($l.Card, 0); [System.Windows.Controls.Grid]::SetColumn($r.Card, 2)
    [void]$body.Children.Add($l.Card); [void]$body.Children.Add($r.Card)
    [void]$layout.Children.Add($body)
    $left = $l.Panel; $right = $r.Panel
    # On a low screen the choices scroll inside their card; the buttons stay in the footer.
    $leftScroll = New-Object System.Windows.Controls.ScrollViewer
    $leftScroll.VerticalScrollBarVisibility = 'Auto'; $leftScroll.HorizontalScrollBarVisibility = 'Disabled'
    $l.Card.Child = $null
    $leftScroll.Content = $left
    $l.Card.Child = $leftScroll

    [void]$left.Children.Add((New-GuiText -Value 'Whose mail gets the notice' -Weight 'SemiBold' -Space '0,0,0,6'))
    $whoRow = New-Object System.Windows.Controls.WrapPanel
    $whoDomain = New-GuiSegment -Text $(if ($about.NewDomain) { "Everyone sending from @$($about.NewDomain)" } else { 'Everyone sending from the new domain' }) -Group 'BannerWho' -Tag 'Domain' -On $true -Tip 'Every message sent from an address on the new domain to someone outside the organization'
    $whoGroup = New-GuiSegment -Text 'Members of one group' -Group 'BannerWho' -Tag 'Group' -Tip 'Only people in a group or distribution list, for example the people moved so far'
    [void]$whoRow.Children.Add($whoDomain); [void]$whoRow.Children.Add($whoGroup)
    [void]$left.Children.Add($whoRow)
    $groupLabel = New-GuiText -Value 'Email address of the group' -Brush 'B.Muted' -Space '0,8,0,4'
    $groupBox = New-Object System.Windows.Controls.TextBox
    [void]$left.Children.Add($groupLabel); [void]$left.Children.Add($groupBox)
    [void]$left.Children.Add((New-GuiText -Value 'Where in the message' -Weight 'SemiBold' -Space '0,12,0,6'))
    $whereRow = New-Object System.Windows.Controls.WrapPanel
    $atTop = New-GuiSegment -Text 'At the top' -Group 'BannerWhere' -Tag 'Top' -On $true
    $atBottom = New-GuiSegment -Text 'At the bottom' -Group 'BannerWhere' -Tag 'Bottom'
    [void]$whereRow.Children.Add($atTop); [void]$whereRow.Children.Add($atBottom)
    [void]$left.Children.Add($whereRow)
    [void]$left.Children.Add((New-GuiText -Value 'Colour' -Weight 'SemiBold' -Space '0,12,0,6'))
    # A named colour or your own; each choice shows its colour as a dot. Tag = @{ View } is
    # filled in below, so the handlers need nothing but their sender.
    $colorRow = New-Object System.Windows.Controls.WrapPanel
    $colorSegments = @{}
    $customDot = $null
    $colorNames = @(Get-SmtpMigrationBannerColors) + @([pscustomobject]@{ Name = 'Custom'; Accent = '#8a94a6' })
    foreach ($c in $colorNames) {
        $seg = New-GuiSegment -Text ([string]$c.Name) -Group 'BannerColor' -Tag ([string]$c.Name) -Tip $(if ($c.Name -eq 'Custom') { 'Your own colour, typed as a colour code such as #7a3fd1' } else { "A $(([string]$c.Name).ToLowerInvariant()) bar and a light $(([string]$c.Name).ToLowerInvariant()) background" })
        $seg.Margin = '0,0,6,6'
        $inner = New-Object System.Windows.Controls.StackPanel
        $inner.Orientation = 'Horizontal'
        $dot = New-Object System.Windows.Shapes.Ellipse
        $dot.Width = 10; $dot.Height = 10; $dot.Margin = '0,0,6,0'; $dot.VerticalAlignment = 'Center'
        $dot.Fill = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString([string]$c.Accent))
        $word = New-Object System.Windows.Controls.TextBlock
        $word.Text = [string]$c.Name; $word.VerticalAlignment = 'Center'
        [void]$inner.Children.Add($dot); [void]$inner.Children.Add($word)
        $seg.Content = $inner
        if ($c.Name -eq 'Custom') { $customDot = $dot }
        [void]$colorRow.Children.Add($seg)
        $colorSegments[[string]$c.Name] = $seg
    }
    [void]$left.Children.Add($colorRow)
    $colorLine = New-Object System.Windows.Controls.DockPanel
    $colorBox = New-Object System.Windows.Controls.TextBox
    $colorBox.Width = 112; $colorBox.Margin = '0,0,8,0'; $colorBox.MaxLength = 7; $colorBox.Text = '#7a3fd1'
    $colorBox.ToolTip = 'Your own colour as a colour code: # and six characters (0 to 9, a to f), for example #7a3fd1'
    [System.Windows.Controls.DockPanel]::SetDock($colorBox, 'Left'); [void]$colorLine.Children.Add($colorBox)
    $colorHint = New-GuiText -Value 'Colour code, for example #7a3fd1. It becomes the bar; the background is a light tint of it.' -Brush 'B.Muted'
    $colorHint.VerticalAlignment = 'Center'
    [void]$colorLine.Children.Add($colorHint)
    [void]$left.Children.Add($colorLine)
    [void]$left.Children.Add((New-GuiText -Value 'Wording' -Weight 'SemiBold' -Space '0,12,0,4'))
    $textBox = New-Object System.Windows.Controls.TextBox
    $textBox.TextWrapping = 'Wrap'; $textBox.AcceptsReturn = $false; $textBox.Height = 60; $textBox.VerticalContentAlignment = 'Top'; $textBox.VerticalScrollBarVisibility = 'Auto'
    $textBox.ToolTip = 'Leave empty for the wording shown in the preview'
    [void]$left.Children.Add($textBox)
    [void]$left.Children.Add((New-GuiText -Value 'Leave empty to use the wording in the preview.' -Brush 'B.Muted' -Space '0,4,0,0'))
    [void]$left.Children.Add((New-GuiText -Value 'From and until (optional)' -Weight 'SemiBold' -Space '0,12,0,4'))
    # Each date: a box (year-month-day, typing still works), the app's own calendar, and presets.
    $startBox = New-Object System.Windows.Controls.TextBox; $startBox.Width = 112; $startBox.Margin = '0,0,8,0'; $startBox.ToolTip = 'First day the notice is added, for example 2027-01-15. Empty: straight away.'
    $endBox = New-Object System.Windows.Controls.TextBox; $endBox.Width = 112; $endBox.Margin = '0,0,8,0'; $endBox.ToolTip = 'Day the notice stops, for example 2027-04-15. Empty: until you remove it.'
    $dateStates = @{}
    $presetButtons = New-Object System.Collections.ArrayList
    foreach ($part in @(
            @{ Key = 'Start'; Label = 'From'; Box = $startBox; From = $null; Presets = @(@('Now', 'Now'), @('Tomorrow', 'Tomorrow'), @('Next Monday', 'NextMonday'), @('In 1 week', 'Days7')) },
            @{ Key = 'End'; Label = 'Until'; Box = $endBox; From = $startBox; Presets = @(@('30 days', 'Days30'), @('60 days', 'Days60'), @('90 days', 'Days90'), @('6 months', 'Months6'), @('No end', 'None')) })) {
        $row = New-Object System.Windows.Controls.DockPanel
        $row.Margin = '0,0,0,4'
        $label = New-GuiText -Value ([string]$part.Label) -Brush 'B.Muted'
        $label.Width = 40; $label.VerticalAlignment = 'Center'
        [System.Windows.Controls.DockPanel]::SetDock($label, 'Left'); [void]$row.Children.Add($label)
        [System.Windows.Controls.DockPanel]::SetDock($part.Box, 'Left'); [void]$row.Children.Add($part.Box)
        $pick = New-Object System.Windows.Controls.Button
        $pick.Content = 'Calendar...'; $pick.HorizontalAlignment = 'Left'
        $pick.ToolTip = $(if ($part.Key -eq 'Start') { 'Choose the first day in a calendar' } else { 'Choose the last day in a calendar' })
        $dateState = @{ Date = $null; Box = $part.Box; PickButton = $pick; OnPick = { param($s) $s.Box.Text = ([datetime]$s.Date).ToString('yyyy-MM-dd') } }
        $pick.Tag = $dateState
        $pick.Add_Click({
                param($src, $e)
                $s = $src.Tag
                $typed = [datetime]::MinValue
                if ([datetime]::TryParse([string]$s.Box.Text, [ref]$typed)) { $s.Date = $typed.Date } else { $s.Date = $null }
                Open-NoticeCalendar $s
            })
        [void]$row.Children.Add($pick)
        [void]$left.Children.Add($row)
        $chips = New-Object System.Windows.Controls.WrapPanel
        $chips.Margin = '40,0,0,8'
        foreach ($preset in $part.Presets) {
            $b = New-Object System.Windows.Controls.Button
            $b.Content = [string]$preset[0]; $b.Style = $window.FindResource('Quiet'); $b.Margin = '0,0,6,4'
            $b.Tag = @{ Box = $part.Box; From = $part.From; Preset = [string]$preset[1] }
            $b.ToolTip = $(if ($part.Key -eq 'Start') { 'Sets the first day' } else { 'Sets the last day, counted from the first day (or from today)' })
            $b.Add_Click({
                    param($src, $e)
                    $t = $src.Tag
                    $base = [datetime]::Today
                    $typed = [datetime]::MinValue
                    if ($null -ne $t.From -and [datetime]::TryParse([string]$t.From.Text, [ref]$typed)) { $base = $typed.Date }
                    $t.Box.Text = Get-BannerPresetDate -Preset ([string]$t.Preset) -Base $base
                })
            [void]$chips.Children.Add($b)
            [void]$presetButtons.Add($b)
        }
        [void]$left.Children.Add($chips)
        [void]$left.Children.Add((New-NoticeCalendarPopup $dateState))
        $dateStates[[string]$part.Key] = $dateState
    }
    $dateHint = New-GuiText -Value 'Empty From: straight away. Empty Until: until you remove it. A date can also be typed, as 2027-01-15.' -Brush 'B.Muted' -Space '0,0,0,0'
    [void]$left.Children.Add($dateHint)

    [void]$right.Children.Add((New-GuiText -Value 'In Exchange Online now' -Weight 'SemiBold' -Space '0,0,0,4'))
    $status = New-GuiText -Value '' -Space '0,0,0,12'
    [void]$right.Children.Add($status)
    [void]$right.Children.Add((New-GuiText -Value 'Preview' -Weight 'SemiBold' -Space '0,0,0,6'))
    # The notice as readers see it: the same colours as in the message, light or dark.
    $sample = New-Object System.Windows.Controls.Border
    $sample.Background = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString('#e6f6f3'))
    $sample.BorderBrush = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString('#0f8a7a'))
    $sample.BorderThickness = '4,0,0,0'; $sample.Padding = '14,10'
    $sampleText = New-Object System.Windows.Controls.TextBlock
    $sampleText.TextWrapping = 'Wrap'; $sampleText.Foreground = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString('#14213d'))
    $sample.Child = $sampleText
    [void]$right.Children.Add($sample)
    $problem = New-GuiText -Value '' -Brush 'B.Red' -Space '0,8,0,0'
    [void]$right.Children.Add($problem)
    [void]$right.Children.Add((New-GuiText -Value 'Replies that already carry the notice are left alone, so it appears once in a conversation. Mail inside your organization never gets it. A new or changed rule can take a while to start working. A backup is saved before every change, and the last change can be undone here.' -Brush 'B.Muted' -Space '0,12,0,0'))

    $view = @{ Rule = $null; Connected = $false; Settings = $null; Busy = $false; Status = $status; Sample = $sampleText; Footer = $footer; Apply = $apply; Remove = $remove; Undo = $undo; Result = $result; Problem = $problem; WhoDomain = $whoDomain; WhoGroup = $whoGroup; GroupBox = $groupBox; AtTop = $atTop; AtBottom = $atBottom; TextBox = $textBox; StartBox = $startBox; EndBox = $endBox }
    $view.Dates = $dateStates; $view.Presets = $presetButtons
    $view.Colors = $colorSegments; $view.ColorBox = $colorBox; $view.ColorHint = $colorHint; $view.CustomDot = $customDot; $view.SampleBorder = $sample; $view.Shown = $false
    foreach ($c in @($colorSegments.Values) + @($colorBox)) { $c.Tag = @{ View = $view } }
    Set-BannerColorChoice $view ([string]$script:AppSettings.BannerColor)
    $d.Tag = $view
    $root = { $ui.OutputBox.Text.Trim() }
    $lastBackup = { @(Get-SmtpMigrationBannerBackups -Root (& $root) | Where-Object { -not $_.Undone }) | Select-Object -First 1 }
    $draw = {
        # Works the rule out from the fields (nothing is sent anywhere) and shows it.
        $groupOn = [bool]$whoGroup.IsChecked
        $groupLabel.Visibility = $(if ($groupOn) { 'Visible' } else { 'Collapsed' }); $groupBox.Visibility = $groupLabel.Visibility
        $view.Settings = $null; $problem.Text = ''
        try {
            $view.Settings = Get-SmtpMigrationBannerSettings -NewDomain $about.NewDomain -OldDomain $about.OldDomain -Scope $(if ($groupOn) { 'Group' } else { 'Domain' }) -Group $groupBox.Text `
                -Location $(if ($atBottom.IsChecked) { 'Bottom' } else { 'Top' }) -Text $textBox.Text -Start $startBox.Text.Trim() -End $endBox.Text.Trim() -Color (Get-BannerColorChoice $view)
            $b = Get-SmtpMigrationBannerHtml -NewDomain $about.NewDomain -OldDomain $about.OldDomain -Text $textBox.Text -Color (Get-BannerColorChoice $view)
            $sampleText.Inlines.Clear()
            $bold = New-Object System.Windows.Documents.Run ([string]$b.Marker); $bold.FontWeight = 'Bold'
            [void]$sampleText.Inlines.Add($bold); [void]$sampleText.Inlines.Add((New-Object System.Windows.Documents.LineBreak)); [void]$sampleText.Inlines.Add((New-Object System.Windows.Documents.Run ([string]$b.Text)))
        }
        catch { $problem.Text = [string]$_.Exception.Message -replace 'Cannot convert value .* to type "System.DateTime".*', 'That is not a date. Use year-month-day, for example 2027-01-15.' }
        Update-BannerColorView $view
        $rule = $view.Rule
        if (-not $view.Connected) { $status.Text = 'Not connected to Exchange Online. Connect in Step 1 (right-hand side), then open this window again.' }
        elseif ($null -eq $rule) { $status.Text = 'There is no notice yet.' }
        elseif (-not $rule.Ours) { $status.Text = 'A mail flow rule with this name exists that this app did not create. It is left alone: rename or remove it in the Exchange admin center first.' }
        else {
            $status.Text = "The notice is $(if ($rule.Enabled) { 'on' } else { 'switched off' }): $(if ($rule.Scope -eq 'Group') { "members of $($rule.Group)" } else { "everyone sending from @$($rule.Domain)" }), at the $($rule.Location.ToLowerInvariant()) of the message" +
                $(if ($null -ne $rule.Start) { ", from $(([datetime]$rule.Start).ToString('d MMMM yyyy'))" } else { '' }) + $(if ($null -ne $rule.End) { ", until $(([datetime]$rule.End).ToString('d MMMM yyyy'))" } else { '' }) + '.'
        }
        $mine = ($view.Connected -and ($null -eq $rule -or $rule.Ours))
        $apply.Content = $(if ($rule -and $rule.Ours) { 'Change the notice...' } else { 'Add the notice...' })
        $apply.IsEnabled = ($mine -and $null -ne $view.Settings -and -not $view.Busy)
        $remove.IsEnabled = ($view.Connected -and $null -ne $rule -and $rule.Ours -and -not $view.Busy)
        $undo.IsEnabled = ($view.Connected -and -not $view.Busy -and $null -ne (& $lastBackup))
    }
    $load = {
        # Reads the rule (no changes) and, the first time, fills the fields from it.
        param([switch]$Fill)
        $view.Connected = [bool](Get-SmtpMigrationConnection).CloudConnected
        $view.Rule = $null
        if ($view.Connected) { try { $view.Rule = Get-SmtpMigrationBannerRule } catch { $result.Text = "Could not read the rule: $($_.Exception.Message)" } }
        $rule = $view.Rule
        if ($Fill -and $rule -and $rule.Ours) {
            if ($rule.Scope -eq 'Group') { $whoGroup.IsChecked = $true; $groupBox.Text = [string]$rule.Group }
            if ($rule.Location -eq 'Bottom') { $atBottom.IsChecked = $true }
            if ($null -ne $rule.Start) { $startBox.Text = ([datetime]$rule.Start).ToString('yyyy-MM-dd') }
            if ($null -ne $rule.End) { $endBox.Text = ([datetime]$rule.End).ToString('yyyy-MM-dd') }
            Set-BannerColorChoice $view ([string]$rule.Color)
        }
        & $draw
    }
    # One change, start to finish: the typed word, the pop-up, then the write with its
    # re-check, and the outcome in the footer and the activity log.
    $change = {
        param([string]$What, [string]$Word, [string]$Explain, [string]$Button, [scriptblock]$Do)
        if (-not (Show-TypedConfirm -Title $What -Word $Word -ActionText $Button -Text $Explain)) { return }
        if (-not (Confirm-Action -Text "$Explain`n`nThis changes mail flow in Exchange Online$(if ($state.Demo) { ' (demo: nothing real is changed)' })." -Title "${What}?" -OkText $Button -Badge $(if ($state.Demo) { 'DEMO' } else { '' }) -Path (& $root) -PathLabel 'Backups are saved in' -Owner $d)) { return }
        $view.Busy = $true; & $draw
        try {
            $window.Cursor = [System.Windows.Input.Cursors]::Wait
            $done = & $Do $Word
            $result.Text = "$($done.Result.Substring(0, 1) + $done.Result.Substring(1).ToLowerInvariant())$(if (-not $done.Verified) { ', but Exchange Online does not show it yet: look again in a minute' })."
            Write-Log "Notice on outgoing mail: $($done.Result)$(if (-not $done.Verified) { ' (not verified yet)' }). Backup: $($done.BackupPath)"
        }
        catch { Show-Error "$What did not work. $($_.Exception.Message)" }
        finally { $window.Cursor = $null; $view.Busy = $false; & $load }
    }
    foreach ($c in @($whoDomain, $whoGroup, $atTop, $atBottom)) { $c.Add_Checked({ & $draw }) }
    foreach ($c in @($groupBox, $textBox, $startBox, $endBox)) { $c.Add_TextChanged({ & $draw }) }
    # The colour: with the window open the whole notice is worked out again; before that (and
    # in the window test) only the preview is painted.
    $view.Draw = $draw
    $onColor = { param($src, $e) $v = $src.Tag.View; if ($v.Shown) { & $v.Draw } else { Update-BannerColorView $v } }
    foreach ($c in @($colorSegments.Values)) { $c.Add_Checked($onColor) }
    $colorBox.Add_TextChanged($onColor)
    $close.Add_Click({ $d.Close() })
    $apply.Add_Click({
            if ($null -eq $view.Settings) { return }
            $settings = $view.Settings; $stamp = $(if ($view.Rule) { [string]$view.Rule.Stamp } else { '' })
            $isChange = [bool]$view.Rule
            $who = $(if (@($settings.FromMemberOf).Count) { "members of $(@($settings.FromMemberOf)[0])" } else { "everyone sending from @$(@($settings.SenderDomainIs)[0])" })
            & $change $(if ($isChange) { 'Change the notice' } else { 'Add the notice' }) 'APPLY' "Exchange Online will add the notice to mail that $who send(s) to people outside the organization. The rule as it is now is backed up first." $(if ($isChange) { 'Change the notice' } else { 'Add the notice' }) {
                param($word) Set-SmtpMigrationBannerRule -Settings $settings -Confirmation $word -BackupFolder (& $root) -ExpectedStamp $stamp
            }
        })
    $remove.Add_Click({
            if (-not $view.Rule) { return }
            $stamp = [string]$view.Rule.Stamp
            & $change 'Remove the notice' 'APPLY' 'The mail flow rule is removed, so no more messages get the notice. The rule is backed up first and can be put back with Undo.' 'Remove the notice' {
                param($word) Remove-SmtpMigrationBannerRule -Confirmation $word -BackupFolder (& $root) -ExpectedStamp $stamp
            }
        })
    $undo.Add_Click({
            $last = & $lastBackup
            if (-not $last) { return }
            $path = [string]$last.Path
            & $change 'Undo the last change' 'ROLLBACK' "This undoes the last change made here ($($last.Action.ToLowerInvariant()), $($last.Time.Replace('T', ' '))) and puts the rule back as it was before it." 'Undo the last change' {
                param($word) Restore-SmtpMigrationBannerRule -BackupPath $path -Confirmation $word
            }
        })
    Set-DialogFrame -Dialog $d -Top $top -Body $layout -Footer $buttons -FooterLeft $result
    & $load -Fill
    if ($NoShow) { return $d }
    $view.Shown = $true
    [void]$d.ShowDialog()
}

# -----------------------------------------------------------------------------
# A list of rows in its own window (Microsoft 365 comparison, servers found)
# -----------------------------------------------------------------------------

function Get-RecordText {
    # One row as "Label: value" lines, for the clipboard.
    param($Row)
    $lines = @()
    foreach ($p in $Row.PSObject.Properties) {
        $v = $p.Value
        if ($null -ne $v -and $v -is [System.Collections.IEnumerable] -and -not ($v -is [string])) { $v = @($v) -join '; ' }
        if ([string]$v -eq '') { continue }
        $label = [string](@(Get-SmtpMigrationReportColumnLabel -Columns @([string]$p.Name))[0])
        if (-not $label) { $label = [string]$p.Name }
        $lines += "${label}: $v"
    }
    return ($lines -join "`r`n")
}

function New-RecordCard {
    # One row of a list as a card: the name and status at the top, then every value that is
    # filled in with a plain-word label. Values can be selected, and Copy takes the whole card.
    # Nothing scrolls sideways: the values wrap.
    param($Row)
    $status = [string](Get-RowValue $Row 'Status')
    if (-not $status) { $status = [string](Get-RowValue $Row 'Result') }
    $brush = 'B.Muted'
    if (@('READY', 'OK', 'SUCCESS', 'RESTORED', 'PASS', 'RESTORE', 'SENT') -contains $status) { $brush = 'B.Green' }
    elseif (@('ERROR', 'FAILED', 'BLOCKED', 'NOT FOUND') -contains $status) { $brush = 'B.Red' }
    elseif (@('SKIP', 'WARN') -contains $status) { $brush = 'B.Amber' }
    $card = New-GuiCard
    $card.Card.Margin = '0,0,0,8'; $card.Card.Padding = '14,10'
    $head = New-Object System.Windows.Controls.DockPanel
    $copy = New-DialogButton 'Copy'
    $copy.Style = $window.FindResource('Quiet'); $copy.Margin = '8,0,0,0'
    $copy.ToolTip = 'Copy everything on this card'
    $copy.Tag = Get-RecordText $Row
    $copy.Add_Click({ param($src, $e) Copy-TextToClipboard ([string]$src.Tag) 'the row' })
    [System.Windows.Controls.DockPanel]::SetDock($copy, 'Right')
    [void]$head.Children.Add($copy)
    $said = [string](Get-RowValue $Row 'Result')
    if (-not $said -or $said -eq $status) { $said = Get-ReportStatusLabel $status }
    if ($said) {
        $badge = New-GuiText -Value $said -Brush $brush -Weight 'SemiBold'
        $badge.VerticalAlignment = 'Center'; $badge.Margin = '8,0,0,0'
        [System.Windows.Controls.DockPanel]::SetDock($badge, 'Right')
        [void]$head.Children.Add($badge)
    }
    $dot = New-Object System.Windows.Shapes.Ellipse
    $dot.Width = 8; $dot.Height = 8; $dot.Margin = '0,0,10,0'; $dot.VerticalAlignment = 'Center'; $dot.Fill = Get-Brush $brush
    [System.Windows.Controls.DockPanel]::SetDock($dot, 'Left')
    [void]$head.Children.Add($dot)
    $titleField = ''
    foreach ($f in @('Name', 'Server', 'InputIdentifier', 'To')) { if (-not $titleField -and [string](Get-RowValue $Row $f)) { $titleField = $f } }
    if (-not $titleField) { foreach ($p in $Row.PSObject.Properties) { if (-not $titleField -and [string]$p.Value -and @('Status', 'Result') -notcontains $p.Name) { $titleField = [string]$p.Name } } }
    $type = [string](Get-RowValue $Row 'Type')
    if (-not $type) { $type = [string](Get-RowValue $Row 'ObjectType') }
    $name = New-GuiText -Value ([string](Get-RowValue $Row $titleField)) -Weight 'SemiBold' -Size 14
    $name.VerticalAlignment = 'Center'; $name.TextTrimming = 'CharacterEllipsis'
    if ($type) {
        $typeText = New-GuiText -Value $type -Brush 'B.Muted' -Space '10,0,0,0'
        $typeText.VerticalAlignment = 'Center'
        [System.Windows.Controls.DockPanel]::SetDock($name, 'Left')
        [void]$head.Children.Add($name)
        [void]$head.Children.Add($typeText)
    }
    else { [void]$head.Children.Add($name) }
    [void]$card.Panel.Children.Add($head)

    $fields = New-Object System.Windows.Controls.WrapPanel
    $fields.Margin = '18,6,0,0'
    foreach ($p in $Row.PSObject.Properties) {
        if (@('Status', 'Result', 'Type', 'ObjectType', $titleField) -contains [string]$p.Name) { continue }
        $v = $p.Value
        if ($null -ne $v -and $v -is [System.Collections.IEnumerable] -and -not ($v -is [string])) { $v = @($v) -join '; ' }
        $v = [string]$v
        if ($v -eq '') { continue }
        $label = [string](@(Get-SmtpMigrationReportColumnLabel -Columns @([string]$p.Name))[0])
        if (-not $label) { $label = [string]$p.Name }
        $block = New-Object System.Windows.Controls.StackPanel
        $block.Margin = '0,0,22,6'; $block.MinWidth = 190; $block.MaxWidth = 860
        $lt = New-GuiText -Value $label -Brush 'B.Muted' -Size 11.5
        $lt.ToolTip = [string]$p.Name
        [void]$block.Children.Add($lt)
        $value = New-Object System.Windows.Controls.TextBox
        $value.Text = $v; $value.IsReadOnly = $true; $value.TextWrapping = 'Wrap'
        $value.BorderThickness = '0'; $value.Background = [System.Windows.Media.Brushes]::Transparent; $value.Padding = '0'; $value.MinHeight = 0
        $value.ToolTip = 'You can select this text, or use Copy'
        [void]$block.Children.Add($value)
        [void]$fields.Children.Add($block)
    }
    if ($fields.Children.Count) { [void]$card.Panel.Children.Add($fields) }
    $card.Card.Tag = @{ Copy = $copy }
    return $card.Card
}

function Update-RowsDialogList {
    # Draws the cards of a list window for one status ('' is every row). The rows that need
    # attention come first. Long lists show the first cards and say where the rest are.
    param($View, [string]$Status)
    $View.List.Children.Clear()
    $rows = @($View.Rows)
    if ($Status) { $rows = @($rows | Where-Object { [string](Get-RowValue $_ 'Status') -eq $Status }) }
    $order = @{ ERROR = 0; FAILED = 0; BLOCKED = 0; 'NOT FOUND' = 0; WARN = 1; SKIP = 1 }
    $sorted = @()
    foreach ($rank in 0, 1, 2) {
        foreach ($r in $rows) {
            $s = [string](Get-RowValue $r 'Status')
            $mine = $(if ($order.ContainsKey($s)) { $order[$s] } else { 2 })
            if ($mine -eq $rank) { $sorted += $r }
        }
    }
    $rows = $sorted
    $shown = 0
    foreach ($r in $rows) {
        if ($shown -ge $View.Limit) { break }
        $shown++
        [void]$View.List.Children.Add((New-RecordCard -Row $r))
    }
    if ($rows.Count -eq 0) { [void]$View.List.Children.Add((New-GuiText -Value 'No rows.' -Brush 'B.Muted')) }
    $View.Count.Text = $(if ($rows.Count -gt $shown) { "Showing the first $shown of $($rows.Count) row(s). 'Build a report...' and 'Copy all' have every row." } else { "$($rows.Count) row(s). Text on a card can be selected; Copy takes the whole card." })
}

function Show-RowsDialog {
    # A list of results as cards, with a count per status that also filters the list.
    # -NoShow returns the window without opening it (window test).
    param([string]$Heading, [string]$Intro, $Rows, [string]$ReportName, [switch]$NoShow)
    $d = New-DialogWindow -Title $Heading -Width 980 -Height 640
    $top = New-DialogHeading -Title $Heading -Intro $Intro
    if ($top.Children.Count -gt 1) { $top.Children[1].TextWrapping = 'Wrap' }
    $all = @($Rows | Where-Object { $null -ne $_ })
    $count = New-GuiText -Value '' -Brush 'B.Muted'
    $list = New-Object System.Windows.Controls.StackPanel
    $scroll = New-Object System.Windows.Controls.ScrollViewer
    $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
    $scroll.Content = $list
    $view = @{ Rows = $all; List = $list; Count = $count; Limit = 150; Filters = @() }

    # One choice per status, with its count: it is the summary and the filter.
    $counts = @{}
    foreach ($r in $all) { $s = [string](Get-RowValue $r 'Status'); if ($s) { if ($counts.ContainsKey($s)) { $counts[$s]++ } else { $counts[$s] = 1 } } }
    if ($counts.Count -gt 0) {
        $bar = New-Object System.Windows.Controls.StackPanel
        $bar.Orientation = 'Horizontal'; $bar.Margin = '0,8,0,0'
        $choices = @(@{ Text = "All: $($all.Count)"; Status = '' })
        foreach ($k in @($counts.Keys | Sort-Object)) { $choices += @{ Text = "$(Get-ReportStatusLabel $k): $($counts[$k])"; Status = [string]$k } }
        foreach ($c in $choices) {
            $seg = New-GuiSegment -Text $c.Text -Group 'RowsFilter' -Tag '' -On ($c.Status -eq '')
            $seg.Tag = @{ View = $view; Status = $c.Status }
            $seg.Add_Checked({ param($src, $e) Update-RowsDialogList -View $src.Tag.View -Status ([string]$src.Tag.Status) })
            [void]$bar.Children.Add($seg)
            $view.Filters += $seg
        }
        [void]$top.Children.Add($bar)
    }

    $buttons = New-Object System.Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'
    if ($ReportName) {
        $rep = New-DialogButton 'Build a report...'
        $rep.ToolTip = 'Save this list as a web page, PDF, Word, Excel or CSV file, with the columns you choose.'
        $rep.Tag = $ReportName
        $rep.Add_Click({ param($src, $e); Show-ReportBuilder -Preferred ([string]$src.Tag) })
        [void]$buttons.Children.Add($rep)
    }
    $copyAll = New-DialogButton 'Copy all'
    $copyAll.ToolTip = 'Copies every row as a table (paste into Excel or an email).'
    $copyAll.Tag = $view
    $copyAll.Add_Click({ param($src, $e) Copy-TextToClipboard (ConvertTo-TabText $src.Tag.Rows) 'every row' })
    [void]$buttons.Children.Add($copyAll)
    $close = New-DialogButton 'Close' -Primary
    $close.Tag = $d
    $close.Add_Click({ param($src, $e) $src.Tag.Close() })
    [void]$buttons.Children.Add($close)
    Set-DialogFrame -Dialog $d -Top $top -Body $scroll -Footer $buttons -FooterLeft $count
    Update-RowsDialogList -View $view -Status ''
    $d.Tag = $view
    if ($NoShow) { return $d }
    [void]$d.ShowDialog()
}

function Invoke-Reconciliation {
    # Compares the accounts of the current run in Active Directory with Exchange Online.
    $rows = $(if ($state.Results) { @($state.Results) } elseif ($state.Preflight) { @($state.Preflight.Plan | Where-Object { $_.Status -eq 'READY' }) } else { @() })
    if (@($rows).Count -eq 0) { Show-Message 'Run a check (or apply a run) first. The comparison covers the accounts of that run.'; return $null }
    $conn = Get-SmtpMigrationConnection
    if (-not $conn.CloudConnected) {
        Show-Message 'Connect to Exchange Online on the Connect page first. The comparison reads each account there.' -Icon 'Warning'
        return $null
    }
    Set-Status 'Comparing Active Directory with Microsoft 365...'
    $result = @(Get-SmtpMigrationReconciliation -Rows $rows -OnProgress $progressCallback)
    $state.Reconciliation = $result
    $ok = @($result | Where-Object { $_.Status -eq 'OK' }).Count
    $other = $result.Count - $ok
    if ($state.Paths) {
        try {
            $csv = Join-Path $state.Paths.Folder ('Microsoft365-Comparison-{0}.csv' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            $result | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8
            Write-Log "Microsoft 365 comparison saved: $csv"
        }
        catch { Write-Log "Could not save the comparison: $($_.Exception.Message)" }
    }
    Write-Log "Microsoft 365 comparison: $ok match, $other need attention."
    Set-Status "Comparison done: $ok match, $other need attention." 100
    return $result
}

# -----------------------------------------------------------------------------
# Entra Connect server detection
# -----------------------------------------------------------------------------

$script:KeepAwake = $false

function Set-KeepAwake {
    # Stops Windows from going to sleep while a long job (sending notices) runs. The screen may
    # still turn off. Always switched off again when the job ends.
    param([bool]$On)
    try {
        # ES_CONTINUOUS (0x80000000), with ES_SYSTEM_REQUIRED (0x1) while on.
        [void][SmtpMigrationUtility.Shell]::SetThreadExecutionState($(if ($On) { [uint32]2147483649 } else { [uint32]2147483648 }))
        $script:KeepAwake = $On
    }
    catch { Write-Log "Keep awake: $($_.Exception.Message)" }
}

function Invoke-SyncServerDetection {
    # Fills the sync server box. With several servers, the first is used and all are listed.
    $found = @(Find-SmtpMigrationSyncServer)
    $state.SyncServers = $found
    if ($found.Count -eq 0 -and (Test-SmtpMigrationCloudSync)) {
        Write-Log 'This forest uses Microsoft Entra Cloud Sync (its provisioning agent account was found). Cloud Sync syncs on its own every few minutes; there is no delta sync to run.'
        Set-Status 'Entra Cloud Sync found: it syncs on its own every few minutes, so there is nothing to run here.' 100
        return $found
    }
    if ($found.Count -eq 0) {
        Write-Log 'No Entra Connect server was found (no MSOL_ or AAD_ sync account names one, and the sync service is not on this computer).'
        Set-Status 'No Entra Connect server found. Type its name, or leave blank to wait for the next automatic sync.' 0
        return $found
    }
    foreach ($f in $found) { Write-Log "Entra Connect server found: $($f.Server) ($($f.Source))" }
    $ui.SyncServerBox.Text = [string]$found[0].Server
    if ($found.Count -eq 1) { Set-Status "Entra Connect server found: $($found[0].Server)." 100 }
    else { Set-Status "$($found.Count) Entra Connect servers found. The first is filled in; the list shows them all." 100 }
    return $found
}

# -----------------------------------------------------------------------------
# Confirmations: typed word (default) or tick box
# -----------------------------------------------------------------------------

$script:ConfirmPairs = @(
    @{ Box = 'ApplyConfirmBox'; Tick = 'ApplyTick'; Panel = 'ApplyTypedPanel'; Word = 'APPLY' },
    @{ Box = 'MbxConfirmBox'; Tick = 'MbxTick'; Panel = 'MbxTypedPanel'; Word = 'APPLY' },
    @{ Box = 'ApproveConfirmBox'; Tick = 'ApproveTick'; Panel = 'ApproveTypedPanel'; Word = 'APPROVE' },
    @{ Box = 'RollbackConfirmBox'; Tick = 'RollbackTick'; Panel = 'RollbackTypedPanel'; Word = 'ROLLBACK' }
)

function Test-TickConfirm { return ([string]$script:AppSettings.ConfirmStyle -eq 'Tick') }

function Set-ConfirmStyle {
    # Shows either the "type the word" boxes or the tick boxes. The engine still receives the
    # exact word either way, and every change still asks once more in a pop-up.
    param([ValidateSet('Typed', 'Tick')][string]$Style)
    $tick = ($Style -eq 'Tick')
    foreach ($p in $script:ConfirmPairs) {
        $ui[$p.Box].Text = ''
        $ui[$p.Tick].IsChecked = $false
        $ui[$p.Panel].Visibility = $(if ($tick) { 'Collapsed' } else { 'Visible' })
        $ui[$p.Tick].Visibility = $(if ($tick) { 'Visible' } else { 'Collapsed' })
        $ui[$p.Tick].IsEnabled = [bool]$ui[$p.Box].IsEnabled
    }
}

function Initialize-ConfirmTicks {
    foreach ($p in $script:ConfirmPairs) {
        $tickBox = $ui[$p.Tick]
        $tickBox.Tag = $p
        $tickBox.Add_Click({
                param($src, $e)
                $pair = $src.Tag
                $ui[$pair.Box].Text = $(if ($src.IsChecked) { [string]$pair.Word } else { '' })
            })
        $wordBox = $ui[$p.Box]
        $wordBox.Tag = $p
        # When the app clears the word (after a run, or when the list changes), the tick clears too.
        $wordBox.Add_TextChanged({
                param($src, $e)
                $pair = $src.Tag
                if ($src.Text -cne [string]$pair.Word -and $ui[$pair.Tick].IsChecked) { $ui[$pair.Tick].IsChecked = $false }
            })
        $wordBox.Add_IsEnabledChanged({
                param($src, $e)
                $pair = $src.Tag
                $ui[$pair.Tick].IsEnabled = [bool]$src.IsEnabled
                # Not while work is running: starting the work disables the box, and clearing the
                # tick then would throw away the confirmation that was just given (the 1.1.2 fault).
                if (-not $state.Busy -and -not $src.IsEnabled -and $ui[$pair.Tick].IsChecked) { $ui[$pair.Tick].IsChecked = $false; $src.Text = '' }
            })
    }
}

# -----------------------------------------------------------------------------
# User notice: the date, contact and organization that go into every notice
# -----------------------------------------------------------------------------

function Get-NoticeOptionsDate {
    # The "when" wording from the chosen date, time and extra words in the notice window.
    param($St)
    $when = $null; $withTime = $false
    if ($null -ne $St.Date) {
        $when = ([datetime]$St.Date).Date
        if ($null -ne $St.Time) { $when = $when.Add([TimeSpan]$St.Time); $withTime = $true }
    }
    return (Format-SmtpMigrationNoticeDate -Date $when -IncludeTime:$withTime -Note $St.NoteBox.Text)
}

function Update-NoticeOptionsView {
    # Redraws the "when" line and the preview of the notice window.
    param($St)
    $text = Get-NoticeOptionsDate $St
    if ($text) { $St.WhenText.Text = "The notice will say: on $text" }
    elseif ($null -ne $St.Time) { $St.WhenText.Text = 'Choose a date as well, or the time is left out. The notice will say: soon' }
    else { $St.WhenText.Text = 'No date chosen. The notice will say: soon' }
    if ($St.Announcement) {
        $n = Get-SmtpMigrationAnnouncementText -OldDomain $St.Announcement.OldDomain -NewDomain $St.Announcement.NewDomain -ChangeDate $text -Organization $St.OrgBox.Text.Trim() -Contact $St.ContactBox.Text.Trim() -SignIn $St.Announcement.SignIn -PersonalNoticeFollows:([bool]$St.PersonalBox.IsChecked)
        $n | Add-Member -NotePropertyName To -NotePropertyValue 'everyone you choose in the next step'
    }
    else { $n = Get-SmtpMigrationUserNoticeText -Person $St.Sample -ChangeDate $text -Organization $St.OrgBox.Text.Trim() -Contact $St.ContactBox.Text.Trim() }
    $St.Html = [string]$n.Html
    # The preview has no message to take the logo from, so it gets the picture itself.
    if ($n.Logo) { $St.Html = $St.Html.Replace("cid:$($n.Logo.ContentId)", [string]$n.Logo.DataUri) }
    $St.PlainBox.Text = "To: $($n.To)`r`nSubject: $($n.Subject)`r`n`r`n$($n.Body)"
    $St.SubjectText.Text = "To: $($n.To)     Subject: $($n.Subject)"
    # The designed preview is redrawn a moment after the last keystroke, not on every one.
    if ($St.Browser) { $St.Timer.Stop(); $St.Timer.Start() }
}

function Set-NoticeOptionsDate {
    # Sets the date (and optionally an exact time) from a quick button or the calendar.
    param($St, $Date, $Time, [switch]$KeepTime)
    $St.Busy = $true
    try {
        $St.Date = $Date
        if ($null -ne $Date) { $St.Month = (Get-Date -Year ([datetime]$Date).Year -Month ([datetime]$Date).Month -Day 1).Date }
        if (-not $KeepTime) {
            if ($St.CustomTime) { $St.TimeBox.Items.Remove($St.CustomTime); $St.CustomTime = $null }
            if ($null -ne $Time) {
                $item = New-Object System.Windows.Controls.ComboBoxItem
                $item.Content = ([datetime]::Today.Add([TimeSpan]$Time)).ToString('t') + ' (now)'
                $item.Tag = [TimeSpan]$Time
                $St.TimeBox.Items.Insert(1, $item)
                $St.CustomTime = $item
                $St.TimeBox.SelectedItem = $item
            }
            else { $St.TimeBox.SelectedIndex = 0 }
            $St.Time = $Time
        }
    }
    finally { $St.Busy = $false }
    $St.Popup.IsOpen = $false
    Update-NoticeCalendar $St
    Update-NoticeOptionsView $St
}

function Select-NoticeCalendarDay {
    # A day was picked in a pop-up calendar: the date of the change, or (for the calendar whose
    # state has a Parent) the date until which the old address keeps working.
    param($St, $Date)
    if ($St.ContainsKey('OnPick')) {
        # A calendar of another window: it says itself what a picked day does.
        $St.Date = $Date
        $St.Popup.IsOpen = $false
        Update-NoticeCalendar $St
        & $St.OnPick $St
        return
    }
    if ($St.ContainsKey('Parent')) {
        $St.Date = $Date
        $St.Popup.IsOpen = $false
        Update-NoticeCalendar $St
        Update-NoticeOldAddress $St.Parent
        return
    }
    Set-NoticeOptionsDate -St $St -Date $Date -KeepTime
}

function Open-NoticeCalendar {
    # Opens a pop-up calendar on the month of its date (a click right after it closed is the
    # click that closed it, and is ignored).
    param($St)
    if (([DateTime]::UtcNow - [DateTime]$St.PopupClosed).TotalMilliseconds -lt 250) { return }
    if ($null -ne $St.Date) { $St.Month = (Get-Date -Year ([datetime]$St.Date).Year -Month ([datetime]$St.Date).Month -Day 1).Date }
    Update-NoticeCalendar $St
    $St.Popup.IsOpen = $true
    $St.PopupOpens = [int]$St.PopupOpens + 1
}

# What the notice says about the old address, kept while the app is open.
$script:NoticeOldAddress = @{ Mode = 'None'; Count = '3'; Unit = 'Months'; Until = $null }

function Update-NoticeOldAddress {
    # Reads the "old address" choice of the notice window, shows only the fields it needs, and
    # hands the sentence to the module so every notice and the announcement use it.
    param($St)
    $mode = [string]$St.OldPick.SelectedItem.Tag
    $unit = [string]$St.OldUnit.SelectedItem.Tag
    $forVisible = $(if ($mode -eq 'For') { 'Visible' } else { 'Collapsed' })
    $St.OldCount.Visibility = $forVisible; $St.OldUnit.Visibility = $forVisible
    $St.OldUntilButton.Visibility = $(if ($mode -eq 'Until') { 'Visible' } else { 'Collapsed' })
    $count = 0
    [void][int]::TryParse(([string]$St.OldCount.Text).Trim(), [ref]$count)
    $until = $St.Until.Date
    $St.OldUntilButton.Content = $(if ($null -ne $until) { ([datetime]$until).ToString('d MMMM yyyy') + '...' } else { 'Choose the date...' })
    $text = Format-SmtpMigrationOldAddressNote -Mode $mode -Until $until -Count $count -Unit $unit
    Set-SmtpMigrationNoticeOldAddressNote -Text $text
    $hint = ''
    if ($mode -eq 'Until' -and -not $text) { $hint = 'Choose the date; until then the general wording is used.' }
    elseif ($mode -eq 'For' -and -not $text) { $hint = 'Type a number; until then the general wording is used.' }
    elseif ($mode -ne 'None') { $hint = 'Wording only: the old address works for as long as the old domain and the alias stay in place.' }
    $St.OldHint.Text = $hint
    $St.OldHint.Visibility = $(if ($hint) { 'Visible' } else { 'Collapsed' })
    $script:NoticeOldAddress = @{ Mode = $mode; Count = [string]$St.OldCount.Text; Unit = $unit; Until = $until }
    if (-not $St.Busy) { Update-NoticeOptionsView $St }
}

function Update-NoticeCalendar {
    # Draws the month shown in the pop-up calendar: the chosen day filled in, today outlined,
    # days of the months before and after in grey.
    param($St)
    $first = [datetime]$St.Month
    $St.MonthText.Text = $first.ToString('MMMM yyyy')
    $firstDay = [int][System.Globalization.CultureInfo]::CurrentCulture.DateTimeFormat.FirstDayOfWeek
    $start = $first.AddDays( - (([int]$first.DayOfWeek - $firstDay + 7) % 7))
    for ($i = 0; $i -lt 42; $i++) {
        $day = $start.AddDays($i)
        $b = $St.DayButtons[$i]
        $b.Content = [string]$day.Day
        $b.Tag = @{ St = $St; Date = $day }
        $picked = ($null -ne $St.Date -and ([datetime]$St.Date).Date -eq $day)
        $isToday = ($day -eq [datetime]::Today)
        foreach ($property in @([System.Windows.FrameworkElement]::StyleProperty, [System.Windows.Controls.Control]::BorderThicknessProperty, [System.Windows.Controls.Control]::BorderBrushProperty)) { $b.ClearValue($property) }
        if ($picked) { $b.Style = $window.Resources['Primary'] }
        elseif ($isToday) { $b.BorderBrush = Get-Brush 'B.Accent'; $b.BorderThickness = New-Object System.Windows.Thickness 2 }
        $b.Opacity = $(if ($day.Month -eq $first.Month) { 1.0 } else { 0.4 })
        $b.FontWeight = $(if ($isToday) { 'Bold' } else { 'Normal' })
        $b.ToolTip = $(if ($isToday) { 'Today' } else { $day.ToString('D') })
    }
}

function New-NoticeCalendarPopup {
    # A large calendar that opens under the "Calendar..." button, in the app's colours, and
    # closes when a day is picked. Everything it needs later sits in $St and the buttons' Tags.
    param($St)
    $St.Month = (Get-Date -Day 1).Date
    $pop = New-Object System.Windows.Controls.Primitives.Popup
    $pop.PlacementTarget = $St.PickButton
    $pop.Placement = 'Bottom'
    $pop.VerticalOffset = 6
    $pop.StaysOpen = $false
    $pop.AllowsTransparency = $true
    $pop.Tag = $St
    $frame = New-Object System.Windows.Controls.Border
    $frame.Background = Get-Brush 'B.Surface'
    $frame.BorderBrush = Get-Brush 'B.Line'
    $frame.BorderThickness = '1'; $frame.CornerRadius = '10'; $frame.Padding = '14'; $frame.Margin = '0,0,12,12'
    $shadow = New-Object System.Windows.Media.Effects.DropShadowEffect
    $shadow.BlurRadius = 16; $shadow.ShadowDepth = 3; $shadow.Opacity = 0.35
    $frame.Effect = $shadow
    $panel = New-Object System.Windows.Controls.StackPanel
    $panel.Width = 364
    $head = New-Object System.Windows.Controls.DockPanel
    $head.Margin = '0,0,0,8'
    $mkNav = { param($Text, $Tip, $Dock) $b = New-Object System.Windows.Controls.Button; $b.Content = $Text; $b.ToolTip = $Tip; $b.Width = 44; $b.Height = 38; $b.Padding = '0'; $b.Margin = '0'; $b.FontSize = 16; $b.Tag = $St; [System.Windows.Controls.DockPanel]::SetDock($b, $Dock); $b }
    $prev = & $mkNav '<' 'Previous month' 'Left'
    $next = & $mkNav '>' 'Next month' 'Right'
    $St.MonthText = New-GuiText -Value '' -Size 17 -Weight 'SemiBold'
    $St.MonthText.HorizontalAlignment = 'Center'; $St.MonthText.VerticalAlignment = 'Center'
    [void]$head.Children.Add($prev); [void]$head.Children.Add($next); [void]$head.Children.Add($St.MonthText)
    [void]$panel.Children.Add($head)
    $days = New-Object System.Windows.Controls.Primitives.UniformGrid
    $days.Columns = 7
    $format = [System.Globalization.CultureInfo]::CurrentCulture.DateTimeFormat
    for ($i = 0; $i -lt 7; $i++) {
        $name = New-GuiText -Value ([string]$format.AbbreviatedDayNames[([int]$format.FirstDayOfWeek + $i) % 7]) -Brush 'B.Muted' -Size 12 -Weight 'SemiBold' -Space '0,0,0,4'
        $name.TextAlignment = 'Center'
        [void]$days.Children.Add($name)
    }
    $St.DayButtons = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt 42; $i++) {
        $b = New-Object System.Windows.Controls.Button
        $b.Height = 44; $b.Margin = '2'; $b.Padding = '0'; $b.MinHeight = 0; $b.FontSize = 15
        $b.Add_Click({ param($src, $e) Select-NoticeCalendarDay -St $src.Tag.St -Date $src.Tag.Date })
        [void]$St.DayButtons.Add($b)
        [void]$days.Children.Add($b)
    }
    [void]$panel.Children.Add($days)
    $foot = New-Object System.Windows.Controls.DockPanel
    $foot.Margin = '0,10,0,0'
    $today = New-Object System.Windows.Controls.Button
    $today.Content = 'Today'; $today.Tag = $St; $today.HorizontalAlignment = 'Left'
    $today.Add_Click({ param($src, $e) Select-NoticeCalendarDay -St $src.Tag -Date ([datetime]::Today) })
    [void]$foot.Children.Add($today)
    [void]$panel.Children.Add($foot)
    $frame.Child = $panel
    $pop.Child = $frame
    $prev.Add_Click({ param($src, $e) $src.Tag.Month = ([datetime]$src.Tag.Month).AddMonths(-1); Update-NoticeCalendar $src.Tag })
    $next.Add_Click({ param($src, $e) $src.Tag.Month = ([datetime]$src.Tag.Month).AddMonths(1); Update-NoticeCalendar $src.Tag })
    # A click on the button while the calendar is open closes it (the click outside does that);
    # remembering when it closed stops the same click from opening it again.
    $pop.Add_Closed({ param($src, $e) $src.Tag.PopupClosed = [DateTime]::UtcNow })
    $St.Popup = $pop
    $St.PopupClosed = [DateTime]::MinValue
    $St.PopupOpens = 0
    Update-NoticeCalendar $St
    return $pop
}

function Set-NoticeLogoView {
    # Shows the chosen logo (or that there is none) in the notice window.
    param($St)
    $logo = Get-SmtpMigrationNoticeLogo
    $St.LogoRemove.IsEnabled = [bool]$logo
    $St.LogoImage.Source = $null
    if ($logo) {
        try {
            $bmp = New-Object System.Windows.Media.Imaging.BitmapImage
            $bmp.BeginInit(); $bmp.CacheOption = 'OnLoad'; $bmp.StreamSource = (New-Object System.IO.MemoryStream(, [Convert]::FromBase64String([string]$logo.Base64))); $bmp.EndInit()
            $St.LogoImage.Source = $bmp
        }
        catch { }
        $St.LogoText.Text = "Shown at the top of every notice, $($logo.Width) x $($logo.Height)."
    }
    else { $St.LogoText.Text = 'None. Optional: a PNG or JPG, shown at the top of every notice.' }
    $St.LogoFrame.Visibility = $(if ($logo) { 'Visible' } else { 'Collapsed' })
}

function Set-NoticeLogo {
    # Takes a picture as the logo of the notice (it is copied, made small enough for email and
    # remembered), or removes the logo when no path is given. Returns $true when it worked.
    param([string]$Path)
    $kept = Join-Path $DataRoot 'notice-logo.png'
    try {
        if ($Path) {
            [void](ConvertTo-SmtpMigrationNoticeLogo -Path $Path -OutFile $kept)
            Set-SmtpMigrationNoticeLogo -Path $kept
            $script:AppSettings.NoticeLogo = $kept
        }
        else {
            Set-SmtpMigrationNoticeLogo
            $script:AppSettings.NoticeLogo = ''
        }
        if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }
        return $true
    }
    catch { Show-Error "The logo could not be used. $($_.Exception.Message)"; return $false }
}

function Restore-NoticeLogo {
    # At startup: the logo remembered from last time, if its file is still there.
    $kept = [string]$script:AppSettings.NoticeLogo
    if (-not $kept -or -not (Test-Path -LiteralPath $kept)) { return }
    try { Set-SmtpMigrationNoticeLogo -Path $kept } catch { Write-Log "Notice logo: $($_.Exception.Message)" }
}

function Show-NoticeOptions {
    # Returns @{ ChangeDate; Contact; Organization } or $null when cancelled.
    # $Rows (the plan or the results) gives the first person for the live preview.
    # -NoShow returns the window without opening it (window test). Every control carries the
    # window's state in its Tag, so the handlers also work after this function has returned.
    # -Announcement @{ OldDomain; NewDomain; SignIn } turns it into the window for the general
    # announcement: the same fields, one message for everyone instead of one per person.
    param($Rows, [hashtable]$Announcement, [switch]$NoShow)
    $st = @{ Date = $null; Time = $null; CustomTime = $null; Busy = $false; Html = ''; Browser = $null; Timer = $null; BrowserFrame = $null; Announcement = $Announcement }
    $st.Sample = @(Get-SmtpMigrationUserNoticeList -Rows @($Rows)) | Select-Object -First 1
    # The preview takes whatever height is left, so the window never needs to scroll.
    $d = New-DialogWindow -Title $(if ($Announcement) { 'Announcement' } else { 'User notice' }) -Width 1200 -Height ([Math]::Max(520, [Math]::Min(880, [System.Windows.SystemParameters]::WorkArea.Height - 40)))
    $d.Tag = $st
    # Two columns, as in Build a report: what you fill in on the left, the message on the right.
    $root = New-Object System.Windows.Controls.StackPanel
    $previewDock = New-Object System.Windows.Controls.DockPanel
    if ($Announcement) {
        [void]$root.Children.Add((New-GuiText -Value 'Announcement' -Size 19 -Weight 'SemiBold' -Space '0,0,0,4'))
        [void]$root.Children.Add((New-GuiText -Value "One general message for anyone or everyone: addresses that end in @$($Announcement.OldDomain) will end in @$($Announcement.NewDomain). You choose who gets it in the next step." -Brush 'B.Muted' -Space '0,0,0,12'))
    }
    else {
        [void]$root.Children.Add((New-GuiText -Value 'User notice' -Size 19 -Weight 'SemiBold' -Space '0,0,0,4'))
        [void]$root.Children.Add((New-GuiText -Value "Each person's name, old and new address and sign-in change are filled in from the check. Add the details below; leave any blank to keep the wording general." -Brush 'B.Muted' -Space '0,0,0,12'))
    }

    # When: quick buttons, a calendar, a time and optional extra words.
    [void]$root.Children.Add((New-GuiText -Value 'When the change happens' -Space '0,0,0,4'))
    $quick = New-Object System.Windows.Controls.WrapPanel
    $names = @(@('TodayButton', 'Today', 'The change happens today'), @('TomorrowButton', 'Tomorrow', 'The change happens tomorrow'), @('NowButton', 'Now', 'Today, at the current time'), @('PickButton', 'Calendar...', 'Choose any date from a calendar'), @('ClearButton', 'Clear', 'No date: the notice says "soon"'))
    foreach ($n in $names) {
        $b = New-Object System.Windows.Controls.Button
        $b.Content = $n[1]; $b.ToolTip = $n[2]; $b.Margin = '0,0,8,6'; $b.Tag = $st
        $st[$n[0]] = $b
        [void]$quick.Children.Add($b)
    }
    $timeLabel = New-GuiText -Value 'Time' -Brush 'B.Muted' -Space '8,0,6,6'
    $timeLabel.VerticalAlignment = 'Center'
    [void]$quick.Children.Add($timeLabel)
    $timeBox = New-Object System.Windows.Controls.ComboBox
    $timeBox.Width = 130; $timeBox.Margin = '0,0,0,6'; $timeBox.Tag = $st; $timeBox.MaxDropDownHeight = 260
    $timeBox.ToolTip = 'Optional: the time of day the change happens'
    $none = New-Object System.Windows.Controls.ComboBoxItem; $none.Content = 'No time'
    [void]$timeBox.Items.Add($none)
    for ($m = 0; $m -lt 1440; $m += 30) {
        $item = New-Object System.Windows.Controls.ComboBoxItem
        $item.Content = [datetime]::Today.AddMinutes($m).ToString('t')
        $item.Tag = [TimeSpan]::FromMinutes($m)
        [void]$timeBox.Items.Add($item)
    }
    $timeBox.SelectedIndex = 0
    $st.TimeBox = $timeBox
    [void]$quick.Children.Add($timeBox)
    [void]$root.Children.Add($quick)
    # The calendar opens over the window, so nothing below moves.
    [void]$root.Children.Add((New-NoticeCalendarPopup $st))
    [void]$root.Children.Add((New-GuiText -Value 'Extra words about the time (optional, for example: after 6 pm, or: over the weekend)' -Brush 'B.Muted' -Space '0,2,0,4'))
    $noteBox = New-Object System.Windows.Controls.TextBox
    $noteBox.Tag = $st; $st.NoteBox = $noteBox
    [void]$root.Children.Add($noteBox)
    $st.WhenText = New-GuiText -Value '' -Weight 'SemiBold' -Space '0,6,0,0'
    [void]$root.Children.Add($st.WhenText)

    [void]$root.Children.Add((New-GuiText -Value 'Who to contact with questions' -Space '0,12,0,4'))
    $contactBox = New-Object System.Windows.Controls.TextBox
    $contactBox.Text = [string]$script:AppSettings.NoticeContact
    $contactBox.Tag = $st; $st.ContactBox = $contactBox
    $contactBox.ToolTip = 'For example: the help desk at helpdesk@example.com or 555-0100'
    [void]$root.Children.Add($contactBox)
    [void]$root.Children.Add((New-GuiText -Value 'Organization name (heads and signs the notice)' -Space '0,10,0,4'))
    $orgBox = New-Object System.Windows.Controls.TextBox
    $orgBox.Text = [string]$script:AppSettings.ReportOrganization
    $orgBox.Tag = $st; $st.OrgBox = $orgBox
    [void]$root.Children.Add($orgBox)

    # The old address: general wording, or how long it keeps working.
    [void]$root.Children.Add((New-GuiText -Value 'What it says about the old address' -Space '0,10,0,4'))
    $oldRow = New-Object System.Windows.Controls.WrapPanel
    $oldPick = New-Object System.Windows.Controls.ComboBox
    $oldPick.Width = 300; $oldPick.Margin = '0,0,8,0'; $oldPick.Tag = $st
    $oldPick.ToolTip = 'The sentence about the old address in every notice and in the announcement'
    foreach ($o in @(@('None', 'Mail to it still arrives (general wording)'), @('Always', 'It keeps working, with no end date'), @('Until', 'It keeps working until a date'), @('For', 'It keeps working for a time after the change'))) {
        $item = New-Object System.Windows.Controls.ComboBoxItem; $item.Tag = $o[0]; $item.Content = $o[1]
        [void]$oldPick.Items.Add($item)
    }
    $oldCount = New-Object System.Windows.Controls.TextBox
    $oldCount.Width = 52; $oldCount.Margin = '0,0,6,0'; $oldCount.Tag = $st; $oldCount.ToolTip = 'How many days, weeks or months'
    $oldUnit = New-Object System.Windows.Controls.ComboBox
    $oldUnit.Width = 104; $oldUnit.Tag = $st
    foreach ($u in @('Days', 'Weeks', 'Months')) { $item = New-Object System.Windows.Controls.ComboBoxItem; $item.Tag = $u; $item.Content = $u.ToLowerInvariant(); [void]$oldUnit.Items.Add($item) }
    $oldUntilButton = New-Object System.Windows.Controls.Button
    $oldUntilButton.Content = 'Choose the date...'; $oldUntilButton.ToolTip = 'The last day the old address works'
    $until = @{ Parent = $st; Date = $script:NoticeOldAddress.Until; PickButton = $oldUntilButton }
    $oldUntilButton.Tag = $until
    $st.OldPick = $oldPick; $st.OldCount = $oldCount; $st.OldUnit = $oldUnit; $st.OldUntilButton = $oldUntilButton; $st.Until = $until
    foreach ($c in @($oldPick, $oldCount, $oldUnit, $oldUntilButton)) { [void]$oldRow.Children.Add($c) }
    [void]$root.Children.Add($oldRow)
    [void]$root.Children.Add((New-NoticeCalendarPopup $until))
    $st.OldHint = New-GuiText -Value '' -Brush 'B.Muted' -Space '0,4,0,0'
    [void]$root.Children.Add($st.OldHint)
    Set-ComboByTag $oldPick ([string]$script:NoticeOldAddress.Mode)
    if ($oldPick.SelectedIndex -lt 0) { $oldPick.SelectedIndex = 0 }
    Set-ComboByTag $oldUnit ([string]$script:NoticeOldAddress.Unit)
    if ($oldUnit.SelectedIndex -lt 0) { $oldUnit.SelectedIndex = 2 }
    $oldCount.Text = [string]$script:NoticeOldAddress.Count

    if ($Announcement) {
        $personal = New-Object System.Windows.Controls.CheckBox
        $personal.Content = 'Say that everyone whose address changes also gets their own message'
        $personal.IsChecked = $true; $personal.Margin = '0,10,0,0'; $personal.Tag = $st
        $st.PersonalBox = $personal
        [void]$root.Children.Add($personal)
        $personal.Add_Click({ param($src, $e) Update-NoticeOptionsView $src.Tag })
    }

    # Logo: optional, shown at the top of the email and carried inside it.
    [void]$root.Children.Add((New-GuiText -Value 'Logo' -Space '0,10,0,4'))
    $logoRow = New-Object System.Windows.Controls.WrapPanel
    $logoPick = New-Object System.Windows.Controls.Button
    $logoPick.Content = 'Choose a logo...'; $logoPick.Margin = '0,0,8,0'; $logoPick.Tag = $st
    $logoPick.ToolTip = 'A PNG or JPG picture. It is made small enough for email and remembered for next time.'
    $logoRemove = New-Object System.Windows.Controls.Button
    $logoRemove.Content = 'Remove'; $logoRemove.Margin = '0,0,12,0'; $logoRemove.Tag = $st
    $logoFrame = New-Object System.Windows.Controls.Border
    $logoFrame.Background = [System.Windows.Media.Brushes]::White
    $logoFrame.BorderBrush = Get-Brush 'B.Line'; $logoFrame.BorderThickness = '1'; $logoFrame.CornerRadius = '4'; $logoFrame.Padding = '6,3'; $logoFrame.Margin = '0,0,12,0'
    $logoImage = New-Object System.Windows.Controls.Image
    $logoImage.MaxHeight = 30; $logoImage.MaxWidth = 120; $logoImage.Stretch = 'Uniform'
    $logoFrame.Child = $logoImage
    $logoText = New-GuiText -Value '' -Brush 'B.Muted'
    $logoText.VerticalAlignment = 'Center'
    $st.LogoPick = $logoPick; $st.LogoRemove = $logoRemove; $st.LogoImage = $logoImage; $st.LogoFrame = $logoFrame; $st.LogoText = $logoText
    foreach ($c in @($logoPick, $logoRemove, $logoFrame, $logoText)) { [void]$logoRow.Children.Add($c) }
    [void]$root.Children.Add($logoRow)
    Set-NoticeLogoView $st

    # Preview: the designed email as people will see it, and the plain-text version.
    $head = New-Object System.Windows.Controls.DockPanel
    $head.Margin = '0,14,0,4'
    $plainToggle = New-Object System.Windows.Controls.CheckBox
    $plainToggle.Content = 'Show the plain-text version'; $plainToggle.Tag = $st; $plainToggle.VerticalAlignment = 'Center'
    [System.Windows.Controls.DockPanel]::SetDock($plainToggle, 'Right')
    $st.PlainToggle = $plainToggle
    [void]$head.Children.Add($plainToggle)
    [void]$head.Children.Add((New-GuiText -Value $(if ($Announcement) { 'Preview (everyone gets this same message)' } elseif ($st.Sample) { "Preview for $($st.Sample.Name)" } else { 'Preview (no account is marked to change yet)' }) -Weight 'SemiBold'))
    [System.Windows.Controls.DockPanel]::SetDock($head, 'Top')
    [void]$previewDock.Children.Add($head)
    $st.SubjectText = New-GuiText -Value '' -Brush 'B.Muted' -Space '0,0,0,6'
    [System.Windows.Controls.DockPanel]::SetDock($st.SubjectText, 'Top')
    [void]$previewDock.Children.Add($st.SubjectText)
    $previewArea = New-Object System.Windows.Controls.Grid
    $previewArea.MinHeight = 120
    $plain = New-GuiSelectableText -Value ''
    $plain.MaxHeight = [double]::PositiveInfinity
    $plain.FontFamily = New-Object System.Windows.Media.FontFamily 'Consolas, Segoe UI'
    $plain.FontSize = 12
    $st.PlainBox = $plain
    try {
        # Windows' own HTML engine draws the same HTML that is sent.
        $browser = New-Object System.Windows.Controls.WebBrowser
        $st.Browser = $browser
        $timer = New-Object System.Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds(350)
        $timer.Tag = $st; $st.Timer = $timer
        $timer.Add_Tick({ param($src, $e)
                $src.Stop()
                try { $src.Tag.Browser.NavigateToString([string]$src.Tag.Html) } catch { }
            })
        $frame = New-Object System.Windows.Controls.Border
        $frame.BorderThickness = '1'; $frame.BorderBrush = Get-Brush 'B.Line'
        $frame.Child = $browser
        $st.BrowserFrame = $frame
        [void]$previewArea.Children.Add($frame)
        $plain.Visibility = 'Collapsed'
    }
    catch { $st.Browser = $null; $st.Timer = $null; $st.BrowserFrame = $null; $plainToggle.Visibility = 'Collapsed' }
    [void]$previewArea.Children.Add($plain)

    $buttons = New-Object System.Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'
    $cancel = New-DialogButton 'Cancel'
    $save = New-DialogButton $(if ($Announcement) { 'Choose who gets it...' } else { 'Save notices' }) -Primary
    $cancel.Tag = $d; $save.Tag = $d
    [void]$buttons.Children.Add($cancel); [void]$buttons.Children.Add($save)
    [void]$previewDock.Children.Add($previewArea)
    # The title and its line of explanation go to the top of the window; the rest becomes cards.
    $top = New-Object System.Windows.Controls.StackPanel
    foreach ($el in @($root.Children[0], $root.Children[1])) { $root.Children.Remove($el); [void]$top.Children.Add($el) }
    $null = Convert-PanelToCards -Panel $root -Headings @('When the change happens', 'Who to contact*', 'What it says about the old address', 'Logo')
    $formScroll = New-Object System.Windows.Controls.ScrollViewer
    $formScroll.VerticalScrollBarVisibility = 'Auto'; $formScroll.HorizontalScrollBarVisibility = 'Disabled'; $formScroll.Padding = '0,0,6,0'
    $formScroll.Content = $root
    $previewCard = New-Object System.Windows.Controls.Border
    $previewCard.Background = Get-Brush 'B.Surface'; $previewCard.BorderBrush = Get-Brush 'B.Line'; $previewCard.BorderThickness = '1'; $previewCard.CornerRadius = '10'; $previewCard.Padding = '16,14'; $previewCard.Margin = '14,0,0,0'
    $previewCard.Child = $previewDock
    $cols = New-Object System.Windows.Controls.Grid
    $colA = New-Object System.Windows.Controls.ColumnDefinition; $colA.Width = New-Object System.Windows.GridLength 570
    $colB = New-Object System.Windows.Controls.ColumnDefinition; $colB.Width = (New-Object System.Windows.GridLengthConverter).ConvertFromInvariantString('*')
    [void]$cols.ColumnDefinitions.Add($colA); [void]$cols.ColumnDefinitions.Add($colB)
    [System.Windows.Controls.Grid]::SetColumn($previewCard, 1)
    [void]$cols.Children.Add($formScroll); [void]$cols.Children.Add($previewCard)
    $st.Form = $root; $st.PreviewCard = $previewCard
    Set-DialogFrame -Dialog $d -Top $top -Body $cols -Footer $buttons

    $st.TodayButton.Add_Click({ param($src, $e) Set-NoticeOptionsDate -St $src.Tag -Date ([datetime]::Today) -KeepTime })
    $st.TomorrowButton.Add_Click({ param($src, $e) Set-NoticeOptionsDate -St $src.Tag -Date ([datetime]::Today.AddDays(1)) -KeepTime })
    $st.NowButton.Add_Click({ param($src, $e)
            $now = Get-Date
            Set-NoticeOptionsDate -St $src.Tag -Date $now.Date -Time (New-Object TimeSpan($now.Hour, $now.Minute, 0))
        })
    $st.ClearButton.Add_Click({ param($src, $e) Set-NoticeOptionsDate -St $src.Tag -Date $null -Time $null })
    $st.PickButton.Add_Click({ param($src, $e) Open-NoticeCalendar $src.Tag })
    $oldUntilButton.Add_Click({ param($src, $e) Open-NoticeCalendar $src.Tag })
    $oldPick.Add_SelectionChanged({ param($src, $e) Update-NoticeOldAddress $src.Tag })
    $oldUnit.Add_SelectionChanged({ param($src, $e) Update-NoticeOldAddress $src.Tag })
    $oldCount.Add_TextChanged({ param($src, $e) Update-NoticeOldAddress $src.Tag })
    $logoPick.Add_Click({ param($src, $e)
            $file = Select-File -Filter 'Pictures (*.png;*.jpg;*.jpeg;*.gif;*.bmp)|*.png;*.jpg;*.jpeg;*.gif;*.bmp|All files (*.*)|*.*' -Title 'Choose a logo for the notice'
            if ($file -and (Set-NoticeLogo -Path $file)) { Set-NoticeLogoView $src.Tag; Update-NoticeOptionsView $src.Tag }
        })
    $logoRemove.Add_Click({ param($src, $e) if (Set-NoticeLogo) { Set-NoticeLogoView $src.Tag; Update-NoticeOptionsView $src.Tag } })
    $timeBox.Add_SelectionChanged({ param($src, $e)
            if ($src.Tag.Busy) { return }
            $picked = $src.SelectedItem
            $src.Tag.Time = $(if ($picked -and $picked.Tag -is [TimeSpan]) { $picked.Tag } else { $null })
            Update-NoticeOptionsView $src.Tag
        })
    foreach ($b in @($noteBox, $contactBox, $orgBox)) { $b.Add_TextChanged({ param($src, $e) Update-NoticeOptionsView $src.Tag }) }
    $plainToggle.Add_Click({ param($src, $e)
            $s = $src.Tag
            $showPlain = [bool]$src.IsChecked
            $s.PlainBox.Visibility = $(if ($showPlain) { 'Visible' } else { 'Collapsed' })
            if ($s.BrowserFrame) { $s.BrowserFrame.Visibility = $(if ($showPlain) { 'Collapsed' } else { 'Visible' }) }
        })
    $cancel.Add_Click({ param($src, $e) $src.Tag.DialogResult = $false })
    $save.Add_Click({ param($src, $e) $src.Tag.DialogResult = $true })
    $d.Add_Closed({ param($src, $e) if ($src.Tag.Timer) { $src.Tag.Timer.Stop() }; if ($src.Tag.Browser) { try { $src.Tag.Browser.Dispose() } catch { } } })
    $st.Busy = $true
    try { Update-NoticeOldAddress $st } finally { $st.Busy = $false }
    Update-NoticeOptionsView $st
    if ($NoShow) { return $d }
    if (-not $d.ShowDialog()) { return $null }
    $contact = $contactBox.Text.Trim()
    if ([string]$script:AppSettings.NoticeContact -ne $contact) {
        $script:AppSettings.NoticeContact = $contact
        Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings
    }
    Save-ReportOrganization $orgBox.Text.Trim()
    return @{ ChangeDate = (Get-NoticeOptionsDate $st); Contact = $contact; Organization = $orgBox.Text.Trim(); PersonalNoticeFollows = [bool]($Announcement -and $st.PersonalBox.IsChecked) }
}

# -----------------------------------------------------------------------------
# Copy and save: lists and logs
# -----------------------------------------------------------------------------

function ConvertTo-TabText {
    # Rows as tab-separated text with a heading line (pastes into Excel as columns).
    param($Rows)
    $list = @($Rows | Where-Object { $null -ne $_ })
    if ($list.Count -eq 0) { return '' }
    $cols = @($list[0].PSObject.Properties | ForEach-Object { $_.Name })
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add(($cols -join "`t"))
    foreach ($r in $list) {
        $lines.Add((@($cols | ForEach-Object { ([string](Get-RowValue $r $_)) -replace '[\t\r\n]+', ' ' }) -join "`t"))
    }
    return ($lines -join "`r`n")
}

function Save-ActivityLog {
    # Save the activity log as a text file. -Path skips the file dialog (window test).
    param([string]$Path)
    if (-not $Path) {
        $dialog = New-Object Microsoft.Win32.SaveFileDialog
        $dialog.Title = 'Save the activity log'
        $dialog.Filter = 'Text file (*.txt)|*.txt|Log file (*.log)|*.log'
        $dialog.FileName = "SMTP-Migration-Activity-$(Get-Date -Format 'yyyyMMdd-HHmm').txt"
        $folder = $(if ($state.Paths) { [string]$state.Paths.Folder } else { $ui.OutputBox.Text.Trim() })
        try { if ($folder -and (Test-Path -LiteralPath $folder)) { $dialog.InitialDirectory = $folder } } catch { }
        if (-not $dialog.ShowDialog($window)) { return }
        $Path = $dialog.FileName
    }
    [System.IO.File]::WriteAllText($Path, [string]$ui.LogBox.Text, (New-Object System.Text.UTF8Encoding($true)))
    Write-Log "Activity log saved: $Path"
    Set-Status 'Activity log saved.' 100
}

# -----------------------------------------------------------------------------
# Send the notices through Microsoft 365
# -----------------------------------------------------------------------------

function Get-NoticeSendLogPath {
    param([switch]$Announcement)
    if (-not $state.Paths) { return $null }
    if ($Announcement) { return (Join-Path (Join-Path ([string]$state.Paths.Folder) 'Announcement') 'Announcement-SendLog.csv') }
    return (Join-Path ([string]$state.Paths.Folder) 'User-Notices-SendLog.csv')
}

function Find-AnnouncementRecipients {
    # Everyone whose main address is on the old domain, from the directory that is connected
    # (read-only). Returns their addresses.
    param([string]$OldDomain)
    $dir = Get-Directory
    if (-not $state.Demo) { if ($dir -eq 'AD') { Connect-Ad -IfNeeded } else { Assert-CloudConnected } }
    $found = @(Find-SmtpMigrationCandidates -OldDomain $OldDomain -Directory $dir -Change 'Smtp')
    return @($found | ForEach-Object { if ($_.PSObject.Properties['EmailAddress']) { [string]$_.EmailAddress } } | Where-Object { $_ -match '@' })
}

function Get-SendResultLabel {
    # The plain words for a row of the send log.
    param([string]$Result)
    switch ($Result) {
        'SENT' { return 'Sent' }
        'DEMO' { return 'Demo, not sent' }
        'FAILED' { return 'Failed' }
        'ALREADY SENT' { return 'Already sent earlier' }
        'NOT SENT' { return 'Not sent yet' }
    }
    return $Result
}

function Format-SendTime {
    # "3:42 PM" for today, "2 Dec, 3:42 PM" for another day; the text itself when it is not a time.
    param([string]$Time)
    try {
        $t = [datetime]::Parse($Time, [System.Globalization.CultureInfo]::InvariantCulture)
        if ($t.Date -eq [datetime]::Today) { return $t.ToString('h:mm tt') }
        return $t.ToString('d MMM, h:mm tt')
    }
    catch { return [string]$Time }
}

function New-SendStatTile {
    # A number with a label under it, for the summary of a send.
    param([string]$Label, [int]$Value, [string]$Brush = 'B.Text')
    $tile = New-Object System.Windows.Controls.Border
    $tile.Background = Get-Brush 'B.Surface2'; $tile.CornerRadius = '8'; $tile.Padding = '12,8'; $tile.Margin = '0,0,8,0'
    $stack = New-Object System.Windows.Controls.StackPanel
    [void]$stack.Children.Add((New-GuiText -Value ([string]$Value) -Brush $(if ($Value -gt 0) { $Brush } else { 'B.Muted' }) -Size 20 -Weight 'SemiBold'))
    [void]$stack.Children.Add((New-GuiText -Value $Label -Brush 'B.Muted' -Size 12))
    $tile.Child = $stack
    return $tile
}

function Set-SendResultsView {
    # Draws what a send did: four tiles (sent, failed, already sent, not sent yet) and a list
    # with the failures first. Every row can be copied. The list is part of the page, so it has
    # no scroll bar of its own; long runs show the first rows and point to the send log.
    param($Panel, $Rows, [int]$Limit = 60)
    $Panel.Children.Clear()
    $all = @($Rows | Where-Object { $null -ne $_ })
    $sent = @($all | Where-Object { @('SENT', 'DEMO') -contains [string]$_.Result })
    $failed = @($all | Where-Object { [string]$_.Result -eq 'FAILED' })
    $already = @($all | Where-Object { [string]$_.Result -eq 'ALREADY SENT' })
    $waiting = @($all | Where-Object { [string]$_.Result -eq 'NOT SENT' })
    $tiles = New-Object System.Windows.Controls.Primitives.UniformGrid
    $tiles.Rows = 1; $tiles.Margin = '0,0,-8,10'
    [void]$tiles.Children.Add((New-SendStatTile -Label $(if (@($sent | Where-Object { [string]$_.Result -eq 'DEMO' }).Count) { 'Demo, not sent' } else { 'Sent' }) -Value $sent.Count -Brush 'B.Green'))
    [void]$tiles.Children.Add((New-SendStatTile -Label 'Failed' -Value $failed.Count -Brush 'B.Red'))
    [void]$tiles.Children.Add((New-SendStatTile -Label 'Already sent earlier' -Value $already.Count -Brush 'B.Text'))
    [void]$tiles.Children.Add((New-SendStatTile -Label 'Not sent yet' -Value $waiting.Count -Brush 'B.Amber'))
    [void]$Panel.Children.Add($tiles)
    if ($all.Count -eq 0) { return }

    $frame = New-Object System.Windows.Controls.Border
    $frame.BorderBrush = Get-Brush 'B.Line'; $frame.BorderThickness = '1'; $frame.CornerRadius = '8'
    $list = New-Object System.Windows.Controls.StackPanel
    $frame.Child = $list
    $ordered = @($failed) + @($waiting) + @($sent) + @($already)
    $shown = 0
    foreach ($r in $ordered) {
        if ($shown -ge $Limit) { break }
        $shown++
        $result = [string]$r.Result
        $brush = 'B.Muted'
        if ($result -eq 'FAILED') { $brush = 'B.Red' } elseif ($result -eq 'NOT SENT') { $brush = 'B.Amber' } elseif (@('SENT', 'DEMO') -contains $result) { $brush = 'B.Green' }
        $to = [string]$r.To
        $name = [string]$r.Name
        $who = $(if ($name -and $name -ine $to) { "$name ($to)" } else { $to })
        $when = Format-SendTime ([string]$r.Time)
        $kind = ''
        if ($r.PSObject.Properties['What'] -and [string]$r.What) { $kind = [string]$r.What + ', ' }
        $state2 = "$kind$(Get-SendResultLabel $result), $when"
        $errorText = [string]$r.Error

        $row = New-Object System.Windows.Controls.Border
        $row.Padding = '12,7,8,7'
        if ($shown -gt 1) { $row.BorderBrush = Get-Brush 'B.Line'; $row.BorderThickness = '0,1,0,0' }
        $dock = New-Object System.Windows.Controls.DockPanel
        $copy = New-DialogButton 'Copy'
        $copy.Style = $window.FindResource('Quiet')
        $copy.Margin = '8,0,0,0'; $copy.VerticalAlignment = 'Center'
        $copy.ToolTip = 'Copy this row'
        $copy.Tag = "$who`t$(Get-SendResultLabel $result)`t$when$(if ($errorText) { "`t$errorText" })"
        $copy.Add_Click({ param($src, $e) Copy-TextToClipboard ([string]$src.Tag) 'the row' })
        [System.Windows.Controls.DockPanel]::SetDock($copy, 'Right')
        [void]$dock.Children.Add($copy)
        $dot = New-Object System.Windows.Shapes.Ellipse
        $dot.Width = 8; $dot.Height = 8; $dot.Margin = '0,5,10,0'; $dot.VerticalAlignment = 'Top'
        $dot.Fill = Get-Brush $brush
        [System.Windows.Controls.DockPanel]::SetDock($dot, 'Left')
        [void]$dock.Children.Add($dot)
        $text = New-Object System.Windows.Controls.StackPanel
        $line = New-GuiText -Value $who -Weight 'SemiBold'
        $line.TextTrimming = 'CharacterEllipsis'; $line.ToolTip = $who
        [void]$text.Children.Add($line)
        [void]$text.Children.Add((New-GuiText -Value $state2 -Brush 'B.Muted' -Size 12))
        if ($errorText) {
            $err = New-GuiText -Value $errorText -Brush $brush -Size 12 -Space '0,2,0,0'
            $err.TextWrapping = 'Wrap'
            [void]$text.Children.Add($err)
        }
        [void]$dock.Children.Add($text)
        $row.Child = $dock
        [void]$list.Children.Add($row)
    }
    [void]$Panel.Children.Add($frame)
    if ($ordered.Count -gt $shown) { [void]$Panel.Children.Add((New-GuiText -Value "Showing the first $shown of $($ordered.Count). 'Copy results' and the send log have them all." -Brush 'B.Muted' -Size 12 -Space '0,6,0,0')) }
}

function Show-SendNotices {
    # One window to notify people: the general announcement, each person's own notice, or both.
    # Sign in, choose the From mailbox and who gets it, send a test, then confirm and send.
    # Nothing has to be saved first: the messages are built from the options when they are sent.
    # -Announcement (text from Get-SmtpMigrationAnnouncementText) or -About (@{ OldDomain; NewDomain;
    # SignIn }) makes the announcement available; -Mode chooses what the window opens on.
    # -NoShow returns the window without opening it (window test).
    param($Rows, [hashtable]$Options, $Announcement, [string]$OldDomain, [hashtable]$About, [string]$Mode = '', [switch]$NoShow)
    $people = @(Get-SmtpMigrationUserNoticeList -Rows @($Rows))
    if ($About -and -not $OldDomain) { $OldDomain = [string]$About['OldDomain'] }
    $canAnnounce = [bool]($Announcement -or ($About -and $About['OldDomain'] -and $About['NewDomain']))
    if (-not $Mode) { $Mode = $(if ($Announcement) { 'Announcement' } else { 'Notice' }) }
    if (-not $canAnnounce) { $Mode = 'Notice' }
    $annLog = Get-NoticeSendLogPath -Announcement
    $noteLog = Get-NoticeSendLogPath
    $run = @{ Sending = $false; Stop = $false; Rows = @(); To = @(); Mode = $Mode }

    $d = New-DialogWindow -Title 'Notify people' -Width 760 -Height 780
    $top = New-DialogHeading -Title 'Send the notices' -Intro ' '
    $title = $top.Children[0]
    $introText = $top.Children[1]
    $introText.TextWrapping = 'Wrap'
    $scroll = New-Object System.Windows.Controls.ScrollViewer
    $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
    $root = New-Object System.Windows.Controls.StackPanel
    $scroll.Content = $root
    $addCard = {
        param([string]$Heading)
        $c = New-GuiCard
        $c.Card.Margin = '0,0,0,10'
        [void]$c.Panel.Children.Add((New-GuiText -Value $Heading -Weight 'SemiBold' -Space '0,0,0,6'))
        [void]$root.Children.Add($c.Card)
        return $c.Panel
    }

    # What to send
    $kindCard = & $addCard 'What to send'
    $kindRow = New-Object System.Windows.Controls.StackPanel
    $kindRow.Orientation = 'Horizontal'
    $segAnn = New-GuiSegment -Text 'Announcement' -Group 'SendKind' -Tag 'Announcement' -On ($Mode -eq 'Announcement') -Tip 'One general message, the same for everyone you list.'
    $segNote = New-GuiSegment -Text "Each person's notice" -Group 'SendKind' -Tag 'Notice' -On ($Mode -eq 'Notice') -Tip 'Each person whose account changes gets their own message with their old and new address.'
    $segBoth = New-GuiSegment -Text 'Both' -Group 'SendKind' -Tag 'Both' -On ($Mode -eq 'Both') -Tip 'The announcement to the people you list, then each person''s own notice.'
    foreach ($s in @($segAnn, $segNote, $segBoth)) { [void]$kindRow.Children.Add($s) }
    if (-not $canAnnounce) { foreach ($s in @($segAnn, $segBoth)) { $s.IsEnabled = $false; $s.ToolTip = 'The announcement names the old and the new domain. Fill in both in step 2 of the Migrate page first.' } }
    [void]$kindCard.Children.Add($kindRow)
    $kindText = New-GuiText -Value '' -Brush 'B.Muted' -Space '0,8,0,0'
    $kindText.TextWrapping = 'Wrap'
    [void]$kindCard.Children.Add($kindText)

    # 1. Sign in
    $signCard = & $addCard '1.  Sign in'
    $signRow = New-Object System.Windows.Controls.WrapPanel
    $signIn = New-DialogButton 'Sign in to Microsoft 365'; $signIn.Margin = '0,0,8,4'
    $install = New-DialogButton 'Install module'; $install.Margin = '0,0,8,4'
    $install.ToolTip = "Downloads Microsoft's Microsoft.Graph.Authentication module for your account. Needs internet access."
    [void]$signRow.Children.Add($signIn); [void]$signRow.Children.Add($install)
    [void]$signCard.Children.Add($signRow)
    $signText = New-GuiText -Value '' -Brush 'B.Muted'
    $signText.TextWrapping = 'Wrap'
    [void]$signCard.Children.Add($signText)

    # 2. From and to
    $whoCard = & $addCard '2.  From and to'
    [void]$whoCard.Children.Add((New-GuiText -Value 'Send from' -Brush 'B.Muted' -Space '0,0,0,4'))
    $fromBox = New-Object System.Windows.Controls.TextBox
    $fromBox.ToolTip = 'Leave blank for your own mailbox, or type a shared mailbox you are allowed to send as.'
    [void]$whoCard.Children.Add($fromBox)
    $notePanel = New-Object System.Windows.Controls.StackPanel
    $noteCount = New-GuiText -Value '' -Space '0,10,0,4'
    [void]$notePanel.Children.Add($noteCount)
    $toPick = New-Object System.Windows.Controls.ComboBox
    $toPick.Width = 440; $toPick.HorizontalAlignment = 'Left'
    foreach ($t in @('The current (old) address - works before and after the change', 'The new address - only after the change has been applied and synced', 'Both addresses')) { [void]$toPick.Items.Add($t) }
    $toPick.SelectedIndex = 0
    [void]$notePanel.Children.Add($toPick)
    [void]$whoCard.Children.Add($notePanel)

    # The announcement: the list of recipients is built here and shown as a short summary.
    $whoPanel = New-Object System.Windows.Controls.StackPanel
    $whoText = New-GuiText -Value '' -Space '0,10,0,6'
    $whoText.TextWrapping = 'Wrap'
    [void]$whoPanel.Children.Add($whoText)
    $whoButtons = New-Object System.Windows.Controls.WrapPanel
    $editWho = New-DialogButton 'Edit the list...'; $editWho.Margin = '0,0,8,4'
    $editWho.ToolTip = 'Opens the list in a large editor: one address per line. The address of a distribution list or group reaches all its members.'
    $addChecked = New-DialogButton "Add the $($people.Count) account(s) that change"; $addChecked.Margin = '0,0,8,4'
    $addChecked.ToolTip = 'Adds the current address of every account the check marked to change'
    $addDomain = New-DialogButton "Add everyone on @$OldDomain"; $addDomain.Margin = '0,0,8,4'
    $addDomain.ToolTip = 'Looks up every user and group whose main address is on the old domain (read-only) and adds them'
    $clearWho = New-DialogButton 'Clear'; $clearWho.Margin = '0,0,8,4'
    foreach ($c in @($editWho, $addChecked, $addDomain, $clearWho)) { [void]$whoButtons.Children.Add($c) }
    [void]$whoPanel.Children.Add($whoButtons)
    # The list itself lives in this box (the large editor fills it); it is not shown here, so
    # the window has one scroll bar and not a box that scrolls inside it.
    $whoBox = New-Object System.Windows.Controls.TextBox
    $whoBox.Name = 'AnnouncementRecipients'
    $whoBox.AcceptsReturn = $true; $whoBox.Visibility = 'Collapsed'
    [void]$whoPanel.Children.Add($whoBox)
    [void]$whoCard.Children.Add($whoPanel)
    $run.WhoBox = $whoBox

    # 3. Test
    $testCard = & $addCard '3.  Send yourself a test'
    $testRow = New-Object System.Windows.Controls.DockPanel
    $testButton = New-DialogButton 'Send test'; $testButton.Margin = '8,0,0,0'
    [System.Windows.Controls.DockPanel]::SetDock($testButton, 'Right')
    $testBox = New-Object System.Windows.Controls.TextBox
    $testBox.ToolTip = 'Your own address. You get what will be sent, marked [TEST].'
    [void]$testRow.Children.Add($testButton); [void]$testRow.Children.Add($testBox)
    [void]$testCard.Children.Add($testRow)
    $testText = New-GuiText -Value '' -Brush 'B.Muted' -Space '0,6,0,0'
    $testText.TextWrapping = 'Wrap'; $testText.Visibility = 'Collapsed'
    [void]$testCard.Children.Add($testText)

    # 4. Send
    $sendCard = & $addCard '4.  Confirm and send'
    $summary = New-GuiText -Value '' -Space '0,0,0,10'
    $summary.TextWrapping = 'Wrap'
    [void]$sendCard.Children.Add($summary)
    $callout = New-Object System.Windows.Controls.Border
    $callout.Background = Get-Brush 'B.AmberSoft'; $callout.CornerRadius = '8'; $callout.Padding = '12,8'
    $stayOpen = New-GuiText -Value 'Keep this window open and the computer on until sending has finished.' -Brush 'B.Amber'
    $stayOpen.Name = 'SendStayOpen'; $stayOpen.TextWrapping = 'Wrap'
    $callout.ToolTip = 'The app sends each message itself, one at a time, and keeps the computer awake while it does. If sending is interrupted, confirm and send again: the send log makes sure nobody is mailed twice.'
    $callout.Child = $stayOpen
    [void]$sendCard.Children.Add($callout)
    $sendBar = New-Object System.Windows.Controls.ProgressBar
    $sendBar.Name = 'SendProgress'; $sendBar.Minimum = 0; $sendBar.Maximum = 100; $sendBar.Height = 8; $sendBar.Margin = '0,10,0,0'; $sendBar.Visibility = 'Collapsed'
    [void]$sendCard.Children.Add($sendBar)
    $progressText = New-GuiText -Value '' -Brush 'B.Muted' -Space '0,8,0,0'
    $progressText.TextWrapping = 'Wrap'; $progressText.Visibility = 'Collapsed'
    [void]$sendCard.Children.Add($progressText)
    $results = New-Object System.Windows.Controls.StackPanel
    $results.Name = 'SendResults'; $results.Margin = '0,12,0,0'; $results.Visibility = 'Collapsed'
    [void]$sendCard.Children.Add($results)
    $moreRow = New-Object System.Windows.Controls.WrapPanel
    $moreRow.Margin = '0,12,0,0'
    $saveDrafts = New-DialogButton 'Save as drafts and files...'; $saveDrafts.Margin = '0,0,8,0'
    $saveDrafts.ToolTip = 'Instead of sending from here: saves the messages as files and as email drafts that open in Outlook, for you to send yourself. Nothing is sent.'
    $copy = New-DialogButton 'Copy results'; $copy.Margin = '0,0,8,0'; $copy.IsEnabled = $false
    $openLog = New-DialogButton 'Open send log'; $openLog.Margin = '0,0,8,0'
    foreach ($c in @($saveDrafts, $copy, $openLog)) { [void]$moreRow.Children.Add($c) }
    [void]$sendCard.Children.Add($moreRow)

    # Footer: the confirmation at the left, the buttons at the right, on one line.
    $confirmRow = New-Object System.Windows.Controls.StackPanel
    $confirmRow.Orientation = 'Horizontal'
    $confirmLabel = New-GuiText -Value 'Type SEND to confirm' -Space '0,0,8,0'
    $confirmLabel.VerticalAlignment = 'Center'
    $confirmBox = New-Object System.Windows.Controls.TextBox; $confirmBox.Width = 110
    $confirmTick = New-Object System.Windows.Controls.CheckBox
    $confirmTick.Content = 'I checked the test and want to send'; $confirmTick.VerticalAlignment = 'Center'
    if (Test-TickConfirm) { $confirmLabel.Visibility = 'Collapsed'; $confirmBox.Visibility = 'Collapsed' } else { $confirmTick.Visibility = 'Collapsed' }
    foreach ($c in @($confirmLabel, $confirmBox, $confirmTick)) { [void]$confirmRow.Children.Add($c) }
    $buttons = New-Object System.Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'
    $stop = New-DialogButton 'Stop'; $stop.IsEnabled = $false
    $send = New-DialogButton 'Send notices' -Primary; $send.IsEnabled = $false; $send.Margin = '8,0,0,0'
    $close = New-DialogButton 'Close'; $close.Margin = '8,0,0,0'
    foreach ($c in @($stop, $send, $close)) { [void]$buttons.Children.Add($c) }

    $withAnn = { $run.Mode -ne 'Notice' }
    $withNotes = { $run.Mode -ne 'Announcement' }
    # The announcement as it will be sent. With "Both" it says each person also gets their own notice.
    $annText = {
        if ($About -and $About['OldDomain'] -and $About['NewDomain']) {
            $follows = (($run.Mode -eq 'Both') -or [bool]$Options['PersonalNoticeFollows'])
            return (Get-SmtpMigrationAnnouncementText -OldDomain $About['OldDomain'] -NewDomain $About['NewDomain'] -ChangeDate $Options['ChangeDate'] -Organization $Options['Organization'] -Contact $Options['Contact'] -SignIn $About['SignIn'] -PersonalNoticeFollows:$follows)
        }
        return $Announcement
    }
    # How many messages this window is about, as @{ Ann; Notes }.
    $total = {
        $n = @{ Ann = 0; Notes = 0 }
        $parsed = ConvertTo-SmtpMigrationAddressList -Text $whoBox.Text
        $run.To = @($parsed.Valid)
        $bad = @($parsed.Invalid)
        if ($run.To.Count -eq 0) { $whoText.Text = 'Nobody gets the announcement yet. Add the accounts that change, everyone on the old domain, or your own list.' }
        else {
            $first = @($run.To | Select-Object -First 3) -join ', '
            $whoText.Text = "The announcement goes to $($run.To.Count) address(es): $first$(if ($run.To.Count -gt 3) { " and $($run.To.Count - 3) more" })."
        }
        if ($bad.Count) { $whoText.Text += " Not an address and left out: $((@($bad | Select-Object -First 5)) -join ', ')$(if ($bad.Count -gt 5) { ' ...' })" }
        if (& $withAnn) { $n.Ann = $run.To.Count }
        if (& $withNotes) { $n.Notes = $people.Count }
        return $n
    }
    $addLines = {
        param($More)
        $now = @((ConvertTo-SmtpMigrationAddressList -Text $whoBox.Text).Valid)
        $whoBox.Text = (@((ConvertTo-SmtpMigrationAddressList -Text (@($now) + @($More))).Valid) -join "`r`n")
    }
    $alreadySent = {
        # How many of this run's messages the send logs already hold.
        param($n)
        $done = 0
        if ($n.Ann -gt 0) {
            $inLog = @{}
            foreach ($r in @(Get-SmtpMigrationNoticeSendLog -LogPath $annLog | Where-Object { $_ -and @('SENT', 'DEMO') -contains [string]$_.Result })) { $inLog[([string]$r.To).ToLowerInvariant()] = $true }
            $done += @($run.To | Where-Object { $inLog.ContainsKey(([string]$_).ToLowerInvariant()) }).Count
        }
        if ($n.Notes -gt 0) { $done += [Math]::Min($n.Notes, @(Get-SmtpMigrationNoticeSendLog -LogPath $noteLog | Where-Object { $_ -and @('SENT', 'DEMO') -contains [string]$_.Result }).Count) }
        return $done
    }
    $refresh = {
        $n = & $total
        $count = $n.Ann + $n.Notes
        $who = Get-SmtpMigrationMailSender
        $install.Visibility = $(if ($who.ModuleInstalled) { 'Collapsed' } else { 'Visible' })
        if ($who.Connected) { $signText.Text = "Signed in as $($who.Account)$(if ($who.Demo) { ' (demo: nothing is sent)' })."; if (-not $testBox.Text) { $testBox.Text = [string]$who.Account } }
        elseif (-not $who.ModuleInstalled) { $signText.Text = "Microsoft's Microsoft.Graph.Authentication module is not installed. Click 'Install module', or use 'Save as drafts and files...' below." }
        else { $signText.Text = 'Not signed in yet. The sign-in is Microsoft''s own window; this app never sees or stores your password.' }
        $already = & $alreadySent $n
        $left = [Math]::Max(0, $count - $already)
        $minutes = [Math]::Ceiling(($left * 2.1) / 60.0)
        if ($count -eq 0) { $summary.Text = 'There is nobody to send to yet.' }
        elseif ($left -eq 0) { $summary.Text = "All $count message(s) were already sent, according to the send log. Nothing is left to send." }
        else {
            $summary.Text = "$left message(s) to send" + $(if ($already) { ", $already already sent earlier" } else { '' }) + ". About $minutes minute(s), paced to stay under 30 a minute."
            if ($left -gt 9000) { $summary.Text += ' That is close to the 10,000 recipients a mailbox may send to in a day; send in batches.' }
        }
        $logsOk = ((-not (& $withAnn) -or $null -ne $annLog) -and (-not (& $withNotes) -or $null -ne $noteLog))
        $ready = ($who.Connected -and -not $run.Sending -and $count -gt 0 -and $logsOk)
        $idle = (-not $run.Sending)
        foreach ($s in @($segAnn, $segNote, $segBoth)) { if ($canAnnounce -or $s -eq $segNote) { $s.IsEnabled = $idle } }
        $signIn.IsEnabled = $idle
        $editWho.IsEnabled = $idle; $addChecked.IsEnabled = ($idle -and $people.Count -gt 0); $addDomain.IsEnabled = ($idle -and [bool]$OldDomain); $clearWho.IsEnabled = ($idle -and $run.To.Count -gt 0)
        $saveDrafts.IsEnabled = ($idle -and $count -gt 0 -and $logsOk)
        $testButton.IsEnabled = ($who.Connected -and $idle -and ($count -gt 0 -or (& $withAnn)))
        $confirmBox.IsEnabled = $ready; $confirmTick.IsEnabled = $ready
        $send.IsEnabled = ($ready -and $confirmBox.Text -ceq 'SEND')
        $stop.IsEnabled = [bool]$run.Sending
        $close.IsEnabled = $idle
        $openLog.IsEnabled = [bool](@($annLog, $noteLog | Where-Object { $_ -and (Test-Path -LiteralPath $_) }).Count)
    }
    $applyMode = {
        $ann = & $withAnn; $notes = & $withNotes
        $whoPanel.Visibility = $(if ($ann) { 'Visible' } else { 'Collapsed' })
        $notePanel.Visibility = $(if ($notes) { 'Visible' } else { 'Collapsed' })
        $noteCount.Text = "Each of the $($people.Count) people whose account changes gets their own notice, sent to:"
        if ($run.Mode -eq 'Announcement') {
            $title.Text = 'Send the announcement'; $send.Content = 'Send announcement'
            $kindText.Text = 'One general message, the same for everyone you list: the addresses are changing, when, and what to expect. One message per person, so nobody sees who else got it.'
        }
        elseif ($run.Mode -eq 'Both') {
            $title.Text = 'Send the announcement and the notices'; $send.Content = 'Send both'
            $kindText.Text = 'First the announcement to the people you list, then each person''s own notice with their old and new address. The announcement says a personal notice follows.'
        }
        else {
            $title.Text = 'Send the notices'; $send.Content = 'Send notices'
            $kindText.Text = 'Each person whose account changes gets their own message with their old and new address. Nothing has to be saved first.'
        }
        $introText.Text = $(if ($state.Demo) { 'Demo mode: this walks through sending, but nothing is ever sent.' } else { 'Sent through Microsoft 365 from the mailbox you choose. Nothing is sent until you confirm at the bottom.' })
        $confirmBox.Text = ''; $confirmTick.IsChecked = $false
    }
    $sendToName = { @('Old', 'New', 'Both')[[Math]::Max(0, $toPick.SelectedIndex)] }

    foreach ($s in @($segAnn, $segNote, $segBoth)) {
        $s.Add_Checked({ param($src, $e) $run.Mode = [string]$src.Tag; & $applyMode; & $refresh })
    }
    $signIn.Add_Click({
            try { $window.Cursor = [System.Windows.Input.Cursors]::Wait; [void](Connect-SmtpMigrationMailSender); Write-Log "Mail: signed in as $((Get-SmtpMigrationMailSender).Account)." }
            catch { Show-Error "Could not sign in: $($_.Exception.Message)" }
            finally { $window.Cursor = $null; & $refresh }
        })
    $install.Add_Click({
            if (-not (Confirm-Action "Download and install Microsoft's Microsoft.Graph.Authentication module for your account? This needs internet access." 'Install module' -OkText 'Download and install' -Kind 'Question' -Owner $d)) { return }
            try { $window.Cursor = [System.Windows.Input.Cursors]::Wait; $signText.Text = 'Installing (this can take a minute)...'; Update-Ui; Install-SmtpMigrationMailModule; Write-Log 'Mail: Microsoft.Graph.Authentication installed.' }
            catch { Show-Error "Could not install the module: $($_.Exception.Message)" }
            finally { $window.Cursor = $null; & $refresh }
        })
    $testButton.Add_Click({
            try {
                $window.Cursor = [System.Windows.Input.Cursors]::Wait
                $said = @()
                if (& $withAnn) {
                    $t = Send-SmtpMigrationAnnouncementTest -Announcement (& $annText) -TestTo $testBox.Text.Trim() -From $fromBox.Text.Trim() -RecipientCount $run.To.Count
                    $said += $(if ($t.Result -eq 'DEMO') { "Demo mode: a test of the announcement would go to $($t.To). Nothing was sent." } else { "Test of the announcement sent to $($t.To)." })
                    Write-Log "Mail: announcement test $($t.Result) to $($t.To)."
                }
                if ((& $withNotes) -and $people.Count -gt 0) {
                    $t = Send-SmtpMigrationNoticeTest -Rows @($Rows) -TestTo $testBox.Text.Trim() -From $fromBox.Text.Trim() -ChangeDate $Options['ChangeDate'] -Organization $Options['Organization'] -Contact $Options['Contact']
                    $said += $(if ($t.Result -eq 'DEMO') { "Demo mode: a test of the notice of $($t.For) would go to $($t.To). Nothing was sent." } else { "Test sent to $($t.To) (the notice of $($t.For))." })
                    Write-Log "Mail: notice test $($t.Result) to $($t.To)."
                }
                $testText.Text = ($said -join ' ') + $(if ($state.Demo) { '' } else { ' Check it before you send the rest.' })
                $testText.Visibility = 'Visible'
            }
            catch { Show-Error "The test was not sent: $($_.Exception.Message)" }
            finally { $window.Cursor = $null }
        })
    $confirmBox.Add_TextChanged({ & $refresh })
    $whoBox.Add_TextChanged({ & $refresh })
    $editWho.Add_Click({
            $edited = Show-NamesEditor -Text $whoBox.Text -Title 'Who gets the announcement' -Intro 'One address per line, or separated by commas. The address of a distribution list or group reaches all its members. Paste from Excel or Outlook if you like.'
            if ($null -ne $edited) { $whoBox.Text = (@((ConvertTo-SmtpMigrationAddressList -Text ([string]$edited)).Valid) -join "`r`n") }
        })
    $addChecked.Add_Click({ & $addLines @($people | ForEach-Object { [string]$_.CurrentAddress } | Where-Object { $_ }) })
    $clearWho.Add_Click({ $whoBox.Text = '' })
    $addDomain.Add_Click({
            try {
                $window.Cursor = [System.Windows.Input.Cursors]::Wait
                $found = @(Find-AnnouncementRecipients -OldDomain $OldDomain)
                & $addLines $found
                Write-Log "Announcement: found $($found.Count) address(es) on @$OldDomain."
            }
            catch { Show-Error "Could not look up the addresses on @${OldDomain}: $($_.Exception.Message)" }
            finally { $window.Cursor = $null }
        })
    $saveDrafts.Add_Click({
            try {
                $n = & $total
                $lines = @()
                $folder = [string]$state.Paths.Folder
                if ($n.Ann -gt 0) {
                    $saved = Export-SmtpMigrationAnnouncement -Announcement (& $annText) -Recipients $run.To -OutputFolder $folder
                    Write-Log "Announcement saved for $($saved.Count) recipient(s): $($saved.Folder)"
                    $lines += "The announcement for $($saved.Count) recipient(s): $(@($saved.Drafts).Count) draft(s) (Announcement-01.eml, ...) that open in Outlook with the recipients in Bcc, in $($saved.Folder)"
                }
                if ($n.Notes -gt 0) {
                    $notice = Export-SmtpMigrationUserNotice -Rows @($Rows) -OutputFolder $folder -ChangeDate $Options['ChangeDate'] -Organization $Options['Organization'] -Contact $Options['Contact']
                    $state.NoticePath = [string]$notice.Filled
                    Write-Log "User notice: $($notice.Count) person/people. Filled notices: $($notice.Filled)"
                    $lines += "A notice for each of $($notice.Count) person/people: one .eml each that opens as an email, and all of them in $($notice.Filled)"
                }
                if ($lines.Count -eq 0) { return }
                if (Confirm-Action -Text ("Saved. Nothing was sent.`n`n" + ($lines -join "`n`n")) -Title 'Saved as drafts and files' -OkText 'Open the folder' -CancelText 'Close' -Kind 'Information' -Path $folder -PathLabel 'Saved in' -Owner $d) { Start-Process explorer.exe -ArgumentList "`"$folder`"" }
            }
            catch { Show-Error "Could not save: $($_.Exception.Message)" }
        })
    $confirmTick.Add_Click({ $confirmBox.Text = $(if ($confirmTick.IsChecked) { 'SEND' } else { '' }) })
    $stop.Add_Click({ $run.Stop = $true; $progressText.Text = 'Stopping after the current message...'; $progressText.Visibility = 'Visible' })
    $send.Add_Click({
            # Read the word first: the busy state clears the box.
            $word = $confirmBox.Text
            if ($run.Sending -or $word -cne 'SEND') { return }
            $from = $fromBox.Text.Trim()
            $fromText = $(if ($from) { $from } else { (Get-SmtpMigrationMailSender).Account })
            $n = & $total
            $parts = @()
            if ($n.Ann -gt 0) { $parts += "the announcement to $($n.Ann) address(es)" }
            if ($n.Notes -gt 0) { $parts += "$($n.Notes) personal notice(s)" }
            $ask = "Send $($parts -join ' and ') now from ${fromText}?`n`nPeople who already got theirs (per the send log) are skipped. This cannot be undone: a sent email cannot be recalled.`n`nKeep the app open and the computer on until it has finished."
            if ($state.Demo) { $ask = 'Demo mode: run through sending now? Nothing is sent.' }
            if (-not (Confirm-Action -Text $ask -Title 'Send now?' -OkText $(if ($state.Demo) { 'Run through sending' } else { "Send $($n.Ann + $n.Notes) message(s)" }) -Danger:(-not $state.Demo) -Badge $(if ($state.Demo) { 'Demo' } else { 'Cannot be undone' }) -Owner $d)) { return }
            $run.Sending = $true; $run.Stop = $false
            & $refresh
            $run.Started = Get-Date
            $run.Phase = ''
            $sendBar.Value = 0; $sendBar.Visibility = 'Visible'; $progressText.Visibility = 'Visible'
            Set-KeepAwake $true
            try {
                $onProgress = {
                    param($i, $all, $text)
                    $leftText = Format-SmtpMigrationTimeLeft -Done ($i - 1) -Total $all -ElapsedSeconds ((Get-Date) - $run.Started).TotalSeconds
                    if ($all -gt 0) { $sendBar.Value = [Math]::Round(100.0 * ($i - 1) / $all) }
                    $progressText.Text = "$($run.Phase)$i of $all  $text$(if ($leftText) { "  ($leftText)" })"
                    Update-Ui
                }
                $made = New-Object System.Collections.Generic.List[object]
                if ($n.Ann -gt 0) {
                    $run.Phase = $(if ($n.Notes -gt 0) { 'Announcement: ' } else { '' })
                    foreach ($m in @(Send-SmtpMigrationAnnouncement -Announcement (& $annText) -Recipients $run.To -Confirmation $word -LogPath $annLog -From $from -OnProgress $onProgress -OnIdle { Update-Ui } -ShouldStop { [bool]$run.Stop })) {
                        if ($null -eq $m) { continue }
                        if ($n.Notes -gt 0) { $m | Add-Member -NotePropertyName What -NotePropertyValue 'Announcement' -Force }
                        $made.Add($m)
                    }
                }
                if ($n.Notes -gt 0) {
                    $run.Phase = $(if ($n.Ann -gt 0) { 'Notices: ' } else { '' })
                    $run.Started = Get-Date
                    foreach ($m in @(Send-SmtpMigrationUserNotices -Rows @($Rows) -Confirmation $word -LogPath $noteLog -SendTo (& $sendToName) -From $from `
                                -ChangeDate $Options['ChangeDate'] -Organization $Options['Organization'] -Contact $Options['Contact'] `
                                -OnProgress $onProgress -OnIdle { Update-Ui } -ShouldStop { [bool]$run.Stop })) {
                        if ($null -eq $m) { continue }
                        if ($n.Ann -gt 0) { $m | Add-Member -NotePropertyName What -NotePropertyValue 'Notice' -Force }
                        $made.Add($m)
                    }
                }
                $sendBar.Value = 100
                $run.Rows = $made.ToArray()
                $sent = @($made | Where-Object { @('SENT', 'DEMO') -contains $_.Result }).Count
                $failed = @($made | Where-Object { $_.Result -eq 'FAILED' }).Count
                $skipped = @($made | Where-Object { $_.Result -eq 'ALREADY SENT' }).Count
                $waiting = @($made | Where-Object { $_.Result -eq 'NOT SENT' }).Count
                $progressText.Text = $(if ($state.Demo) { 'Demo: nothing was sent.' } else { 'Finished.' }) + $(if ($failed -or $waiting) { ' Confirm and send again to retry: nobody is mailed twice.' } else { '' })
                Write-Log "Mail: $sent sent, $failed failed, $skipped already sent, $waiting not sent. Send log: $(@($annLog, $noteLog | Where-Object { $_ }) -join ', ')"
                foreach ($m in @($made | Where-Object { $_.Result -eq 'FAILED' })) { Write-Log "  FAILED to $($m.To): $($m.Error)" }
                Set-SendResultsView -Panel $results -Rows $run.Rows
                $results.Visibility = 'Visible'; $copy.IsEnabled = $true
            }
            catch { Show-Error "Sending stopped: $($_.Exception.Message)" }
            finally { Set-KeepAwake $false; $run.Sending = $false; $confirmBox.Text = ''; $confirmTick.IsChecked = $false; & $refresh }
        })
    $copy.Add_Click({ Copy-TextToClipboard (ConvertTo-TabText $run.Rows) 'the results' })
    $openLog.Add_Click({
            foreach ($p in @($annLog, $noteLog | Where-Object { $_ -and (Test-Path -LiteralPath $_) })) {
                if (($p -eq $annLog -and -not (& $withAnn)) -or ($p -eq $noteLog -and -not (& $withNotes))) { continue }
                try { Start-Process -FilePath $p } catch { Show-Error "Could not open the send log: $($_.Exception.Message)" }
            }
        })
    $close.Add_Click({ $d.Close() })
    # The window cannot be closed in the middle of a send (its state travels in Tag, so this
    # handler also works after this function has returned).
    $run.Note = $stayOpen
    $run.Results = $results
    $d.Tag = $run
    $d.Add_Closing({
            param($from, $e)
            if ($from.Tag -and $from.Tag.Sending) {
                $e.Cancel = $true
                # Say why: closing now would stop the send part-way.
                try { $from.Tag.Note.Text = 'Still sending: this window stays open until it has finished. To end early, click Stop; it finishes the current message, and you can send the rest later without mailing anyone twice.'; $from.Tag.Note.FontWeight = 'SemiBold' } catch { }
            }
        })

    Set-DialogFrame -Dialog $d -Top $top -Body $scroll -Footer $buttons -FooterLeft $confirmRow
    & $applyMode
    & $refresh
    if ($NoShow) { return $d }
    [void]$d.ShowDialog()
}

# -----------------------------------------------------------------------------
# Lists: clicking a row that is already selected deselects it
# -----------------------------------------------------------------------------

# -----------------------------------------------------------------------------
# Batches: choose a saved batch and check it, see what has happened to each one.
# -----------------------------------------------------------------------------

function Set-ComboByTag {
    param($Combo, [string]$Tag)
    foreach ($item in $Combo.Items) { if ([string]$item.Tag -eq $Tag) { $Combo.SelectedItem = $item; return } }
}

function Set-FormFromBatchSettings {
    # Puts the domains and options a set of batches was saved with back into steps 1 to 3,
    # so a batch is checked the same way as the plan it came from.
    param($Settings)
    if (-not $Settings -or $Settings.Count -eq 0) { return }
    if (-not $state.Demo) {
        if ([string]$Settings['Directory'] -eq 'EXO') { $ui.TargetCloudRadio.IsChecked = $true }
        elseif ([string]$Settings['Directory'] -eq 'AD') { $ui.TargetAdRadio.IsChecked = $true }
    }
    $change = [string]$Settings['Change']
    if ($change -eq 'UpnOnly') { $ui.ChangeUpnRadio.IsChecked = $true }
    elseif ($change -eq 'Smtp' -or -not $change) { $ui.ChangeSmtpRadio.IsChecked = $true }
    else { $ui.ChangeRoutingRadio.IsChecked = $true; Set-ComboByTag $ui.RoutingActionBox $change }
    if ($Settings['OldDomain']) { $ui.OldDomainBox.Text = [string]$Settings['OldDomain'] }
    if ($Settings['NewDomain']) { $ui.NewDomainBox.Text = [string]$Settings['NewDomain'] }
    if ($Settings['RoutingDomain']) { $ui.RoutingDomainBox.Text = [string]$Settings['RoutingDomain'] }
    if ($change -eq 'Smtp' -and $Settings.ContainsKey('UpdateUpn')) { $ui.UpdateUpnBox.IsChecked = [bool]$Settings['UpdateUpn'] }
    if ($Settings['UpnMode']) { Set-ComboByTag $ui.UpnModeBox ([string]$Settings['UpnMode']) }
    if ($Settings['NewLocalPart']) { Set-ComboByTag $ui.NewLocalPartBox ([string]$Settings['NewLocalPart']) }
}

function Find-BatchForFile {
    # The saved batch a CSV file belongs to (it sits beside a Batches.json that lists it), or nothing.
    param([string]$File)
    try {
        if (-not $File -or -not (Test-Path -LiteralPath $File)) { return $null }
        $full = (Get-Item -LiteralPath $File).FullName
        $setPath = Join-Path (Split-Path -Parent $full) 'Batches.json'
        if (-not (Test-Path -LiteralPath $setPath)) { return $null }
        $hit = @(Get-SmtpMigrationBatches -SetPath $setPath | Where-Object { [string]$_.File -eq $full })
        if ($hit.Count -eq 0) { return $null }
        return @{ SetPath = $setPath; Name = [string]$hit[0].Name; File = $full }
    }
    catch { return $null }
}

function Start-BatchCheck {
    # Loads one batch as the list of accounts, restores the set's options and runs the check.
    # Nothing is changed: applying stays a separate, confirmed step. Returns $true when the
    # check ran and the batch is now linked to its run.
    param([string]$SetPath, [string]$Name)
    $batch = @(Get-SmtpMigrationBatches -SetPath $SetPath | Where-Object { $_.Name -eq $Name })
    if ($batch.Count -eq 0) { Show-Error "Batch '$Name' is no longer in the list."; return $false }
    if (-not $batch[0].FileExists) { Show-Error "The file of batch '$Name' has been deleted, so it cannot be checked."; return $false }
    Set-FormFromBatchSettings (Get-SmtpMigrationBatchSettings -SetPath $SetPath)
    $ui.UseCsvRadio.IsChecked = $true
    $ui.CsvBox.Text = [string]$batch[0].File
    $ui.Tabs.SelectedIndex = 0
    Write-Log "Batch $Name ($($batch[0].Accounts) account(s)): running the check. Nothing is changed until you apply."
    $ui.PreflightButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
    return [bool]($state.Batch -and [string]$state.Batch.Name -eq $Name)
}

function Show-BatchRun {
    # Shows a batch's run on the Undo page, where it can be previewed and undone.
    param([string]$BackupPath)
    if (-not $BackupPath -or -not (Test-Path -LiteralPath $BackupPath)) { Show-Message 'This run is no longer in the reports folder, so it cannot be shown or undone from here.' -Icon 'Warning'; return $false }
    $ui.BackupBox.Text = $BackupPath
    $ui.UndoTab.IsSelected = $true
    Update-RunHistory
    return $true
}

function Remove-BatchFile {
    # Deletes one batch's file (Recycle Bin). Asks first unless Settings says never to ask.
    param([string]$SetPath, $Batch, $Owner)
    if (-not $Batch) { return $false }
    if ([string]$script:AppSettings.RunDeleteConfirm -ne 'Never') {
        $text = "Delete the file of $($Batch.Name) ($($Batch.Accounts) account(s))?`n`nIt goes to the Recycle Bin. No account is changed, and runs and their backups are kept."
        if ($Batch.Pending) { $text += "`n`nThis batch has not been applied yet. Without the file it cannot be run from here." }
        if (-not (Confirm-Action -Text $text -Title 'Delete this batch file?' -OkText 'Delete the file' -Danger -Owner $Owner)) { return $false }
    }
    try { Remove-SmtpMigrationBatchFile -SetPath $SetPath -Name ([string]$Batch.Name); Write-Log "Deleted the file of batch $($Batch.Name)."; return $true }
    catch { Show-Error "Could not delete the batch file. $($_.Exception.Message)"; return $false }
}

function Use-WorkbookList {
    # Puts one list of an imported review workbook into steps 1 to 3: where it is changed, what
    # changes, the domains and the file. Nothing is checked or changed here.
    param($Result, $List)
    $settings = @{ Directory = [string]$List.Directory; Change = [string]$List.Change; UpdateUpn = [bool]$List.UpdateUpn }
    if ([string]$Result.OldDomain) { $settings['OldDomain'] = [string]$Result.OldDomain }
    if ([string]$Result.NewDomain) { $settings['NewDomain'] = [string]$Result.NewDomain }
    if ([bool]$List.UpdateUpn -and [string]$Result.UpnMode) { $settings['UpnMode'] = [string]$Result.UpnMode }
    Set-FormFromBatchSettings $settings
    $ui.UpnModeBox.IsEnabled = [bool]$ui.UpdateUpnBox.IsChecked
    $ui.UseCsvRadio.IsChecked = $true
    $ui.CsvBox.Text = [string]$List.File
    $ui.Tabs.SelectedIndex = 0
    Write-Log "Workbook list loaded: $($List.Label), $($List.Count) row(s). Connect to that directory and run the check. Nothing is changed until you apply."
}

function Show-WorkbookImport {
    # What an imported review workbook gave: one card per list with a button that loads it, and
    # the rows that were not imported with the reason. -NoShow returns the window (window test).
    param($Result, [switch]$NoShow)
    $d = New-DialogWindow -Title 'Review workbook' -Width 780 -Height 640
    $c = $Result.Counts
    $top = New-DialogHeading -Title 'Review workbook' -Intro "$($c.Rows) row(s) read: $($c.Yes) marked Yes, $($c.No) marked No, $($c.NotApplicable) with nothing to change, $($c.NotImported) to look at. Only rows marked Yes are in the lists below. Reading the workbook needs no connection, so it can be reviewed on any computer; to go on, load a list, connect to the directory it names, and run the check as usual."
    $top.Children[1].TextWrapping = 'Wrap'

    $scroll = New-Object System.Windows.Controls.ScrollViewer
    $scroll.VerticalScrollBarVisibility = 'Auto'
    $body = New-Object System.Windows.Controls.StackPanel
    $scroll.Content = $body
    $view = @{ Picked = $null; Buttons = @(); Result = $Result }
    $d.Tag = $view

    if (@($Result.Lists).Count -eq 0) {
        $card = New-GuiCard
        $card.Card.Margin = '0,0,0,10'
        $t = New-GuiText -Value 'No row in this workbook is marked Yes, so there is nothing to load yet.'
        $t.TextWrapping = 'Wrap'
        [void]$card.Panel.Children.Add($t)
        [void]$body.Children.Add($card.Card)
    }
    foreach ($list in @($Result.Lists)) {
        $card = New-GuiCard
        $card.Card.Margin = '0,0,0,10'
        $row = New-Object System.Windows.Controls.DockPanel
        $load = New-DialogButton 'Load this list' -Primary
        $load.ToolTip = 'Fills in steps 1 to 3 with this list. Nothing is checked or changed until you press Run check.'
        $load.Tag = @{ Dialog = $d; List = $list }
        $load.VerticalAlignment = 'Center'
        [System.Windows.Controls.DockPanel]::SetDock($load, 'Right')
        [void]$row.Children.Add($load)
        $text = New-Object System.Windows.Controls.StackPanel
        [void]$text.Children.Add((New-GuiText -Value "$($list.Label)" -Weight 'SemiBold' -Space '0,0,0,4'))
        $detail = "$($list.Count) row(s)."
        if ([string]$list.Change -eq 'UpnOnly') { $detail += ' These people keep their email address and get a new sign-in name.' }
        elseif ([bool]$list.UpdateUpn) { $detail += ' Sign-in names change too, except for the people marked No, who keep theirs.' }
        else { $detail += ' Sign-in names are not changed.' }
        $dt = New-GuiText -Value $detail -Brush 'B.Muted' -Space '0,0,12,4'
        $dt.TextWrapping = 'Wrap'
        [void]$text.Children.Add($dt)
        $ft = New-GuiText -Value (Split-Path -Leaf ([string]$list.File)) -Brush 'B.Muted' -Size 12 -Space '0,0,12,0'
        $ft.ToolTip = [string]$list.File
        [void]$text.Children.Add($ft)
        [void]$row.Children.Add($text)
        [void]$card.Panel.Children.Add($row)
        [void]$body.Children.Add($card.Card)
        $view.Buttons += $load
        $load.Add_Click({
                param($src, $e)
                $src.Tag.Dialog.Tag.Picked = $src.Tag.List
                $src.Tag.Dialog.Close()
            })
    }

    $heldRows = @($Result.NotImported)
    if ($heldRows.Count -gt 0) {
        $card = New-GuiCard
        $card.Card.Margin = '0,0,0,10'
        [void]$card.Panel.Children.Add((New-GuiText -Value "To look at: $($heldRows.Count) row(s)" -Weight 'SemiBold' -Space '0,0,0,6'))
        $shown = 0
        foreach ($h in $heldRows) {
            if ($shown -ge 8) { break }
            $shown++
            $line = New-GuiText -Value "$($h.Name) ($($h.Sheet), row $($h.Row)): $($h.Reason)" -Space '0,0,0,3'
            $line.TextWrapping = 'Wrap'
            [void]$card.Panel.Children.Add($line)
        }
        if ($heldRows.Count -gt $shown) { [void]$card.Panel.Children.Add((New-GuiText -Value "and $($heldRows.Count - $shown) more in the file." -Brush 'B.Muted' -Space '0,0,0,3')) }
        if ([string]$Result.NotImportedFile) {
            $openHeld = New-DialogButton 'Open the full list'
            $openHeld.HorizontalAlignment = 'Left'; $openHeld.Margin = '0,8,0,0'
            $openHeld.Tag = [string]$Result.NotImportedFile
            $openHeld.Add_Click({ param($src, $e) try { Start-Process -FilePath ([string]$src.Tag) } catch { Show-Error "Could not open the list: $($_.Exception.Message)" } })
            [void]$card.Panel.Children.Add($openHeld)
        }
        [void]$body.Children.Add($card.Card)
    }

    $footer = New-Object System.Windows.Controls.StackPanel
    $footer.Orientation = 'Horizontal'
    # Every row of the workbook as cards, with its decision. Files only: works without a connection.
    $allRows = @()
    if ($Result.PSObject.Properties['Rows']) { $allRows = @($Result.Rows) }
    if ($allRows.Count -gt 0) {
        $rowsButton = New-DialogButton 'View every row...'
        $rowsButton.ToolTip = 'Shows every row of the workbook with what was decided for it. Nothing is connected to, checked or changed.'
        $rowsButton.Margin = '0,0,8,0'
        $rowsButton.Tag = $allRows
        $rowsButton.Add_Click({
                param($src, $e)
                Show-RowsDialog -Heading 'Review workbook: every row' -Intro 'Every row of the workbook with what was decided for it. This is the workbook only: no directory was asked, and nothing is changed.' -Rows @($src.Tag) -ReportName 'Review workbook: every row'
            })
        [void]$footer.Children.Add($rowsButton)
        $view.RowsButton = $rowsButton
    }
    $folderButton = New-DialogButton 'Open folder'
    $folderButton.ToolTip = 'The folder that holds the lists made from this workbook.'
    $folderButton.Tag = [string]$Result.Folder
    $folderButton.Add_Click({ param($src, $e) try { Start-Process explorer.exe -ArgumentList "`"$([string]$src.Tag)`"" } catch { } })
    $close = New-DialogButton 'Close'
    $close.Margin = '8,0,0,0'
    $close.Tag = $d
    $close.Add_Click({ param($src, $e) $src.Tag.Close() })
    [void]$footer.Children.Add($folderButton)
    [void]$footer.Children.Add($close)
    $note = New-GuiText -Value 'The workbook itself is not changed.' -Brush 'B.Muted'
    Set-DialogFrame -Dialog $d -Top $top -Body $scroll -Footer $footer -FooterLeft $note

    if ($NoShow) { return $d }
    [void]$d.ShowDialog()
    if ($null -ne $view.Picked) { Use-WorkbookList -Result $Result -List $view.Picked }
}

function Import-WorkbookFile {
    # Reads a review workbook chosen with Browse and shows what it gave. Files only.
    param([string]$Path)
    try {
        Set-Status 'Reading the workbook...'
        $result = Import-SmtpMigrationReviewWorkbook -Path $Path -OutputRoot $ui.OutputBox.Text.Trim()
        Write-Log "Workbook read: $($result.Counts.Rows) row(s), $($result.Counts.Yes) marked Yes, $($result.Counts.NotImported) to look at. Lists saved in $($result.Folder)"
        Set-Status 'Workbook read.'
    }
    catch {
        Set-Status 'The workbook could not be read.'
        Show-Error "The workbook could not be read.`n`n$($_.Exception.Message)"
        return
    }
    $state.WorkbookRows = @($result.Rows)
    Show-WorkbookImport -Result $result
}

function Show-BatchManager {
    # The Batches window: every saved set of batches, what has happened to each batch, and the
    # buttons to check one, check the next, run failures again, mark, open, show its run, delete.
    # -NoShow returns the window without opening it (window test).
    param([string]$SetPath, [switch]$NoShow)
    $root = $ui.OutputBox.Text.Trim()
    $sets = @(Get-SmtpMigrationBatchSets -Root $root)
    if ($sets.Count -eq 0) {
        if ($NoShow) { return $null }
        Show-Message "There are no saved batches in:`n$root`n`nTo make some: run a check, then choose 'Save batch files...' under the list. They will appear here, ready to run one at a time."
        return
    }
    $d = New-DialogWindow -Title 'Batches' -Width 1000 -Height 660
    $dock = New-Object System.Windows.Controls.DockPanel

    $top = New-Object System.Windows.Controls.StackPanel
    [void]$top.Children.Add((New-GuiText -Value 'Batches' -Size 19 -Weight 'SemiBold' -Space '0,0,0,4'))
    [void]$top.Children.Add((New-GuiText -Value 'Run a migration in stages. Choose a batch and check it: the app loads its accounts with the same domains and options, and shows the list. You then apply it as usual, with the same backup and confirmation. Nothing here changes an account.' -Brush 'B.Muted' -Space '0,0,0,10'))
    $setBox = New-Object System.Windows.Controls.ComboBox
    $setBox.Name = 'BatchSetBox'
    $setBox.Margin = '0,0,0,8'
    foreach ($s in $sets) {
        $item = New-Object System.Windows.Controls.ComboBoxItem
        $item.Content = [string]$s.Label; $item.Tag = [string]$s.SetPath
        [void]$setBox.Items.Add($item)
    }
    [void]$top.Children.Add($setBox)
    $bar = New-Object System.Windows.Controls.ProgressBar
    $bar.Height = 8; $bar.Minimum = 0; $bar.Maximum = 1; $bar.Margin = '0,0,0,4'
    [void]$top.Children.Add($bar)
    $progress = New-GuiText -Value '' -Space '0,0,0,10'
    [void]$top.Children.Add($progress)

    $bottom = New-Object System.Windows.Controls.StackPanel
    [System.Windows.Controls.DockPanel]::SetDock($bottom, 'Bottom')
    $note = New-GuiText -Value '' -Brush 'B.Muted' -Space '0,8,0,0'
    $more = New-Object System.Windows.Controls.WrapPanel
    $more.Margin = '0,10,0,0'
    $main = New-Object System.Windows.Controls.StackPanel
    $main.Orientation = 'Horizontal'

    $grid = New-CardList
    $grid.Name = 'BatchGrid'

    $mk = { param($Text, $Tip, [switch]$Primary) $b = New-DialogButton $Text -Primary:$Primary; $b.ToolTip = $Tip; $b.Margin = '0,0,8,6'; $b }
    $checkButton = & $mk 'Check this batch' 'Loads this batch with its domains and options and runs the check. Nothing is changed.' -Primary
    $nextButton = & $mk 'Check the next one' 'Checks the first batch that has not been applied, skipped or marked done.'
    $retryButton = & $mk 'Run failures again...' 'Makes a new batch with only the accounts that failed in this batch''s last run.'
    $doneButton = & $mk 'Mark done' 'For a batch you handled outside this window. It then counts as done.'
    $skipButton = & $mk 'Mark skipped' 'Leaves this batch out. "Check the next one" passes over it.'
    $clearButton = & $mk 'Clear mark' 'Removes "done" or "skipped" so the batch is waiting again.'
    $runButton = & $mk 'Show its run' 'Opens this batch''s run on the Undo page, where you can preview and undo it.'
    $fileButton = & $mk 'Open file' 'Opens the batch''s CSV file.'
    $folderButton = & $mk 'Open folder' 'Opens the folder that holds these batch files.'
    $deleteButton = & $mk 'Delete file...' 'Deletes this batch''s file (Recycle Bin). Runs and their backups are kept.'
    foreach ($b in @($retryButton, $doneButton, $skipButton, $clearButton, $runButton, $fileButton, $folderButton, $deleteButton)) { [void]$more.Children.Add($b) }
    $close = New-DialogButton 'Close'
    foreach ($b in @($nextButton, $checkButton, $close)) { $b.Margin = '8,0,0,0'; [void]$main.Children.Add($b) }
    [void]$bottom.Children.Add($more)

    $view = @{ SetPath = ''; Rows = @(); Grid = $grid; SetBox = $setBox; Progress = $progress; Bar = $bar; Note = $note
        Check = $checkButton; Next = $nextButton; Retry = $retryButton; Done = $doneButton; Skip = $skipButton; Clear = $clearButton; Run = $runButton; File = $fileButton; Delete = $deleteButton }
    $d.Tag = $view

    $arm = {
        $row = $view.Grid.SelectedItem
        $view.Check.IsEnabled = [bool]($row -and $row.FileExists)
        $view.Retry.IsEnabled = [bool]($row -and $row.CanRetry)
        $view.Done.IsEnabled = [bool]($row -and $row.Mark -ne 'Done')
        $view.Skip.IsEnabled = [bool]($row -and $row.Mark -ne 'Skipped')
        $view.Clear.IsEnabled = [bool]($row -and $row.Mark)
        $view.Run.IsEnabled = [bool]($row -and $row.BackupPath)
        $view.File.IsEnabled = [bool]($row -and $row.FileExists)
        $view.Delete.IsEnabled = [bool]($row -and $row.FileExists)
        $view.Next.IsEnabled = (@($view.Rows | Where-Object { $_.Pending -and -not $_.Mark }).Count -gt 0)
    }
    $refresh = {
        param([string]$Keep)
        $rows = @()
        try { $rows = @(Get-SmtpMigrationBatches -SetPath $view.SetPath) } catch { $view.Note.Text = "Could not read this list of batches. $($_.Exception.Message)" }
        foreach ($r in $rows) {
            $status = [string]$r.Status
            $tone = ''
            if (@('Applied', 'Done (marked by you)') -contains $status) { $tone = 'good' }
            elseif (@('Partly failed', 'Failed') -contains $status) { $tone = 'bad' }
            elseif (@('Checked', 'Undone', 'Run deleted') -contains $status) { $tone = 'warn' }
            $bits = New-Object System.Collections.Generic.List[string]
            $bits.Add("$($r.Accounts) account(s)")
            if ([string]$r.When) { $bits.Add("last run $($r.When)") }
            if ([string]$r.Changed) { $bits.Add("$($r.Changed) changed") }
            if ([string]$r.Failed -and [string]$r.Failed -ne '0') { $bits.Add("$($r.Failed) failed") }
            if ([string]$r.Run) { $bits.Add("run folder $($r.Run)") }
            if (-not $r.FileExists) { $bits.Add('its file is no longer there') }
            Set-CardRowText -Row $r -Title ([string]$r.Name) -Line ($bits -join '     ') -Badge $status -Tone $tone
        }
        $view.Rows = $rows
        $view.Grid.ItemsSource = $rows
        $p = Get-SmtpMigrationBatchProgress -Batches $rows
        $view.Progress.Text = [string]$p.Text
        $view.Bar.Maximum = [Math]::Max(1, $p.Total)
        $view.Bar.Value = $p.Done + $p.Skipped
        $pick = @($rows | Where-Object { $_.Name -eq $Keep })
        if ($pick.Count -eq 0) { $pick = @($rows | Where-Object { $_.Pending -and -not $_.Mark }) }
        if ($pick.Count -gt 0) { $view.Grid.SelectedItem = $pick[0] }
        & $arm
    }
    $mark = {
        param([string]$Mark)
        $row = $view.Grid.SelectedItem
        if (-not $row) { return }
        try { Set-SmtpMigrationBatchMark -SetPath $view.SetPath -Name ([string]$row.Name) -Mark $Mark; & $refresh ([string]$row.Name) }
        catch { $view.Note.Text = "Could not save the mark. $($_.Exception.Message)" }
    }
    $check = {
        param($Row)
        if (-not $Row) { return }
        if ($state.Preflight -and -not $state.Results -and -not (Confirm-Action -Text "The list on the Migrate page has been checked but not applied. Checking $($Row.Name) replaces it.`n`nNothing is lost: its backup and reports stay in the reports folder." -Title 'Replace the current list?' -OkText "Check $($Row.Name)" -Kind 'Question' -Owner $d)) { return }
        $d.Tag.Started = [string]$Row.Name
        $d.Close()
    }

    $setBox.Add_SelectionChanged({
            $item = $view.SetBox.SelectedItem
            if (-not $item) { return }
            $view.SetPath = [string]$item.Tag
            $view.Note.Text = "Files: $(Split-Path -Parent $view.SetPath)"
            & $refresh ''
        })
    $grid.Add_SelectionChanged({ & $arm })
    $grid.Add_MouseDoubleClick({ if ($view.Grid.SelectedItem -and $view.Check.IsEnabled) { & $check $view.Grid.SelectedItem } })
    $checkButton.Add_Click({ & $check $view.Grid.SelectedItem })
    $nextButton.Add_Click({ & $check (@($view.Rows | Where-Object { $_.Pending -and -not $_.Mark }) | Select-Object -First 1) })
    $doneButton.Add_Click({ & $mark 'Done' })
    $skipButton.Add_Click({ & $mark 'Skipped' })
    $clearButton.Add_Click({ & $mark '' })
    $retryButton.Add_Click({
            $row = $view.Grid.SelectedItem
            if (-not $row) { return }
            try { $new = New-SmtpMigrationBatchRetry -SetPath $view.SetPath -Name ([string]$row.Name); Write-Log "Made batch $new from the failures of $($row.Name)."; & $refresh $new }
            catch { $view.Note.Text = [string]$_.Exception.Message }
        })
    $runButton.Add_Click({
            $row = $view.Grid.SelectedItem
            if ($row -and (Show-BatchRun ([string]$row.BackupPath))) { $d.Close() }
        })
    $fileButton.Add_Click({ $row = $view.Grid.SelectedItem; if ($row) { try { Start-Process -FilePath ([string]$row.File) } catch { $view.Note.Text = "Could not open the file. $($_.Exception.Message)" } } })
    $folderButton.Add_Click({ try { Start-Process explorer.exe -ArgumentList "`"$(Split-Path -Parent $view.SetPath)`"" } catch { } })
    $deleteButton.Add_Click({ $row = $view.Grid.SelectedItem; if ($row -and (Remove-BatchFile -SetPath $view.SetPath -Batch $row -Owner $d)) { & $refresh '' } })
    $close.Add_Click({ $d.Close() })

    # The list and the buttons that act on the selected batch share a card; the main buttons are in the footer.
    [void]$dock.Children.Add($bottom)
    [void]$dock.Children.Add($grid)
    Set-DialogFrame -Dialog $d -Top $top -Body $dock -Footer $main -FooterLeft $note

    $first = 0
    for ($i = 0; $i -lt $sets.Count; $i++) { if ($SetPath -and [string]$sets[$i].SetPath -eq $SetPath) { $first = $i } }
    $setBox.SelectedIndex = $first
    if ($NoShow) { return $d }
    [void]$d.ShowDialog()
    # The check runs after the window has closed, on the Migrate page where its result shows.
    if ($view.ContainsKey('Started')) { [void](Start-BatchCheck -SetPath $view.SetPath -Name ([string]$view.Started)) }
}

function Get-NamesSummary {
    # "12 name(s), 1 note line" for the list of typed names (lines starting with # are notes).
    param([string]$Text)
    $lines = @(([string]$Text -split "`r?`n") | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $notes = @($lines | Where-Object { $_.StartsWith('#') }).Count
    $names = $lines.Count - $notes
    $summary = "$names name(s)"
    if ($notes) { $summary += ", $notes note line(s) starting with #" }
    return $summary
}

function Get-LineNumberText {
    param([string]$Text)
    $count = @(([string]$Text) -split "`n").Count
    return ((1..([Math]::Max(1, $count))) -join "`r`n")
}

function Show-NamesEditor {
    # The list of names in a large, resizable window with line numbers and a count.
    # Returns the edited text on Done, nothing on Cancel. -NoShow returns the window (window test).
    param([string]$Text, [string]$Title = 'Accounts to change', [string]$Intro, [switch]$NoShow)
    $d = New-DialogWindow -Title $Title -Width 900 -Height 640
    $d.ResizeMode = 'CanResizeWithGrip'
    if (-not $Intro) { $Intro = 'One per line: logon name, display name, group name or email address. Lines starting with # are notes and are ignored. Paste from Excel or a text file.' }
    $top = New-DialogHeading -Title $Title -Intro $Intro
    $buttons = New-Object System.Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'
    $cancel = New-DialogButton 'Cancel'
    $done = New-DialogButton 'Done' -Primary
    [void]$buttons.Children.Add($cancel); [void]$buttons.Children.Add($done)
    $count = New-GuiText -Value (Get-NamesSummary $Text) -Weight 'SemiBold'
    $count.VerticalAlignment = 'Center'

    $body = New-Object System.Windows.Controls.DockPanel
    $numbers = New-Object System.Windows.Controls.TextBox
    $numbers.IsReadOnly = $true; $numbers.Focusable = $false; $numbers.IsTabStop = $false
    $numbers.FontFamily = 'Consolas'; $numbers.FontSize = 13
    $numbers.MinWidth = 44; $numbers.TextAlignment = 'Right'
    $numbers.VerticalContentAlignment = 'Top'
    $numbers.VerticalScrollBarVisibility = 'Hidden'; $numbers.HorizontalScrollBarVisibility = 'Hidden'
    $numbers.BorderThickness = '0'; $numbers.Margin = '0,1,4,18'
    $numbers.Background = [System.Windows.Media.Brushes]::Transparent
    $numbers.SetResourceReference([System.Windows.Controls.Control]::ForegroundProperty, 'B.Muted')
    $numbers.Text = Get-LineNumberText $Text
    [System.Windows.Controls.DockPanel]::SetDock($numbers, 'Left')
    $box = New-Object System.Windows.Controls.TextBox
    $box.AcceptsReturn = $true; $box.AcceptsTab = $false
    $box.FontFamily = 'Consolas'; $box.FontSize = 13
    $box.TextWrapping = 'NoWrap'
    $box.VerticalContentAlignment = 'Top'
    $box.VerticalScrollBarVisibility = 'Visible'; $box.HorizontalScrollBarVisibility = 'Visible'
    $box.Text = [string]$Text
    [void]$body.Children.Add($numbers); [void]$body.Children.Add($box)

    $d.Tag = @{ Box = $box; Numbers = $numbers; Count = $count; Result = $null }
    $box.Tag = $d.Tag
    $box.Add_TextChanged({
            param($src, $e)
            $src.Tag.Count.Text = Get-NamesSummary $src.Tag.Box.Text
            $src.Tag.Numbers.Text = Get-LineNumberText $src.Tag.Box.Text
        })
    # The numbers follow the text as it scrolls.
    $box.AddHandler([System.Windows.Controls.ScrollViewer]::ScrollChangedEvent, [System.Windows.Controls.ScrollChangedEventHandler] { param($src, $e) if ($src.Tag) { $src.Tag.Numbers.ScrollToVerticalOffset($e.VerticalOffset) } })
    $done.Add_Click({ $d.Tag.Result = [string]$d.Tag.Box.Text; $d.Close() })
    $cancel.Add_Click({ $d.Close() })

    Set-DialogFrame -Dialog $d -Top $top -Body $body -Footer $buttons -FooterLeft $count
    if ($NoShow) { return $d }
    $d.Add_ContentRendered({ [void]$d.Tag.Box.Focus(); $d.Tag.Box.CaretIndex = $d.Tag.Box.Text.Length })
    [void]$d.ShowDialog()
    return $d.Tag.Result
}

function Switch-RowSelection {
    # Returns $true when the click was used to deselect the row (the caller then marks the
    # event handled). Ctrl/Shift clicks and the second click of a double-click keep their
    # normal meaning.
    param($RowElement, [int]$ClickCount = 1, [bool]$Modifier = $false)
    if ($null -eq $RowElement -or $ClickCount -ne 1 -or $Modifier -or -not $RowElement.IsSelected) { return $false }
    $RowElement.IsSelected = $false
    return $true
}

function Get-ClickedGridRow {
    # The DataGridRow under a mouse event's source, or $null (headers, scroll bars, empty space).
    param($Source)
    $o = $Source
    while ($null -ne $o -and $o -is [System.Windows.Media.Visual]) {
        if ($o -is [System.Windows.Controls.DataGridRow]) { return $o }
        if ($o -is [System.Windows.Controls.Primitives.ButtonBase] -or $o -is [System.Windows.Controls.Primitives.ScrollBar] -or $o -is [System.Windows.Controls.Primitives.DataGridColumnHeader]) { return $null }
        $o = [System.Windows.Media.VisualTreeHelper]::GetParent($o)
    }
    return $null
}

function Enable-RowToggle {
    param($Grid)
    $Grid.Add_PreviewMouseLeftButtonDown({
            param($from, $e)
            $mods = [System.Windows.Input.Keyboard]::Modifiers
            $held = (($mods -band [System.Windows.Input.ModifierKeys]::Control) -ne 0) -or (($mods -band [System.Windows.Input.ModifierKeys]::Shift) -ne 0)
            $rowElement = Get-ClickedGridRow $e.OriginalSource
            if (Switch-RowSelection -RowElement $rowElement -ClickCount $e.ClickCount -Modifier $held) { $e.Handled = $true }
        })
}

# -----------------------------------------------------------------------------
# Wiring (called once by the main script, after the window is loaded from XAML)
# -----------------------------------------------------------------------------

function Initialize-GuiExtras {
    Initialize-ConfirmTicks

    # Help: the header button, every "?" button (its Tag is the topic) and Settings.
    $ui.GuideButton.Add_Click({ Show-HelpGuide -Key 'welcome' })
    foreach ($name in @($script:XamlNames | Where-Object { $_ -like 'HelpTip*' })) {
        $ui[$name].Add_Click({ param($src, $e); Show-HelpGuide -Key ([string]$src.Tag) })
    }
    $ui.OpenGuideButton.Add_Click({ Show-HelpGuide -Key 'welcome' })

    # How to fix.
    $ui.FixButton.Add_Click({ Show-FixDialog })
    $ui.PlanGrid.Add_MouseDoubleClick({ if ($ui.PlanGrid.SelectedItem -and $state.Preflight -and -not $state.Busy) { Show-FixDialog } })
    $ui.PlanGrid.Add_SelectionChanged({ $ui.FixButton.IsEnabled = ($null -ne $ui.PlanGrid.SelectedItem) })

    # Click a selected row again to deselect it.
    foreach ($name in @('PlanGrid', 'RollbackGrid', 'ToolsGrid')) { Enable-RowToggle $ui[$name] }

    # Logs and lists: copy and save.
    $ui.CopyLogButton.Add_Click({ Copy-TextToClipboard ([string]$ui.LogBox.Text) 'the activity log' })
    $ui.SaveLogButton.Add_Click({ try { Save-ActivityLog } catch { Show-Error "Could not save the log: $($_.Exception.Message)" } })
    $ui.CopyRowsButton.Add_Click({
            $picked = @($ui.PlanGrid.SelectedItems)
            if ($picked.Count -eq 0) { $picked = @($ui.PlanGrid.Items) }
            if ($picked.Count -eq 0) { Set-Status 'There are no rows to copy yet.' 0; return }
            Copy-TextToClipboard (ConvertTo-TabText $picked) "$($picked.Count) row(s)"
        })
    $ui.UndoCopyButton.Add_Click({
            $picked = @($ui.RollbackGrid.SelectedItems)
            if ($picked.Count -eq 0) { $picked = @($ui.RollbackGrid.Items) }
            if ($picked.Count -eq 0) { Set-Status 'There are no rows to copy yet.' 0; return }
            Copy-TextToClipboard (ConvertTo-TabText $picked) "$($picked.Count) row(s)"
        })

    # Notices: send through Microsoft 365.
    $ui.SendNoticesButton.Add_Click({
            if (-not $state.Preflight) { return }
            $rows = $(if ($state.Results) { $state.Results } else { $state.Preflight.Plan })
            if (@(Get-SmtpMigrationUserNoticeList -Rows @($rows)).Count -eq 0) { Show-Message 'No account is marked to change, so there is nobody to notify.'; return }
            # Nothing has to be saved first: the wording is asked for once and then remembered for this check.
            if (-not $state.NoticeOptions) {
                $opts = Show-NoticeOptions -Rows $rows
                if ($null -eq $opts) { return }
                $state.NoticeOptions = $opts
                Update-ApplyState
            }
            Show-SendNotices -Rows $rows -Options $state.NoticeOptions -About (Get-AnnouncementDomains) -Mode 'Notice'
        })

    # Reports.
    $ui.ReportButton.Add_Click({ Show-ReportBuilder -Preferred $(if ($state.Results) { 'Apply: results' } else { 'Check: every account' }) })
    $ui.UndoReportButton.Add_Click({ Show-ReportBuilder -Preferred $(if ($state.RollbackResults) { 'Undo: results' } else { 'Undo: preview' }) })
    $ui.ReportOrgBox.Text = [string]$script:AppSettings.ReportOrganization
    $ui.ReportOrgBox.Add_LostFocus({ Save-ReportOrganization $ui.ReportOrgBox.Text.Trim() })

    # Sync server and comparison.
    $ui.DetectSyncButton.Add_Click({
            Invoke-Guarded 'Could not look for the Entra Connect server.' {
                $found = @(Invoke-SyncServerDetection)
                if ($found.Count -gt 1) {
                    Show-RowsDialog -Heading 'Entra Connect servers found' -Intro 'The first one is filled in. If that is not the active sync server, type the right name in the box.' -Rows $found -ReportName 'Entra Connect servers found'
                }
                elseif ($found.Count -eq 0) {
                    Show-Message "No Entra Connect server was found automatically.`n`nType its name in the box, or leave it blank: the next automatic sync (usually within 30 minutes) picks up the changes."
                }
            }
        })
    $ui.ReconcileButton.Add_Click({
            Invoke-Guarded 'The comparison failed.' {
                $result = Invoke-Reconciliation
                if ($result) {
                    $ok = @($result | Where-Object { $_.Status -eq 'OK' }).Count
                    Show-RowsDialog -Heading 'Microsoft 365 comparison' -Rows $result -ReportName 'Microsoft 365 comparison' `
                        -Intro "$ok of $(@($result).Count) account(s) match. Rows marked WARN usually mean the directory sync has not run yet: run a delta sync and compare again. Nothing was changed."
                }
            }
        })

    # Confirmation style.
    if (Test-TickConfirm) { $ui.ConfirmTickRadio.IsChecked = $true } else { $ui.ConfirmTypedRadio.IsChecked = $true }
    Set-ConfirmStyle $(if (Test-TickConfirm) { 'Tick' } else { 'Typed' })
    $pickStyle = {
        $style = $(if ($ui.ConfirmTickRadio.IsChecked) { 'Tick' } else { 'Typed' })
        if ([string]$script:AppSettings.ConfirmStyle -ne $style) {
            $script:AppSettings.ConfirmStyle = $style
            Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings
            Set-ConfirmStyle $style
            Write-Log "Confirmations now use $(if ($style -eq 'Tick') { 'a tick box' } else { 'a typed word' })."
        }
    }
    $ui.ConfirmTickRadio.Add_Click($pickStyle)
    $ui.ConfirmTypedRadio.Add_Click($pickStyle)
}

function Show-FirstRunGuide {
    # Opens the guide once, the first time the app is used.
    if ([string]$script:AppSettings.GuideSeen -eq '1') { return }
    $script:AppSettings.GuideSeen = '1'
    Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings
    Show-HelpGuide -Key 'welcome'
}
