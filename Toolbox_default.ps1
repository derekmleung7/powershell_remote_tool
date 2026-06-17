Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName System.Windows.Forms

#Get-Runspace | where {$_.RunspaceAvailability -ne “Busy”} | foreach {$_.Dispose()}

# =================================
#          START VARIABLES              
# =================================
$syncHash = [hashtable]::Synchronized(@{})
$syncHash.task = 0
$syncHash.maxThreads = 100

# Dummy File Locations
$syncHash.appPath = "C:\Users\Derek\Documents\Repos\powershell_remote_tool\library"
$syncHash.logonPath = "\\Logons.accdb"
$syncHash.userPath = "\\User_Logons"
$syncHash.compPath = "\\Computer_Logons"


$syncHash.darkBG = '#FF202020'
$syncHash.darkFG = '#FF2C2C2C'
$syncHash.liteBG = '#FFFFFFFF'
$syncHash.liteFG = '#FFDDDDDD'

# =================================
#    RUNSPACE SCRIPTBLOCK START
# =================================
$ScriptBlock = {
    # =================================
    #             WPF GUI
    # =================================
$inputXML = @"
<Window x:Class="MainWindow"
        xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        xmlns:d="http://schemas.microsoft.com/expression/blend/2008"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:local="clr-namespace:WpfApp1"
        mc:Ignorable="d"
        Title="Remote Execution Toolbox" Height="600" Width="620" IsTabStop="False" ResizeMode="CanMinimize">
    <DockPanel>
        <Menu DockPanel.Dock="Top">
            <MenuItem x:Name="menu_theme" Header="Theme" IsEnabled="False" Visibility="Collapsed"/>
            <MenuItem Header="v2C" IsEnabled="False"/>
            <MenuItem Header="Software Path:" IsEnabled="False" />
            <TextBox x:Name="input_repo" Width="240" Height="23" BorderThickness="2,2,2,2"/>
        </Menu>
        <Grid>
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="10" />
                <ColumnDefinition Width="182" />
                <ColumnDefinition Width="182" />
                <ColumnDefinition Width="*" />
                <ColumnDefinition Width="10" />
            </Grid.ColumnDefinitions>
            <Grid.RowDefinitions>
                <RowDefinition Height="*" />
                <RowDefinition Height="10" />
            </Grid.RowDefinitions>
            <!-- COLUMN 1 -->
            <StackPanel Grid.Column="1" Margin="0,0,10,0">
                <TextBlock Text="Info Lookup" HorizontalAlignment="Center" FontSize="18" FontWeight="Bold" Margin="1"/>
                <TextBlock x:Name="txt_user_warning" HorizontalAlignment="Center" Foreground="Red"/>
                <Grid>
                    <TextBox x:Name="input_user" Height="28" FontSize="16" BorderThickness="2,2,2,2" BorderBrush="#FF3C3D40"/>
                    <TextBlock x:Name="txt_user_label" Text="Name / EDIPI" FontSize="16" Foreground="#FF757575" IsHitTestVisible="False" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                </Grid>
                <Button x:Name="btn_user" Content="User Info" FontSize="16" Height="30" IsEnabled="False" Margin="0,5,0,0"/>
                <Button x:Name="btn_user_history" Content="Logon History" FontSize="16" Height="30" IsEnabled="False" Margin="0,5,0,0"/>
                <TextBlock x:Name="txt_comp_warning" HorizontalAlignment="Center" Foreground="Red" Margin="0,10,0,0"/>
                <Grid>
                    <TextBox x:Name="input_comp" FontSize="16" BorderThickness="2,2,2,2" BorderBrush="#FF3C3D40" Height="28"/>
                    <TextBlock x:Name="txt_comp_label" HorizontalAlignment="Center" FontSize="16" Foreground="#FF757575" IsHitTestVisible="False" Text="Computer Name" VerticalAlignment="Center"/>
                </Grid>
                <Button x:Name="btn_comp" Content="Computer Info" FontSize="16" Height="30" IsEnabled="False" Margin="0,5,0,0"/>
                <Button x:Name="btn_comp_history" Content="Logon History" FontSize="16" Height="30" IsEnabled="False" Margin="0,5,0,0"/>
                <Button x:Name="btn_LAPS" Content="LAPS Password" FontSize="16" Height="30" IsEnabled="False" Foreground="#FFA01DA7" FontWeight="Bold" Margin="0,5,0,0"/>
                <Image x:Name="pic_97cs" Height="175" Width="175" VerticalAlignment="Bottom" Margin="0,30,0,0"/>
            </StackPanel>
            <Rectangle Grid.Column="1" Stroke="Black" Width="3" StrokeThickness="2" HorizontalAlignment="Right" />
            <!-- COLUMN 2 -->
            <Grid Grid.Column="2" Margin="8,0,0,0" >
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="*"/>
                    <RowDefinition Height="Auto"/>
                </Grid.RowDefinitions>
                <StackPanel x:Name="stack_progress" Grid.Row="0"/>
                <TextBlock Text="Target Computers:" FontSize="18" Grid.Row="1" Margin="0,1,0,0" FontWeight="Bold"/>
                <TextBox x:Name="input_computers"  Grid.Row="2" AcceptsReturn="True" Margin="0,2,0,5" VerticalScrollBarVisibility="Auto" FontSize="14"/>
                <Button x:Name="btn_programs" Content="Programs" Grid.Row="3" HorizontalAlignment="Left" Width="85" FontSize="16" Foreground="#FFA01DA7" FontWeight="Bold"/>
                <Button x:Name="btn_updates" Content="Updates" Grid.Row="3" HorizontalAlignment="Right" Width="85" FontSize="16" Foreground="#FFA01DA7" FontWeight="Bold"/>
            </Grid>
            <!-- COLUMN 3 -->
            <Grid Grid.Column="3" Margin="7,5,0,0">
                <Grid.RowDefinitions>
                    <RowDefinition Height="*"/>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                </Grid.RowDefinitions>
                <TextBlock Grid.Row="0" x:Name="txt_software_warning" Foreground="Red" HorizontalAlignment="Right" Margin="0,2,3,0"/>
                <TabControl Grid.Row="0" x:Name="tabs_softwares">
                    <TabItem x:Name="tab_info" Header="Info">
                        <Grid>
                            <TextBlock TextWrapping="Wrap" FontSize="14"><Run Text="&#xA;Enter path to alternate software repository in menu bar."/><LineBreak/><Run/><LineBreak/><Run/><LineBreak/><Run Text="Hover over software checkboxes for version number in tooltip.&#xA;"/><LineBreak/><LineBreak/><Run Text="To add software into toolbox, ensure folders have the following:"/><LineBreak/><Run Text="&#xA;1) install.cmd"/><LineBreak/><Run Text="2) softwareversion.txt&#xA;3) uninstall.cmd"/></TextBlock>
                        </Grid>
                    </TabItem>
                    <TabItem x:Name="tab_install" Header="Install">
                        <Grid>
                            <ScrollViewer Height="Auto" VerticalScrollBarVisibility="Hidden" Width="Auto">
                                <StackPanel x:Name="stack_install" Height="Auto" Width="Auto"/>
                            </ScrollViewer>
                        </Grid>
                    </TabItem>
                    <TabItem x:Name="tab_uninstall" Header="Uninstall">
                        <Grid>
                            <ScrollViewer Height="Auto" VerticalScrollBarVisibility="Hidden" Width="Auto" >
                                <StackPanel x:Name="stack_uninstall" Height="Auto" Width="Auto"/>
                            </ScrollViewer>
                        </Grid>
                    </TabItem>
                </TabControl>
                <Grid Grid.Row="1" Margin="0,5,0,0">
                    <Button x:Name="btn_preset" Content="Preset" FontSize="16" HorizontalAlignment="Left" Width="104"/>
                    <Button x:Name="btn_deselect" Content="Deselect All" FontSize="16" HorizontalAlignment="Right" Width="104"/>
                </Grid>
                <Button x:Name="btn_go" Content="Go" FontSize="18" Grid.Row="2" Height="50" Margin="0,5,0,0" Foreground="#FFA01DA7" FontWeight="Bold" BorderThickness="3,3,3,3">
                    <Button.Resources>
                        <Style TargetType="{x:Type Border}">
                            <Setter Property="CornerRadius" Value="20"/>
                        </Style>
                    </Button.Resources>
                </Button>
                <Rectangle Grid.Row="3" Height="2" Stroke="Black" Margin="0,5,0,0" StrokeThickness="2" Visibility="Collapsed"/>
                <Button Grid.Row="4" Margin="0,5,0,0" x:Name="btn_browse" Content="Browse for file..." FontSize="16" IsEnabled="False" Visibility="Collapsed"/>
                <CheckBox Grid.Row="5" HorizontalAlignment="Center" Margin="0,5,0,0" x:Name="ckb_folder" Content="Copy containing folder?" IsEnabled="False" Visibility="Collapsed"/>
            </Grid>
        </Grid>
    </DockPanel>
</Window>
"@

[xml]$XAML = $inputXML -replace 'mc:Ignorable="d"','' -replace "x:N",'N' -replace '^<Win.*', '<Window'
$reader = (New-Object System.Xml.XmlNodeReader $xaml)
$syncHash.Window=[Windows.Markup.XamlReader]::Load($reader)

# Get named controls
$xaml.SelectNodes("//*[@Name]") | foreach {
    $syncHash[$_.Name] = $syncHash.Window.FindName($_.Name)
}

# Display emblem
$base64 = "/9j/4AAQSkZJRgABAQEAYABgAAD/4QAiRXhpZgAATU0AKgAAAAgAAQESAAMAAAABAAEAAAAAAAD/2wBDAAIBAQIBAQICAgICAgICAwUDAwMDAwYEBAMFBwYHBwcGBwcICQsJCAgKCAcHCg0KCgsMDAwMBwkODw0MDgsMDAz/2wBDAQICAgMDAwYDAwYMCAcIDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAz/wAARCAIfAiEDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD9/KKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKralqQ09U+QuXz3x0rmtY1yz8O6XNfX91b2Vnar5ks87rHFCv95mb5VoA6bT74Xtr5hAUqcN6VkajcxwQ4llWIwLhxIdqlQTz1P+TX5r/t6f8AByx8HP2YWvtC8AI3xR8XW++JxYPs0yzf7u2W4/i+b+FNzV+On7ZX/Bbj9oD9tSa5tNY8YXHhvw3cM23RPDrNZ223+67r+8l/76WgD+qLQfEVj4ttPtOm3ttqUDSPF5ttKsyOwba67l/u12Ffyo/8EdP+CyXiT/gmj8Shp2ty6l4h+FGuXXm6vpYdpZdLdvvXltubduXdudP4vmb71f0x/Br4xeHfj/8ADXRvFvhHVbTXPD2uW63Fjd2r+ZHMjLn+H+IfxLQB6XRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAVmf28/wDzzX+717+v09v1rk/in8UPD/wW8F6p4j8V6xY6FoOko095e3cixwwovseK/CX/AIKtf8HLHiD4xT6l4J+AtxdeG/DDL5E/icfLqOpf3vs6/wDLKJv7/wB6gD9JP+Cj/wDwXI+EP/BPTT7nTHvV8Z+Pgn7jw9pU6s8Lf9Npfuxf7Qb5q/BH9vz/AILBfGb/AIKA63cw+JfEE2j+E97eR4b0qVoNPVf4fN27Wm/4FXy/qmrXGtapc3lzNJPd3krTzzyM0ktw7NuZnZvmZm/vVWoAX/lmq/d2/KoC/Ltof7xpKKAFX5Gz834fLX23/wAEb/8Agsd4h/4Jm/EZNL1c32t/CXWrpX1fSI2Zm0l2b5ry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igAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAoornNT1OKwhkmklS3hjXczswVQvPzMQBt60AdHRXyN8Xv+CxH7M3wL8QS6V4j+MPg+21KH5Xt4LxbmSP/AHtm7bWR4B/4Lj/srePtdt7DTPjT4Tivrl/LiW6na28w/wC8/wAtAH2hRXHeGPEuneNtHt7/AEe+tNUsbpd8M9rIJopF/wBkr8rV2NABRRXMz3Cwpl2IXG7J/hH97/d/2qAOmor5X+OH/BXr9nj9nnXpNK8W/F/wjp+pKu2S0jvBcSg4xjam6uV8B/8ABcL9lT4ja5b6bp/xn8Jpe3j+VBHdztbeY393c67aAPtKiuP8PeKbDxjo1vf6Xf22p2Nyu6G4tphNC6/7JX5TXQQpG0rBXDHYpXevyk4A/IggEUAaFFFVryePCAvFhvmG5N+ffg0AWaK+TvFf/BXn9m3wT8Ybv4f6n8XvCtn4pstTOkTWEs+0xXXmeX5ZP3d275a+kNMlWceYhR42jLEn7vT8/wAuaAOhoorkfEPiOy8NaLe6rqNzb2On2ED3F1cTN5cdvEi7mYkfwqtAHXUV8vfAX/gqh8A/2o/iYngjwF8TvDviTxK0Us8dhay/PIiY3MP++v1r6P8AD3/Lb738PX8aANKiivO/ix8WPDfwL+HeqeLfF2sWPh/w3oqebe6heP5cFuu5VXc3/AqAPRKK+Lx/wXS/ZMkTaPj34GI6bPt5xWj4V/4LS/ss+NddtdL0346eA7i9uTtijOpBPMOMfeb2oA+v6K43wx4y03x3o1vqWjapZarYzfNDc2k6zxtzn7y+9dPZakk1iJMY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"
$bitmap = New-Object System.Windows.Media.Imaging.BitmapImage 
$bitmap.BeginInit() 
$bitmap.StreamSource = [System.IO.MemoryStream][System.Convert]::FromBase64String($base64)
$bitmap.EndInit()
$bitmap.Freeze()
$syncHash.pic_97cs.Source = $bitmap

    # =================================
    #    CHECK CREDENTIALS / DOMAIN
    # =================================
if (!([Security.Principal.WindowsIdentity]::GetCurrent().Groups -contains 'S-1-5-32-544')) {
    $syncHash.btn_go.Content = "Need Admin Rights"
    $syncHash.btn_go.IsEnabled = $false
    $syncHash.btn_programs.IsEnabled = $false
    $syncHash.btn_updates.IsEnabled = $false
} else {
    $syncHash.elevated = $true
}

$adobj = ([adsisearcher]"Samaccountname=$env:Username").findone()

if ($env:USERDNSDOMAIN -NE "DOMAIN") {
    $syncHash.classified = $true
    $syncHash.btn_LAPS.Visibility = 'Collapsed'
    $syncHash.btn_user_history.Visibility = 'Collapsed'
    $syncHash.btn_comp_history.Visibility = 'Collapsed'
} elseif ($adobj.properties.o -notmatch '97 CS') {
    $syncHash.btn_user_history.Visibility = 'Collapsed'
    $syncHash.btn_comp_history.Visibility = 'Collapsed'
}

    # =================================
    #              MENU
    # =================================
$syncHash.menu_theme.add_Click({  
})

$syncHash.input_repo.Text = $syncHash.appPath
if (Test-Path $syncHash.appPath) {$syncHash.input_repo.BorderBrush = '#FF00C800'}
else {$syncHash.input_repo.BorderBrush = '#FFFF0000'}

$syncHash.input_repo.add_KeyDown({
    if ($_.Key -eq 'Enter') {
        if (Test-Path $this.Text) {
            $this.BorderBrush = '#FF00C800'
            $syncHash.appPath = $this.Text
            $syncHash.install_loaded = $false
            $syncHash.uninstall_loaded = $false
            $syncHash.stack_install.Children.clear()
            $syncHash.stack_uninstall.Children.clear()
        } else {
            $this.BorderBrush = '#FFFF0000'
        }
        $syncHash.tab_info.Focus()
    } else {
        $this.BorderBrush = '#FFABADB3'
    }
})

    # =================================
    #              USER 
    # =================================
function Print-User {
    # Display user info in notepad    
    $user = $syncHash.user

    $sam     = $user.samaccountname
    $display = $user.displayname
    $base    = $user.l
    $enabled = !($user.useraccountcontrol[0] -band 2)
    $locked  = [bool]($user.useraccountcontrol[0] -band 16)
    $UPN     = $user.userprincipalname
    $login   = [datetime]::FromFileTime($user.lastlogon[0])
    $ia      = $user.iatrainingdate
    $email   = $user.mail
    $phone   = $user.telephonenumber
    $secGrps = ($user.memberof | where { $_ -match "Security Groups" }    | sort) -replace "CN=(.*?),OU.*",'$1' -join "`n"
    $disGrps = ($user.memberof | where { $_ -match "Distribution Lists" } | sort) -replace "CN=(.*?),OU.*",'$1' -join "`n"
    $admGrps = ($user.memberof | where { $_ -match "Administrative Groups" }       | sort) -replace "CN=(.*?),OU.*",'$1' -join "`n"
    $desc    = $user.description
                    
    $output = @"
$sam
$display
$base

Enabled: $enabled
Locked : $locked
UPN    : $UPN

Last Login: $login
IATraining: $ia

$email
$phone

=== DISTRO LISTS ===
$disGrps

=== SECURITY GROUPS ===
$secGrps

=== ADMIN GROUPS ===
$admGrps

== Description ==
$desc

Use Save As... to save this file.
"@
    
    $txtPath = "$([Environment]::GetFolderPath('Desktop'))\UserSearch.txt"
    $output | Set-Content -path $txtPath
    start notepad $txtPath
}
        # =================================
        # USER INPUT TEXT BOX
        # =================================
$syncHash.input_user.add_TextChanged({
    if ($syncHash.user) {
        $syncHash.user = $null
        $syncHash.btn_user.IsEnabled = $false
        $syncHash.btn_user_history.IsEnabled = $false
        $syncHash.txt_user_warning.Text = ""
    }
})
$syncHash.input_user.add_KeyDown({
    if ($_.Key -eq "Enter" -and $this.Text) {
        $syncHash.txt_user_warning.Text = "Searching...."
        [System.Windows.Forms.Application]::DoEvents()

        <#
        #Create runspace and pass any needed variables
        $Runspace = [runspacefactory]::CreateRunspace()
        #$Runspace.ApartmentState = "STA"
        #$Runspace.ThreadOptions = "ReuseThread"
        $Runspace.Open()
        $Runspace.SessionStateProxy.SetVariable("syncHash",$syncHash)
        #>

        $ScriptBlock = {
            Param($in)
                        
            # Handles 2 word search of first last or last first
            if ($in -match "^([a-zA-Z]*)\s([a-zA-Z]*)$") {
                $first = "$($matches[1])*"
                $last  = "$($matches[2])*"

                $Searcher = [adsisearcher]"(&(objectCategory=person)(objectClass=User)(|(&(givenname=$first)(sn=$last))(&(givenname=$last)(sn=$first))))"
            # Handles the rest (search by edipi / display name)
            } else {
                $in = "$in*"
                $Searcher = [adsisearcher]"(&(objectCategory=person)(objectClass=User)(|(samaccountname=$in)(displayname=$in)))"
            }
            #$Searcher.PageSize = 1000
            $props = 'name','samaccountname','memberof','displayname','l','telephonenumber','lastlogon','userprincipalname','iatrainingdate','useraccountcontrol','mail', 'description'
            $props | foreach {$Searcher.PropertiesToLoad.Add($_) | Out-Null}
    
            $Results = $Searcher.FindAll()
    
            # No users found
            if ($Results.Count -eq 0) {
                $syncHash.Window.Dispatcher.Invoke(
                    [action]{$syncHash.txt_user_warning.Text = " User not found"})

            # 1 user found
            } elseif ($Results.Count -eq 1) {
                $user = $Results[0].Properties
            # Multiple users found
            } else {
                $i=0
                $array = $Results | foreach {
                        [PSCustomObject]@{
                            ID = $i
                            Base = $_.properties.l[0]
                            EDIPI = $_.properties.samaccountname[0]
                            DisplayName = $_.properties.displayname[0]
                        }
                        $i++
                    }
                $choice = ($array | Out-GridView -OutputMode Single -Title "Select User").id
                $user = $Results[$choice].Properties
            }
    
            if ($user) {
                $syncHash.Window.Dispatcher.Invoke([action]{$syncHash.txt_user_warning.Text = ""})
                $syncHash.Window.Dispatcher.Invoke([action]{$syncHash.input_user.Text = $user.displayname})
                $syncHash.Window.Dispatcher.Invoke([action]{$syncHash.btn_user.IsEnabled = $true})

                # Enables logon history search if user is from Altus
                if ($user.l -eq "Altus AFB") {
                    $syncHash.Window.Dispatcher.Invoke([action]{$syncHash.btn_user_history.IsEnabled = $true})
                }
                $syncHash.Window.Dispatcher.Invoke([action]{$syncHash.btn_user.Focus()})
                $syncHash.user = $user
                #Print-User
            }
        }
        
        $initialSessionState = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
        $functionDefinition = Get-Content Function:\Print-User
        $functionEntry = New-Object System.Management.Automation.Runspaces.SessionStateFunctionEntry -ArgumentList "Print-User", $functionDefinition
        $varEntry = New-Object System.Management.Automation.Runspaces.SessionStateVariableEntry -ArgumentList "syncHash", $syncHash, ""
        $initialSessionState.Commands.Add($functionEntry)
        $initialSessionState.Variables.Add($varEntry)
        $PSinstance = [powershell]::Create($initialSessionState)
        #$PSinstance = [powershell]::Create()
        $PSinstance.AddScript($ScriptBlock).AddArgument($syncHash.input_user.Text) | Out-Null
        #$PSinstance.Runspace = $Runspace
        $handler = $PSinstance.BeginInvoke()
    }
})
$syncHash.input_user.add_GotFocus({
    $syncHash.txt_user_label.Visibility = 'Hidden'
})
$syncHash.input_user.add_LostFocus({
    if (!($this.Text)) {
        $syncHash.txt_user_label.Visibility = 'Visible'
    }
})
        # =================================
        # USER INFO BUTTON
        # =================================
$syncHash.btn_user.add_click({
    $syncHash.txt_user_warning.Text = ""
    Print-User
})

        # =================================
        # USER LOGON HISTORY BUTTON
        # =================================
$syncHash.btn_user_history.add_click({
    $syncHash.txt_user_warning.Text = "Searching...."
    [System.Windows.Forms.Application]::DoEvents()

    #Create runspace and pass any needed variables
    $Runspace = [runspacefactory]::CreateRunspace()
    $Runspace.ApartmentState = "STA"
    $Runspace.ThreadOptions = "ReuseThread"
    $Runspace.Open()
    $Runspace.SessionStateProxy.SetVariable("syncHash",$syncHash)

    $ScriptBlock = {
        param($name)
        $userFile = "$($syncHash.userPath)\$name.csv"
        if (Test-Path $userFile) {
            Import-Csv $userFile | Out-GridView -Title "Login History"
        }
        $syncHash.Window.Dispatcher.Invoke([action]{$syncHash.txt_user_warning.Text = ""})
    }

    $PSinstance = [powershell]::Create()
    $PSinstance.AddScript($ScriptBlock).AddArgument($syncHash.user.name) | Out-Null
    $PSinstance.Runspace = $Runspace
    $handler = $PSinstance.BeginInvoke()
})

    # =================================
    #            COMPUTER
    # =================================
        # =================================
        # COMPUTER INPUT TEXTBOX
        # =================================
$syncHash.input_comp.add_TextChanged({
    if ($syncHash.comp) {
        $syncHash.comp = $null
        $syncHash.btn_comp.IsEnabled = $false
        $syncHash.btn_comp_history.IsEnabled = $false
        $syncHash.btn_comp_programs.IsEnabled = $false
        $syncHash.btn_LAPS.IsEnabled = $false
        $syncHash.txt_comp_warning.Text = ""
    }
})
$syncHash.input_comp.add_KeyDown({
    if ($_.Key -eq "Enter" -and $this.Text) {
        $syncHash.txt_comp_warning.Text = "Searching...."
        [System.Windows.Forms.Application]::DoEvents()

        #Create runspace and pass any needed variables
        $Runspace = [runspacefactory]::CreateRunspace()
        $Runspace.ApartmentState = "STA"
        $Runspace.ThreadOptions = "ReuseThread"
        $Runspace.Open()
        $Runspace.SessionStateProxy.SetVariable("syncHash",$syncHash)
        
        $ScriptBlock = {
            Param($in)
            $Searcher = [adsisearcher]"(&(objectCategory=computer)(objectClass=computer)(name=$in*))"
            $props = 'name', 'operatingsystem', 'operatingsystemversion', 'lastlogontimestamp', 'whencreated', 'whenchanged', 'useraccountcontrol','description'
            $props | foreach {$Searcher.PropertiesToLoad.Add($_) | Out-Null}
            $Results = $Searcher.FindAll()

            if ($Results.Count -eq 0) {
                $syncHash.Window.Dispatcher.Invoke([action]{$syncHash.txt_comp_warning.Text = "Computer not found"})
            } elseif ($Results.count -eq 1) {
                $comp = $Results[0].Properties
            } else {
                $i=0
                $array = $Results.properties | foreach {
                        [PSCustomObject]@{
                            ID   = $i
                            Name = $_.name[0]
                            OS   = $_.operatingsystem[0]
                            Created = $_.whencreated[0]
                        }
                        $i++
                    }
                $choice = ($array | Out-GridView -OutputMode Single -Title "Select Computer").id
                $comp = $Results[$choice].Properties
            }

            if ($comp) {
                $syncHash.input_comp.Dispatcher.Invoke([action]{$syncHash.input_comp.Text = $comp.name})
                $syncHash.btn_comp.Dispatcher.Invoke([action]{$syncHash.btn_comp.IsEnabled = $true})

                # Enables logon computer search if computer is from Altus
                if ($comp.name -match "DOMAIN.*") {
                    $syncHash.btn_comp_history.Dispatcher.Invoke([action]{$syncHash.btn_comp_history.IsEnabled = $true})
                    if ($syncHash.elevated) {$syncHash.btn_LAPS.Dispatcher.Invoke([action]{$syncHash.btn_LAPS.IsEnabled = $true})}
                }

                $syncHash.txt_comp_warning.Dispatcher.Invoke([action]{$syncHash.txt_comp_warning.Text = ""})
                $syncHash.btn_comp.Dispatcher.Invoke([action]{$syncHash.btn_comp.Focus()})

                $syncHash.comp = $comp
            }
    
        }
        $PSinstance = [powershell]::Create()
        $PSinstance.AddScript($ScriptBlock).AddArgument($syncHash.input_comp.Text) | Out-Null
        $PSinstance.Runspace = $Runspace
        $handler = $PSinstance.BeginInvoke()
    }
})
$syncHash.input_comp.add_GotFocus({
    $syncHash.txt_comp_label.Visibility = 'Hidden'
})
$syncHash.input_comp.add_LostFocus({
    if (!($this.Text)) {
        $syncHash.txt_comp_label.Visibility = 'Visible'
    }
})

        # =================================
        # COMPUTER INFO BUTTON
        # =================================
$syncHash.btn_comp.add_click({
    $syncHash.txt_comp_warning.Text = ""
    $comp = $syncHash.comp
    $name    = $comp.name
    $OS      = $comp.operatingsystem
    $OSV     = $comp.operatingsystemversion
    $enabled = !($comp.useraccountcontrol[0] -band 2)
    $login   = [datetime]::FromFileTime($comp.lastlogontimestamp[0])
    $changed = $comp.whenchanged
    $created = $comp.whencreated

    $output = @"
$name
$OS
Build $OSV

Enabled: $enabled
Last Login: $login

Changed: $changed
Created: $created

$description

Use Save As... to save this file.
"@
        
    $txtPath = "$([Environment]::GetFolderPath('Desktop'))\CompSearch.txt"
    $output | Set-Content -path $txtPath
    start notepad $txtPath
})

        # =================================
        # COMPUTER LOGON HISTORY BUTTON
        # =================================
$syncHash.btn_comp_history.add_click({
    $syncHash.txt_comp_warning.Text = "Searching...."
    [System.Windows.Forms.Application]::DoEvents()

    #Create runspace and pass any needed variables
    $Runspace = [runspacefactory]::CreateRunspace()
    $Runspace.ApartmentState = "STA"
    $Runspace.ThreadOptions = "ReuseThread"
    $Runspace.Open()
    $Runspace.SessionStateProxy.SetVariable("syncHash",$syncHash)

    $ScriptBlock = {
        param($name)
        $compFiles = (Get-ChildItem $syncHash.compPath -filter "$name`_*.csv").FullName
        if ($compFiles) {
            Import-Csv $compFiles | Out-GridView -Title "Login History"
        }
        $syncHash.txt_comp_warning.Dispatcher.Invoke([action]{$syncHash.txt_comp_warning.Text = ""})
    }
    $PSinstance = [powershell]::Create()
    $PSinstance.AddScript($ScriptBlock).AddArgument($syncHash.comp.name) | Out-Null
    $PSinstance.Runspace = $Runspace
    $handler = $PSinstance.BeginInvoke()

})

        # =================================
        # COMPUTER LAPS BUTTON
        # =================================
$syncHash.btn_LAPS.add_click({
    $syncHash.txt_comp_warning.Text = "Searching...."
    [System.Windows.Forms.Application]::DoEvents()

    #Create runspace and pass any needed variables
    $Runspace = [runspacefactory]::CreateRunspace()
    $Runspace.ApartmentState = "STA"
    $Runspace.ThreadOptions = "ReuseThread"
    $Runspace.Open()
    $Runspace.SessionStateProxy.SetVariable("syncHash",$syncHash)

    $ScriptBlock = {
        Param($computername)
        
        try {
            $DRAComputer = Get-DRAComputer -Identifier $ComputerName -Domain DOMAIN -DRARestServer SERVER -Attributes "ms-Mcs-AdmPwd", "ms-Mcs-AdmPwdExpirationTime"
            $output = @"
$computername
Expires $($DRAComputer.AdditionalAttributes.Attributes["ms-Mcs-AdmPwdExpirationTime"].toString())

$($DRAComputer.AdditionalAttributes.Attributes["ms-Mcs-AdmPwd"].toString())
"@

            $txtPath = "$([Environment]::GetFolderPath('Desktop'))\CompSearch.txt"
            $output | Set-Content -path $txtPath
            start notepad $txtPath

            $syncHash.txt_comp_warning.Dispatcher.Invoke([action]{$syncHash.txt_comp_warning.Text = ""})
        } catch {
            $syncHash.txt_comp_warning.Dispatcher.Invoke([action]{$syncHash.txt_comp_warning.Text = "DRA Extension not installed"})
        }
    }
    $PSinstance = [powershell]::Create()
    $PSinstance.AddScript($ScriptBlock).AddArgument($syncHash.comp.name) | Out-Null
    $PSinstance.Runspace = $Runspace
    $handler = $PSinstance.BeginInvoke()
})

<#
        # =================================
        # COMPUTER PROGRAMS BUTTON
        # =================================
$syncHash.btn_comp_programs.add_click({
    $syncHash.txt_comp_warning.Text = "Searching...."
    [System.Windows.Forms.Application]::DoEvents()

    #Create runspace and pass any needed variables
    $Runspace = [runspacefactory]::CreateRunspace()
    $Runspace.ApartmentState = "STA"
    $Runspace.ThreadOptions = "ReuseThread"
    $Runspace.Open()
    $Runspace.SessionStateProxy.SetVariable("syncHash",$syncHash)

    $ScriptBlock = {
        Param($computername)
        gcim Win32Reg_AddRemovePrograms -ComputerName $computername | select DisplayName, Version, InstallDate | sort displayname | Out-GridView -Title "$computername Installed Programs"
        $syncHash.Window.Dispatcher.Invoke([action]{$syncHash.txt_comp_warning.Text = ""})
    }
    $PSinstance = [powershell]::Create()
    $PSinstance.AddScript($ScriptBlock).AddArgument($syncHash.comp.name) | Out-Null
    $PSinstance.Runspace = $Runspace
    $handler = $PSinstance.BeginInvoke()
})
#>


    # =================================
    #           SOFTWARE
    # =================================
        # =================================
        #      TABS / SELECT BUTTONS
        # =================================

#$syncHash.tabs_softwares.add_SelectionChanged({
#})
function deselectSoftware {
    param(
        [int]$tab = $syncHash.tabs_softwares.SelectedIndex
    )
    switch ($tab){
        1 {foreach ($checkbox in $syncHash.stack_install.Children.Child) {$checkbox.isChecked = $false}}
        2 {foreach ($checkbox in $syncHash.stack_uninstall.Children.Child) {$checkbox.isChecked = $false}}
    }
}

$syncHash.btn_deselect.add_click({
    deselectSoftware 
})

$syncHash.btn_preset.add_click({
    if ($syncHash.install_loaded -and $syncHash.tabs_softwares.SelectedIndex -eq 1) {
        deselectSoftware
        $presetFile = "$($syncHash.appPath)\PresetInclude.txt"
        if (!(Test-Path $presetFile)) { return }
        $apps = Get-Content $presetFile
        foreach ($app in $apps) {
            try {
                $syncHash["ckb_install_$app"].isChecked = $true
            } catch {}
        }
    }
})

$syncHash.tab_install.add_GotFocus({
    if (!$syncHash.install_loaded) {
        $syncHash.txt_software_warning.Text = "Loading..."
        [System.Windows.Forms.Application]::DoEvents()
        $apps = Get-ChildItem -Path $syncHash.appPath -Directory | where {Test-Path "$($_.FullName)\install.cmd"}

        foreach ($app in $apps) {
            $name = $app.name
            $viewbox = New-Object System.Windows.Controls.Viewbox
            $viewbox.Height = 20
            $viewbox.HorizontalAlignment = "Left"
            $checkbox = New-Object System.Windows.Controls.CheckBox
            $checkbox.Content = $name
            $checkbox.Tag = ".\$name\install.cmd"
            $syncHash["ckb_install_$name"] = $checkbox
            $viewbox.AddChild($checkbox)
            $syncHash.stack_install.AddChild($viewbox)

            $version = "$($app.FullName)\softwareversion.txt"
            if (Test-Path $version){
                $checkbox.ToolTip = Get-Content $version
            }
        }
        $syncHash.install_loaded = $true
        $syncHash.txt_software_warning.Text = ""
    }
    deselectSoftware 2
})
$syncHash.tab_uninstall.add_GotFocus({
    if (!$syncHash.uninstall_loaded) {
        $syncHash.txt_software_warning.Text = "Loading..."
        [System.Windows.Forms.Application]::DoEvents()
        $apps = Get-ChildItem -Path $syncHash.appPath -Directory | where {Test-Path "$($_.FullName)\uninstall.cmd"}

        foreach ($app in $apps) {
            $name = $app.name
            $viewbox = New-Object System.Windows.Controls.Viewbox
            $viewbox.Height = 20
            $viewbox.HorizontalAlignment = "Left"
            $checkbox = New-Object System.Windows.Controls.CheckBox
            $checkbox.Content = $name
            $checkbox.Tag = ".\$name\uninstall.cmd"
            $syncHash["ckb_uninstall_$name"] = $checkbox
            $viewbox.AddChild($checkbox)
            $syncHash.stack_uninstall.AddChild($viewbox)
        }
        $syncHash.uninstall_loaded = $true
        $syncHash.txt_software_warning.Text = ""
    }
    deselectSoftware 1
})

        # =================================
        #   INSTALLED PROGRAMS
        # =================================
$syncHash.btn_programs.add_click({
    if (!$syncHash.input_computers.Text){
        return
    }

    $syncHash.btn_programs.IsEnabled = $false
    [System.Windows.Forms.Application]::DoEvents()
    $computers = $syncHash.input_computers.Text -split "`r`n" | where {$_.Trim()}

    #Create runspace and pass any needed variables
    $Runspace = [runspacefactory]::CreateRunspace()
    $Runspace.ApartmentState = "STA"
    $Runspace.ThreadOptions = "ReuseThread"
    $Runspace.Open()
    #$Runspace.SessionStateProxy.SetVariable("syncHash",$syncHash)
        
    $ScriptBlock = {
        Param($computers)
        foreach ($computer in $computers) {
            if (Test-Connection $computer -Count 1 -Quiet) {
                $installed = Invoke-Command -ComputerName $computer -SessionOption (New-PSSessionOption -NoMachineProfile) -ScriptBlock {
                    $64bit = Get-ChildItem HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\ | Get-ItemProperty | where {$_.displayname -match "\S"} | foreach {
                        [pscustomobject]@{
                            Name = $_.displayname
                            Bit = 64
                            Version = $_.displayVersion
                            Date = $_.installdate
                            Uninstall = $_.uninstallstring
                        }
                    }

                    $32bit = Get-ChildItem HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\ | Get-ItemProperty | where {$_.displayname -match "\S"} | foreach {
                        [pscustomobject]@{
                            Name = $_.displayname
                            Bit = 32
                            Version = $_.displayVersion
                            Date = $_.installdate
                            Uninstall = $_.uninstallstring
                        }
                    }

                    $64bit + $32bit | sort name
                } 
                $installed | select name, bit, version, date, uninstall | Out-GridView -Title "$computer Installed Programs"
                #gwmi Win32Reg_AddRemovePrograms -ComputerName $computer| select DisplayName, Version, InstallDate | sort displayname | Out-GridView -Title "$computer Installed Programs"
                #gcim Win32Reg_AddRemovePrograms -ComputerName $computer| select DisplayName, Version, InstallDate | sort displayname | Out-GridView -Title "$computer Installed Programs"
            }
        }
    }
    $PSinstance = [powershell]::Create()
    $PSinstance.AddScript($ScriptBlock).AddArgument($computers) | Out-Null
    $PSinstance.Runspace = $Runspace
    $handler = $PSinstance.BeginInvoke()

    start-sleep 2
    $syncHash.btn_programs.IsEnabled = $true
})


        # =================================
        #   INSTALLED UPDATES
        # =================================
$syncHash.btn_updates.add_click({
    if (!$syncHash.input_computers.Text){
        return
    }

    $syncHash.btn_updates.IsEnabled = $false
    [System.Windows.Forms.Application]::DoEvents()
    $computers = $syncHash.input_computers.Text -split "`r`n" | where {$_.Trim()}
    
    #Create runspace and pass any needed variables
    $Runspace = [runspacefactory]::CreateRunspace()
    $Runspace.ApartmentState = "STA"
    $Runspace.ThreadOptions = "ReuseThread"
    $Runspace.Open()
    #$Runspace.SessionStateProxy.SetVariable("syncHash",$syncHash)
        
    $ScriptBlock = {
        Param($computers)
        foreach ($computer in $computers) {
            if (Test-Connection $computer -Count 1 -Quiet) {
                $updates = Invoke-Command -ComputerName $computer -SessionOption (New-PSSessionOption -NoMachineProfile) -ScriptBlock {
                    function Convert-WuaResultCodeToName {  
                        param( [Parameter(Mandatory = $true)]  
                            [int] $ResultCode  
                        )  
                        # https://learn.microsoft.com/en-us/windows/win32/api/wuapi/ne-wuapi-operationresultcode  
                        $Result = $ResultCode  
                        switch ($ResultCode) {  
                            0 { $Result = "NotStarted; break"}  
                            1 { $Result = "InProgress"; break }  
                            2 { $Result = "Succeeded"; break }  
                            3 { $Result = "Succeeded With Errors"; break }  
                            4 { $Result = "Failed"; break }  
                            5 { $Result = "Aborted"; break }  
                        }  
                        $Result  
                    }  

                    $Session      = New-Object -ComObject Microsoft.Update.Session
                    $Searcher     = $Session.CreateUpdateSearcher()
                    $HistoryCount = $Searcher.GetTotalHistoryCount()
                    $Searcher.QueryHistory(0,$HistoryCount) | ForEach-Object {  
                        [PSCustomObject]@{  
                            Date = $_.Date
                            Result = (Convert-WuaResultCodeToName -ResultCode $_.ResultCode)
                            KB = if ($_.Title -match "(KB\d+)") { $matches[1] } else { $null }  
                            Title = $_.Title
                            #SupportUrl = $_.SupportUrl  
                            #Product = ($_.Categories | Where-Object { $_.Type -eq 'Product' } | Select-Object -First 1 -ExpandProperty Name)  
                            #UpdateId = ($_.UpdateIdentity.UpdateId)  
                            #RevisionNumber = ($_.UpdateIdentity.RevisionNumber)  
                            #Description = $_.Description  
                        }
                    }
                    $null = [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Searcher)
                    $null = [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Session)
                    [System.GC]::Collect()
                    [System.GC]::WaitForPendingFinalizers()
                }

                $updates | select date, result, KB, Title | Out-GridView -Title "$computer Update History"
            }
        }
    }
    $PSinstance = [powershell]::Create()
    $PSinstance.AddScript($ScriptBlock).AddArgument($computers) | Out-Null
    $PSinstance.Runspace = $Runspace
    $handler = $PSinstance.BeginInvoke()

    start-sleep 2
    $syncHash.btn_updates.IsEnabled = $true
})

        # =================================
        #   GO! INSTALL/UNINSTALL SOFTWARE
        # =================================
$syncHash.btn_go.add_click({
    if (!$syncHash.go_confirm) {
    # First Click
    # Start 2 second Confirm
        if ($syncHash.input_computers.Text){
            $this.Content = "Confirm!"
            $syncHash.go_confirm = $true

            $Runspace = [runspacefactory]::CreateRunspace()
            $Runspace.ApartmentState = "STA"
            $Runspace.ThreadOptions = "ReuseThread"
            $Runspace.Open()
            $Runspace.SessionStateProxy.SetVariable("syncHash",$syncHash)

            $ScriptBlock = {
                Param($go)
                Start-Sleep 2
                $go.Dispatcher.Invoke([action]{$go.Content = "Go"})
                $syncHash.go_confirm = $false
            }
        
            $PSinstance = [powershell]::Create()
            $PSinstance.AddScript($ScriptBlock).AddArgument($syncHash.btn_go) | Out-Null
            $PSinstance.Runspace = $Runspace
            $handler = $PSinstance.BeginInvoke()
        }
    } else {
    # Second click, Confirmed
    # Copy and remote execute!

        # Reset button
        $this.Content = "Go"
        $syncHash.go_confirm = $false

        # Create Progress Bar
        $syncHash.task++
        $taskName = "Task $($syncHash.task)"

        $prog = New-Object System.Windows.Controls.ProgressBar
        $text = New-Object System.Windows.Controls.TextBlock
        $text.HorizontalAlignment = 'Center'
        $text.VerticalAlignment   = 'Center'
        $text.Text = $taskName

        $cancel = New-Object System.Windows.Controls.Button
        $cancel.HorizontalAlignment = 'Right'
        $cancel.VerticalAlignment = 'Center'
        $cancel.Content = 'X'
        $cancel.BorderBrush = 'Transparent'
        $cancel.Background = 'Transparent'
        $cancel.Margin = '0,0,2,0' 
        $cancel.FontWeight = 'Bold'
        $cancel.Tag = $taskName
        $cancel.Add_Click({
            $syncHash[$this.tag] = $true
        })

        $grid = New-Object System.Windows.Controls.Grid
        $grid.Margin = '0,5,0,0'
        $grid.AddChild($prog)
        $grid.AddChild($text)
        $grid.AddChild($cancel)
        $syncHash.stack_progress.AddChild($grid)

        [System.Windows.Forms.Application]::DoEvents()

        # Create install.cmd        
        $destination = "C:\Windows\Temp\Toolbox"
        $command = "@Echo Off`npushd %~dp0`nCD $destination`n"
        $programs = @()

        switch ($syncHash.tabs_softwares.SelectedIndex){
            1 {$checks = $syncHash.stack_install.Children.Child   }
            2 {$checks = $syncHash.stack_uninstall.Children.Child }
        }

        foreach ($check in $checks) {
            if ($check.isChecked) {
                $command  += "ECHO [Running $($check.Tag)]`nCALL `"$($check.Tag)`"`n"
                #$command  += "ECHO [Running $($check.Tag)]`nSTART `"`" /W cmd /c `"$($check.Tag)`"`n"
                $programs += $check.content
            }
        }  
        $command += "popd"
        
        
        # Remote execution script block and runspace pool
        $ScriptBlock = {
            Param($programs, $computer, $command, $server)

            # Ping Test
            if (!(Test-Connection -ComputerName $computer -Count 1 -Quiet)) {
                Write-Output "OFFLINE"
                return
            }
            
            # c$ Test            
            if (!(Test-Path "\\$computer\admin$")) {
                Write-Output "NO ACCESS"
                return
            }

            # Copy and execute
            foreach ($program in $programs) {
                ROBOCOPY "$server\$program" "\\$computer\admin`$\temp\Toolbox\$program" /MIR /NP /NDL /NJH /NJS | Out-Null
            }
            Set-Content -Path "\\$computer\admin`$\temp\toolbox\command.cmd" -Value $command
            Get-Service WinRM -ComputerName $computer | Start-Service
            try {
                Invoke-Command -ComputerName $computer -SessionOption (New-PSSessionOption -NoMachineProfile) -ScriptBlock {C:\Windows\Temp\toolbox\command.cmd}
            } catch {
                Write-Output "Remote command failed initialization"
            }
        }

        $computers = $syncHash.input_computers.Text -split "`r`n" | where {$_.Trim()}
        $threads = if ($computers.count -lt $syncHash.maxThreads) {$computers.count} else {$syncHash.maxThreads}

        $RunspacePool = [runspacefactory]::CreateRunspacePool(1,$threads)
        $RunspacePool.Open()
        $Job = foreach ($computer in $computers) {
            $PSinstance = [powershell]::Create()
            $PSinstance.AddScript($ScriptBlock).AddArgument($programs).AddArgument($computer) | Out-Null
            $PSinstance.AddArgument($command).AddArgument($syncHash.appPath) | Out-Null
            $PSinstance.RunspacePool = $RunspacePool
            $result = $PSinstance.BeginInvoke()

            [pscustomobject]@{
                computer = $computer
                instance = $PSinstance
                result   = $result
            }
        }
    
        
    
        # Progress bar script block and runspace
        $Runspace = [runspacefactory]::CreateRunspace()
        $Runspace.ApartmentState = "STA"
        $Runspace.ThreadOptions = "ReuseThread"
        $Runspace.Open()
        $Runspace.SessionStateProxy.SetVariable("syncHash",$syncHash)

        $ScriptBlock2 = {
            Param($Job, $progress, $grid, $command, $taskName)
            if ($Job -is [array]) { $total = $job.Count }
            else { $total = 1 }
            $logPath = "$([Environment]::GetFolderPath('Desktop'))\Log-$((Get-Date).ToString("yyyy.MM.dd-HH.mm.ss")).txt"
            Add-Content -Path $logPath -Value $command

            $value = 0
            $completed = 0
            while ($value -lt 100 -and (!$syncHash[$taskName])) {
                $done = ($job.result | where {$_.iscompleted -eq $true}).count
                if ($done -ne $completed) {
                    $completed = $done
                    $value = [int]($done / $total * 100)
                    $progress.Dispatcher.Invoke([action]{$progress.Value = $value})
                }
                Start-Sleep 2
            }
            
            $Job | foreach {
                Add-Content -path $logpath -Value "`n`n==============`n$($_.computer)`n=============="
                if ($_.result.iscompleted -eq $true) {
                    $output = $_.instance.EndInvoke($_.result)
                    Add-Content -Path $logpath -Value $output
                } else {
                    Add-Content -Path $logpath -Value "Hung"
                }
            }
            notepad.exe $logPath            
            $syncHash.stack_progress.Dispatcher.Invoke([action]{$syncHash.stack_progress.Children.Remove($grid)})
        }

        $PSinstance = [powershell]::Create()
        $PSinstance.AddScript($ScriptBlock2).AddArgument($Job).AddArgument($prog) | Out-Null
        $PSinstance.AddArgument($grid).AddArgument($command).AddArgument($taskName) | Out-Null
        $PSinstance.Runspace = $Runspace
        $handler = $PSinstance.BeginInvoke()
        #>

    }
})

    # =================================
    #           END ACTIONS 
    # =================================
$syncHash.Window.add_closing({
    Remove-Item "$([Environment]::GetFolderPath('Desktop'))\UserSearch.txt" -ErrorAction SilentlyContinue
    Remove-Item "$([Environment]::GetFolderPath('Desktop'))\CompSearch.txt" -ErrorAction SilentlyContinue
    $syncHash.close = $true
})

$syncHash.Window.ShowDialog()
}

# =================================
#         START RUNSPACE
# =================================
# Initialize menu variable and runspace
$Runspace = [runspacefactory]::CreateRunspace()
$Runspace.ApartmentState = "STA"
#$Runspace.ThreadOptions = "ReuseThread"
$Runspace.Open()
$Runspace.SessionStateProxy.SetVariable("syncHash",$syncHash)

# Start form runspace
$PSinstance1 = [powershell]::Create()
$PSinstance1.AddScript($ScriptBlock) | Out-Null
$PSinstance1.Runspace = $Runspace
$handler = $PSinstance1.BeginInvoke()

<#
# Prevent console from closing when "Run as Powershell"
# Console closing also ends menu runspace
while (!$syncHash.close){
    sleep 5
}
$PSinstance1.Dispose()
$Runspace.Close()
$Runspace.Dispose()
#>