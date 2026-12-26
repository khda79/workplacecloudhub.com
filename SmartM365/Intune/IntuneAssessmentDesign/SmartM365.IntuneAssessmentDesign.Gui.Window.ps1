#Requires -Version 7.5
<#
.SYNOPSIS
    Layout of the windows of Smart Intune Assessment & Design. Dot-sourced; no logic.

.VERSION
    0.5.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

$script:IadGuiWindowXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Smart Intune Assessment &amp; Design" Width="1400" Height="900" MinWidth="940" MinHeight="560"
        WindowStartupLocation="CenterScreen" Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IAD-THEME-->
        <!-- The word gives the state; the color only helps. -->
        <Style x:Key="StateText" TargetType="TextBlock" BasedOn="{StaticResource GridText}">
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Style.Triggers>
                <Trigger Property="Text" Value="Compliant"><Setter Property="Foreground" Value="{StaticResource Iad.SuccessText}"/></Trigger>
                <Trigger Property="Text" Value="Accepted"><Setter Property="Foreground" Value="{StaticResource Iad.SuccessText}"/></Trigger>
                <Trigger Property="Text" Value="Not compliant"><Setter Property="Foreground" Value="{StaticResource Iad.Danger}"/></Trigger>
                <Trigger Property="Text" Value="P1"><Setter Property="Foreground" Value="{StaticResource Iad.Danger}"/></Trigger>
                <Trigger Property="Text" Value="Critical"><Setter Property="Foreground" Value="{StaticResource Iad.Danger}"/></Trigger>
                <Trigger Property="Text" Value="Partial"><Setter Property="Foreground" Value="{StaticResource Iad.WarningText}"/></Trigger>
                <Trigger Property="Text" Value="Check by hand"><Setter Property="Foreground" Value="{StaticResource Iad.WarningText}"/></Trigger>
                <Trigger Property="Text" Value="Not evaluated"><Setter Property="Foreground" Value="{StaticResource Iad.WarningText}"/></Trigger>
                <Trigger Property="Text" Value="To review"><Setter Property="Foreground" Value="{StaticResource Iad.WarningText}"/></Trigger>
                <Trigger Property="Text" Value="P2"><Setter Property="Foreground" Value="{StaticResource Iad.WarningText}"/></Trigger>
                <Trigger Property="Text" Value="High"><Setter Property="Foreground" Value="{StaticResource Iad.WarningText}"/></Trigger>
                <Trigger Property="Text" Value="Not applicable"><Setter Property="Foreground" Value="{StaticResource Iad.Muted}"/></Trigger>
                <Trigger Property="Text" Value="No decision"><Setter Property="Foreground" Value="{StaticResource Iad.Muted}"/></Trigger>
            </Style.Triggers>
        </Style>
        <Style x:Key="DetailBox" TargetType="RichTextBox">
            <Setter Property="IsReadOnly" Value="True"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
        </Style>
        <Style x:Key="FilterLabel" TargetType="TextBlock">
            <Setter Property="VerticalAlignment" Value="Center"/>
            <Setter Property="Margin" Value="0,0,6,0"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Muted}"/>
        </Style>
    </Window.Resources>
    <DockPanel Background="{StaticResource Iad.Page}">
        <Border x:Name="HeaderCard" DockPanel.Dock="Top" Style="{StaticResource Card}" Margin="12,12,12,8" Padding="14,8">
            <DockPanel>
                <Border x:Name="HeaderLogoFrame" DockPanel.Dock="Right" Background="{StaticResource Iad.SurfaceAlt}" BorderBrush="{StaticResource Iad.Border}" BorderThickness="1" CornerRadius="8" Padding="10,4" VerticalAlignment="Center">
                    <Image x:Name="HeaderLogo" Height="44" RenderOptions.BitmapScalingMode="HighQuality" AutomationProperties.Name="WorkplaceCloudHub"/>
                </Border>
                <StackPanel VerticalAlignment="Center" Margin="0,0,12,0">
                    <WrapPanel>
                        <Border Style="{StaticResource PillSuccess}" Margin="0,0,10,0"><TextBlock Text="READ ONLY"/></Border>
                        <TextBlock Text="Smart Intune Assessment &amp; Design" Style="{StaticResource AppTitle}" FontSize="20" Margin="0,0,10,0"/>
                    </WrapPanel>
                    <TextBlock x:Name="HeaderSubtitle" Text="Compares Intune with the Microsoft recommendations and writes the design documents. Nothing is ever changed in a tenant." Foreground="{StaticResource Iad.Muted}" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
                </StackPanel>
            </DockPanel>
        </Border>
        <Border x:Name="DemoBanner" DockPanel.Dock="Top" Background="{StaticResource Iad.AccentSoft}" BorderBrush="{StaticResource Iad.AccentSoftBorder}" BorderThickness="1" CornerRadius="8" Margin="12,0,12,8" Padding="14,6" Visibility="Collapsed">
            <TextBlock Text="Demonstration: fictitious tenants, no sign-in. The files are deleted when the window closes." TextWrapping="Wrap" Foreground="{StaticResource Iad.AccentText}"/>
        </Border>
        <Border x:Name="SignInBanner" DockPanel.Dock="Top" Background="{StaticResource Iad.WarningSoft}" BorderBrush="{StaticResource Iad.WarningText}" BorderThickness="1" CornerRadius="8" Margin="12,0,12,8" Padding="14,6" Visibility="Collapsed">
            <TextBlock x:Name="SignInText" TextWrapping="Wrap" Foreground="{StaticResource Iad.WarningText}"/>
        </Border>
        <Border x:Name="ContextBar" DockPanel.Dock="Top" Style="{StaticResource Card}" Margin="12,0,12,8" Padding="14,6" Visibility="Collapsed">
            <WrapPanel VerticalAlignment="Center">
                <TextBlock x:Name="TenantText" FontSize="15" FontWeight="SemiBold" TextTrimming="CharacterEllipsis" MaxWidth="420" VerticalAlignment="Center" Margin="0,2,14,2"/>
                <Border x:Name="EnvironmentPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="EnvironmentPillText"/></Border>
                <Border x:Name="SourcePill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="SourcePillText"/></Border>
                <Border x:Name="EncryptedPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="EncryptedPillText"/></Border>
                <Border x:Name="IncompletePill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="IncompletePillText"/></Border>
                <Border x:Name="ScorePill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="ScorePillText"/></Border>
                <Border x:Name="OpenPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="OpenPillText"/></Border>
            </WrapPanel>
        </Border>
        <Border DockPanel.Dock="Bottom" Style="{StaticResource Card}" Margin="12,0,12,12" Padding="14,8" KeyboardNavigation.TabIndex="3">
            <DockPanel>
                <DockPanel DockPanel.Dock="Top">
                    <StackPanel Orientation="Horizontal" DockPanel.Dock="Right">
                        <Button x:Name="CancelJobButton" Content="Stop" Visibility="Collapsed"/>
                        <Button x:Name="ToggleLogButton" Content="Show log"/>
                        <Button x:Name="OpenLogFolderButton" Content="Log folder" Margin="0"/>
                    </StackPanel>
                    <ProgressBar x:Name="OperationProgress" AutomationProperties.Name="Progress of the operation" DockPanel.Dock="Right" Width="140" Margin="10,0,14,0" VerticalAlignment="Center" Visibility="Hidden"/>
                    <TextBlock x:Name="StatusText" Text="Ready" VerticalAlignment="Center" TextTrimming="CharacterEllipsis" Foreground="{StaticResource Iad.Muted}" AutomationProperties.LiveSetting="Polite"/>
                </DockPanel>
                <TextBox x:Name="LogTextBox" Height="130" Margin="0,8,0,0" Visibility="Collapsed" IsReadOnly="True" FontFamily="Consolas" FontSize="12" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" TextWrapping="NoWrap" VerticalContentAlignment="Top" AutomationProperties.Name="Log"/>
            </DockPanel>
        </Border>
        <TabControl x:Name="MainTabs" Margin="12,0,12,8" KeyboardNavigation.TabIndex="2">
            <TabItem x:Name="SourceTab" Header="Source">
                <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False">
                    <Grid MinHeight="620" Height="{Binding ViewportHeight, RelativeSource={RelativeSource AncestorType=ScrollViewer}}">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="3*" MinWidth="440"/>
                            <ColumnDefinition Width="10"/>
                            <ColumnDefinition Width="2*" MinWidth="380"/>
                        </Grid.ColumnDefinitions>
                        <Border Style="{StaticResource Card}" Margin="0">
                            <DockPanel>
                                <TextBlock DockPanel.Dock="Top" Text="Open a collection or an assessment" Style="{StaticResource SectionTitle}"/>
                                <TextBlock x:Name="DataRootText" DockPanel.Dock="Top" Foreground="{StaticResource Iad.Muted}" TextTrimming="CharacterEllipsis" Margin="0,0,0,8" ToolTip="{Binding Text, RelativeSource={RelativeSource Self}}"/>
                                <WrapPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                                    <Button x:Name="OpenItemButton" Content="Open" Style="{StaticResource PrimaryButton}" Margin="0,0,8,4"/>
                                    <Button x:Name="OpenFolderButton" Content="Open folder..." ToolTip="A collection or an assessment that is not in the list" Margin="0,0,8,4"/>
                                    <Button x:Name="OpenFileButton" Content="Open file..." ToolTip="An encrypted file (.iadenc)" Margin="0,0,8,4"/>
                                    <Button x:Name="RefreshButton" Content="Refresh" ToolTip="F5" Margin="0,0,8,4"/>
                                </WrapPanel>
                                <Border DockPanel.Dock="Bottom" Background="{StaticResource Iad.SurfaceAlt}" BorderBrush="{StaticResource Iad.Border}" BorderThickness="1" CornerRadius="8" Padding="10,8" Margin="0,8,0,0">
                                    <DockPanel>
                                        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
                                            <Button x:Name="KeepDecisionsButton" Content="Keep its decisions" ToolTip="Select an earlier assessment of the same tenant first"/>
                                            <Button x:Name="ClearPreviousButton" Content="Clear" Margin="0"/>
                                        </StackPanel>
                                        <TextBlock x:Name="PreviousText" TextWrapping="Wrap" VerticalAlignment="Center" Margin="0,0,10,0"/>
                                    </DockPanel>
                                </Border>
                                <TextBlock DockPanel.Dock="Bottom" Style="{StaticResource Hint}" Margin="0,8,0,0" Text="A collection is the configuration read from a tenant. Opening it applies the rules and saves a new assessment."/>
                                <Grid>
                                    <DataGrid x:Name="ItemsGrid" IsReadOnly="True" AutomationProperties.Name="Collections and assessments">
                                        <DataGrid.Columns>
                                            <DataGridTextColumn Header="Kind" Binding="{Binding Kind}" Width="90"/>
                                            <DataGridTextColumn Header="Tenant" Binding="{Binding Tenant}" Width="150"/>
                                            <DataGridTextColumn Header="Date" Binding="{Binding Date}" Width="125"/>
                                            <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="*" MinWidth="160"/>
                                        </DataGrid.Columns>
                                    </DataGrid>
                                    <TextBlock x:Name="ItemsEmptyText" Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center" TextAlignment="Center" TextWrapping="Wrap" MaxWidth="360" Foreground="{StaticResource Iad.Muted}" Text="Nothing here yet. Read a tenant, or open a collection that you already have."/>
                                </Grid>
                            </DockPanel>
                        </Border>
                        <Border Grid.Column="2" Style="{StaticResource Card}" Margin="0">
                            <DockPanel>
                                <TextBlock DockPanel.Dock="Top" Text="Read a tenant" Style="{StaticResource SectionTitle}"/>
                                <Grid DockPanel.Dock="Top">
                                    <Grid.ColumnDefinitions><ColumnDefinition Width="110"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                                    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
                                    <TextBlock Text="Tenant profile" VerticalAlignment="Center"/>
                                    <ComboBox x:Name="ProfileCombo" Grid.Column="1" Margin="0,0,8,0" AutomationProperties.Name="Tenant profile"/>
                                    <Button x:Name="ImportProfilesButton" Grid.Column="2" Content="Import..." Margin="0" ToolTip="Copies profiles once from a file that you choose. No link is kept."/>
                                    <TextBlock x:Name="ProfileText" Grid.Row="1" Grid.Column="1" Grid.ColumnSpan="2" Style="{StaticResource Hint}" Margin="0,4,0,8" TextWrapping="Wrap"/>
                                    <TextBlock Grid.Row="2" Text="Encryption" VerticalAlignment="Center"/>
                                    <ComboBox x:Name="EncryptionCombo" Grid.Row="2" Grid.Column="1" Grid.ColumnSpan="2" AutomationProperties.Name="Encryption"/>
                                    <StackPanel x:Name="PasswordPanel" Grid.Row="3" Grid.Column="1" Grid.ColumnSpan="2" Margin="0,8,0,0" Visibility="Collapsed">
                                        <TextBlock Text="Password (12 characters or more)" Style="{StaticResource FieldLabel}"/>
                                        <PasswordBox x:Name="NewPassword" AutomationProperties.Name="Password"/>
                                        <TextBlock Text="Password again" Style="{StaticResource FieldLabel}" Margin="0,6,0,4"/>
                                        <PasswordBox x:Name="NewPasswordAgain" AutomationProperties.Name="Password again"/>
                                    </StackPanel>
                                    <StackPanel x:Name="CertificatePanel" Grid.Row="3" Grid.Column="1" Grid.ColumnSpan="2" Margin="0,8,0,0" Visibility="Collapsed">
                                        <TextBlock Text="Thumbprint of a certificate of this computer" Style="{StaticResource FieldLabel}"/>
                                        <TextBox x:Name="ThumbprintBox" AutomationProperties.Name="Certificate thumbprint"/>
                                    </StackPanel>
                                </Grid>
                                <StackPanel DockPanel.Dock="Bottom" Margin="0,10,0,0">
                                    <TextBlock x:Name="CollectError" Style="{StaticResource ErrorText}" Visibility="Collapsed" Margin="0,0,0,6"/>
                                    <Button x:Name="CollectButton" Content="Read this tenant" Style="{StaticResource PrimaryButton}" HorizontalAlignment="Left" Margin="0"/>
                                    <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" TextWrapping="Wrap" Text="Only GET requests are sent to Microsoft Graph. The result is saved, then assessed."/>
                                </StackPanel>
                                <DockPanel DockPanel.Dock="Top" Margin="0,12,0,6">
                                    <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                                        <Button x:Name="AllTypesButton" Content="All"/>
                                        <Button x:Name="NoTypesButton" Content="None" Margin="0"/>
                                    </StackPanel>
                                    <TextBlock x:Name="TypesText" VerticalAlignment="Center"/>
                                </DockPanel>
                                <DataGrid x:Name="TypesGrid" MinHeight="90" AutomationProperties.Name="Types to read">
                                    <DataGrid.Columns>
                                        <DataGridCheckBoxColumn Header="Read" Binding="{Binding Selected, UpdateSourceTrigger=PropertyChanged}" Width="54" ElementStyle="{StaticResource GridCheckBox}" EditingElementStyle="{StaticResource GridCheckBoxEdit}"/>
                                        <DataGridTextColumn Header="Type" Binding="{Binding Type}" Width="*" MinWidth="180" IsReadOnly="True"/>
                                    </DataGrid.Columns>
                                </DataGrid>
                            </DockPanel>
                        </Border>
                    </Grid>
                </ScrollViewer>
            </TabItem>
            <TabItem x:Name="CoverageTab" Header="Coverage">
                <Border Style="{StaticResource Card}" Margin="0">
                    <Grid>
                        <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="3*"/><RowDefinition Height="Auto"/><RowDefinition Height="1*" MinHeight="70"/></Grid.RowDefinitions>
                        <WrapPanel Margin="0,0,0,8">
                            <TextBlock Text="Show" Style="{StaticResource FilterLabel}"/>
                            <ComboBox x:Name="CoverageCombo" Width="190" AutomationProperties.Name="Show types" Margin="0,0,16,0"/>
                            <TextBlock x:Name="CoverageText" VerticalAlignment="Center"/>
                        </WrapPanel>
                        <DataGrid x:Name="CoverageGrid" Grid.Row="1" IsReadOnly="True" AutomationProperties.Name="Coverage">
                            <DataGrid.Columns>
                                <DataGridTextColumn Header="Area" Binding="{Binding Area}" Width="180"/>
                                <DataGridTextColumn Header="Type" Binding="{Binding Type}" Width="*" MinWidth="220"/>
                                <DataGridTextColumn Header="Objects" Binding="{Binding Objects}" Width="72"/>
                                <DataGridTextColumn Header="State" Binding="{Binding State}" Width="160"/>
                                <DataGridTextColumn Header="Reason" Binding="{Binding Detail}" Width="190"/>
                                <DataGridTextColumn Header="Permission" Binding="{Binding Permission}" Width="310"/>
                            </DataGrid.Columns>
                        </DataGrid>
                        <TextBlock Grid.Row="2" Text="Problems found when the collection was read" Style="{StaticResource SectionTitle}" Margin="0,12,0,6"/>
                        <DataGrid x:Name="ProblemsGrid" Grid.Row="3" IsReadOnly="True" AutomationProperties.Name="Problems">
                            <DataGrid.Columns>
                                <DataGridTextColumn Header="Problem" Binding="{Binding Problem}" Width="240"/>
                                <DataGridTextColumn Header="Type" Binding="{Binding Type}" Width="260"/>
                                <DataGridTextColumn Header="Object" Binding="{Binding Object}" Width="220"/>
                                <DataGridTextColumn Header="Detail" Binding="{Binding Detail}" Width="*" MinWidth="160"/>
                            </DataGrid.Columns>
                        </DataGrid>
                    </Grid>
                </Border>
            </TabItem>
            <TabItem x:Name="ConfigurationTab" Header="Configuration">
                <Grid>
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="250" MinWidth="170"/><ColumnDefinition Width="10"/>
                        <ColumnDefinition Width="4*" MinWidth="250"/><ColumnDefinition Width="10"/>
                        <ColumnDefinition Width="5*" MinWidth="300"/>
                    </Grid.ColumnDefinitions>
                    <Border Style="{StaticResource Card}" Margin="0" Padding="8"><TreeView x:Name="ConfigurationTree" AutomationProperties.Name="Menu"/></Border>
                    <GridSplitter Grid.Column="1" Width="10" HorizontalAlignment="Stretch" Background="Transparent" Focusable="False"/>
                    <Border Grid.Column="2" Style="{StaticResource Card}" Margin="0">
                        <DockPanel>
                            <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8"><TextBlock Text="Search" Style="{StaticResource FilterLabel}"/><TextBox x:Name="ObjectSearch" ToolTip="Ctrl+F" AutomationProperties.Name="Search the objects"/></DockPanel>
                            <TextBlock x:Name="ObjectsText" DockPanel.Dock="Bottom" Foreground="{StaticResource Iad.Muted}" Margin="0,8,0,0"/>
                            <DataGrid x:Name="ObjectsGrid" IsReadOnly="True" AutomationProperties.Name="Objects">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="*" MinWidth="170"/>
                                    <DataGridTextColumn Header="Platform" Binding="{Binding Platform}" Width="80"/>
                                    <DataGridTextColumn Header="Assigned" Binding="{Binding Assigned}" Width="92"/>
                                    <DataGridTextColumn Header="Type" Binding="{Binding Type}" Width="150"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </DockPanel>
                    </Border>
                    <GridSplitter Grid.Column="3" Width="10" HorizontalAlignment="Stretch" Background="Transparent" Focusable="False"/>
                    <Border Grid.Column="4" Style="{StaticResource Card}" Margin="0">
                        <Grid>
                            <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="3*"/><RowDefinition Height="Auto"/><RowDefinition Height="1*" MinHeight="80"/></Grid.RowDefinitions>
                            <StackPanel>
                                <TextBlock x:Name="ObjectTitle" Style="{StaticResource SectionTitle}" TextWrapping="Wrap" Margin="0"/>
                                <TextBlock x:Name="ObjectInfo" Foreground="{StaticResource Iad.Muted}" TextWrapping="Wrap" Margin="0,2,0,8"/>
                            </StackPanel>
                            <DataGrid x:Name="SettingsGrid" Grid.Row="1" IsReadOnly="True" AutomationProperties.Name="Settings">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="Setting" Binding="{Binding Setting}" Width="3*" MinWidth="150"/>
                                    <DataGridTextColumn Header="Value" Binding="{Binding Value}" Width="2*" MinWidth="110"/>
                                </DataGrid.Columns>
                            </DataGrid>
                            <TextBlock Grid.Row="2" Text="Assignments" Style="{StaticResource SectionTitle}" Margin="0,10,0,6"/>
                            <DataGrid x:Name="AssignmentsGrid" Grid.Row="3" IsReadOnly="True" AutomationProperties.Name="Assignments">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="Mode" Binding="{Binding Assignment}" Width="80"/>
                                    <DataGridTextColumn Header="Target" Binding="{Binding Target}" Width="*" MinWidth="130"/>
                                    <DataGridTextColumn Header="Filter" Binding="{Binding Filter}" Width="150"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </Grid>
                    </Border>
                </Grid>
            </TabItem>
            <TabItem x:Name="FindingsTab" Header="Findings">
                <Grid>
                    <Grid.ColumnDefinitions><ColumnDefinition Width="3*" MinWidth="440"/><ColumnDefinition Width="10"/><ColumnDefinition Width="2*" MinWidth="320"/></Grid.ColumnDefinitions>
                    <Border Style="{StaticResource Card}" Margin="0">
                        <DockPanel>
                            <WrapPanel DockPanel.Dock="Top" Margin="0,0,0,4">
                                <TextBlock Text="Search" Style="{StaticResource FilterLabel}"/>
                                <TextBox x:Name="FindingSearch" Width="190" Margin="0,0,12,4" ToolTip="Ctrl+F" AutomationProperties.Name="Search the findings"/>
                                <TextBlock Text="Result" Style="{StaticResource FilterLabel}"/>
                                <ComboBox x:Name="ResultCombo" Width="150" Margin="0,0,12,4" AutomationProperties.Name="Result"/>
                                <TextBlock Text="Area" Style="{StaticResource FilterLabel}"/>
                                <ComboBox x:Name="FindingAreaCombo" Width="180" Margin="0,0,12,4" AutomationProperties.Name="Area of the findings"/>
                            </WrapPanel>
                            <TextBlock x:Name="FindingsText" DockPanel.Dock="Bottom" Foreground="{StaticResource Iad.Muted}" Margin="0,8,0,0"/>
                            <DataGrid x:Name="FindingsGrid" IsReadOnly="True" AutomationProperties.Name="Findings">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="Result" Binding="{Binding Result}" Width="112"/>
                                    <DataGridTextColumn Header="Severity" Binding="{Binding Severity}" SortMemberPath="SeverityOrder" Width="88"/>
                                    <DataGridTextColumn Header="Rule" Binding="{Binding Rule}" Width="104"/>
                                    <DataGridTextColumn Header="Expected" Binding="{Binding Title}" Width="*" MinWidth="230"/>
                                    <DataGridTextColumn Header="Area" Binding="{Binding Domain}" Width="150"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </DockPanel>
                    </Border>
                    <GridSplitter Grid.Column="1" Width="10" HorizontalAlignment="Stretch" Background="Transparent" Focusable="False"/>
                    <Border Grid.Column="2" Style="{StaticResource Card}" Margin="0" Padding="10,6,10,10">
                        <TabControl x:Name="FindingTabs">
                            <TabItem Header="Detail">
                                <DockPanel>
                                    <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
                                        <Button x:Name="AddExceptionButton" Content="Add exception..." ToolTip="Accepts the deviation from this rule until a date"/>
                                        <Button x:Name="FindingSourceButton" Content="Open the Microsoft page" Margin="0"/>
                                    </WrapPanel>
                                    <TextBlock x:Name="FindingTitle" DockPanel.Dock="Top" Style="{StaticResource SectionTitle}" TextWrapping="Wrap" Margin="0,6,0,4"/>
                                    <RichTextBox x:Name="FindingDetail" Style="{StaticResource DetailBox}" AutomationProperties.Name="Detail of the finding"/>
                                </DockPanel>
                            </TabItem>
                            <TabItem Header="Score">
                                <DockPanel>
                                    <TextBlock x:Name="ScoreNote" DockPanel.Dock="Bottom" Style="{StaticResource Hint}" TextWrapping="Wrap" Margin="0,8,0,0"/>
                                    <DataGrid x:Name="ScoreGrid" IsReadOnly="True" AutomationProperties.Name="Score of each area" Margin="0,6,0,0">
                                        <DataGrid.Columns>
                                            <DataGridTextColumn Header="Area" Binding="{Binding Area}" Width="170"/>
                                            <DataGridTextColumn Header="Score" Binding="{Binding Score}" Width="130"/>
                                            <DataGridTextColumn Header="Not evaluated" Binding="{Binding NotEvaluated}" Width="110"/>
                                            <DataGridTextColumn Header="Rules" Binding="{Binding Rules}" Width="*" MinWidth="200"/>
                                        </DataGrid.Columns>
                                    </DataGrid>
                                </DockPanel>
                            </TabItem>
                            <TabItem Header="Exceptions">
                                <DockPanel>
                                    <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0"><Button x:Name="RemoveExceptionButton" Content="Remove exception" Margin="0"/></WrapPanel>
                                    <DataGrid x:Name="ExceptionsGrid" IsReadOnly="True" AutomationProperties.Name="Exceptions" Margin="0,6,0,0">
                                        <DataGrid.Columns>
                                            <DataGridTextColumn Header="Rule" Binding="{Binding Rule}" Width="104"/>
                                            <DataGridTextColumn Header="Object" Binding="{Binding Object}" Width="130"/>
                                            <DataGridTextColumn Header="Until" Binding="{Binding Until}" Width="84"/>
                                            <DataGridTextColumn Header="State" Binding="{Binding State}" Width="60"/>
                                            <DataGridTextColumn Header="Reason" Binding="{Binding Reason}" Width="*" MinWidth="130"/>
                                            <DataGridTextColumn Header="Author" Binding="{Binding Author}" Width="90"/>
                                        </DataGrid.Columns>
                                    </DataGrid>
                                </DockPanel>
                            </TabItem>
                        </TabControl>
                    </Border>
                </Grid>
            </TabItem>
            <TabItem x:Name="RecommendationsTab" Header="Recommendations">
                <Grid>
                    <Grid.ColumnDefinitions><ColumnDefinition Width="3*" MinWidth="440"/><ColumnDefinition Width="10"/><ColumnDefinition Width="2*" MinWidth="360"/></Grid.ColumnDefinitions>
                    <Border Style="{StaticResource Card}" Margin="0">
                        <DockPanel>
                            <WrapPanel DockPanel.Dock="Top" Margin="0,0,0,4">
                                <TextBlock Text="Search" Style="{StaticResource FilterLabel}"/>
                                <TextBox x:Name="RecommendationSearch" Width="130" Margin="0,0,12,4" ToolTip="Ctrl+F" AutomationProperties.Name="Search the recommendations"/>
                                <TextBlock Text="Priority" Style="{StaticResource FilterLabel}"/>
                                <ComboBox x:Name="PriorityCombo" Width="104" Margin="0,0,12,4" AutomationProperties.Name="Filter by priority"/>
                                <TextBlock Text="Kind" Style="{StaticResource FilterLabel}"/>
                                <ComboBox x:Name="KindCombo" Width="112" Margin="0,0,12,4" AutomationProperties.Name="Kind"/>
                                <TextBlock Text="Decision" Style="{StaticResource FilterLabel}"/>
                                <ComboBox x:Name="DecisionCombo" Width="130" Margin="0,0,0,4" AutomationProperties.Name="Filter by decision"/>
                            </WrapPanel>
                            <TextBlock x:Name="RecommendationsText" DockPanel.Dock="Bottom" Foreground="{StaticResource Iad.Muted}" Margin="0,8,0,0" TextWrapping="Wrap"/>
                            <DataGrid x:Name="RecommendationsGrid" IsReadOnly="True" SelectionMode="Extended" AutomationProperties.Name="Recommendations">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="#" Binding="{Binding Order}" Width="38"/>
                                    <DataGridTextColumn Header="Priority" Binding="{Binding PriorityText}" Width="70"/>
                                    <DataGridTextColumn Header="Decision" Binding="{Binding Decision}" Width="92"/>
                                    <DataGridTextColumn Header="What to do" Binding="{Binding Action}" Width="*" MinWidth="230"/>
                                    <DataGridTextColumn Header="Object" Binding="{Binding Object}" Width="170"/>
                                    <DataGridTextColumn Header="Kind" Binding="{Binding Kind}" Width="78"/>
                                    <DataGridTextColumn Header="Effort" Binding="{Binding Effort}" Width="56"/>
                                    <DataGridTextColumn Header="User impact" Binding="{Binding Impact}" Width="90"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </DockPanel>
                    </Border>
                    <GridSplitter Grid.Column="1" Width="10" HorizontalAlignment="Stretch" Background="Transparent" Focusable="False"/>
                    <Border Grid.Column="2" Style="{StaticResource Card}" Margin="0" Padding="10,6,10,10">
                        <TabControl x:Name="RecommendationTabs">
                            <TabItem Header="Detail">
                                <DockPanel>
                                    <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
                                        <Button x:Name="ObjectExceptionButton" Content="Add exception..." ToolTip="Accepts the deviation for this object until a date"/>
                                        <Button x:Name="RecommendationSourceButton" Content="Open the Microsoft page" Margin="0"/>
                                    </WrapPanel>
                                    <TextBlock x:Name="RecommendationTitle" DockPanel.Dock="Top" Style="{StaticResource SectionTitle}" TextWrapping="Wrap" Margin="0,6,0,4"/>
                                    <RichTextBox x:Name="RecommendationDetail" Style="{StaticResource DetailBox}" AutomationProperties.Name="Detail of the recommendation"/>
                                </DockPanel>
                            </TabItem>
                            <TabItem Header="Decide">
                                <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False">
                                    <StackPanel Margin="0,6,4,0">
                                        <TextBlock x:Name="DecideText" TextWrapping="Wrap" FontWeight="SemiBold" Margin="0,0,0,8"/>
                                        <TextBlock Text="Reason (required to reject, defer or change a priority)" Style="{StaticResource FieldLabel}"/>
                                        <TextBox x:Name="ReasonBox" Height="58" TextWrapping="Wrap" AcceptsReturn="True" VerticalContentAlignment="Top" VerticalScrollBarVisibility="Auto" AutomationProperties.Name="Reason"/>
                                        <Grid Margin="0,8,0,0">
                                            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="8"/><ColumnDefinition Width="*"/><ColumnDefinition Width="8"/><ColumnDefinition Width="118"/></Grid.ColumnDefinitions>
                                            <StackPanel><TextBlock Text="Decided by" Style="{StaticResource FieldLabel}"/><TextBox x:Name="AuthorBox" AutomationProperties.Name="Decided by"/></StackPanel>
                                            <StackPanel Grid.Column="2"><TextBlock Text="Owner (optional)" Style="{StaticResource FieldLabel}"/><TextBox x:Name="OwnerBox" AutomationProperties.Name="Owner"/></StackPanel>
                                            <StackPanel Grid.Column="4"><TextBlock Text="Due (yyyy-MM-dd)" Style="{StaticResource FieldLabel}"/><TextBox x:Name="DueBox" AutomationProperties.Name="Due date, year month day"/></StackPanel>
                                        </Grid>
                                        <TextBlock x:Name="DecideError" Style="{StaticResource ErrorText}" Visibility="Collapsed" TextWrapping="Wrap" Margin="0,8,0,0"/>
                                        <WrapPanel Margin="0,10,0,0">
                                            <Button x:Name="AcceptButton" Content="Accept" Style="{StaticResource PrimaryButton}" Margin="0,0,8,4"/>
                                            <Button x:Name="RejectButton" Content="Reject" Margin="0,0,8,4"/>
                                            <Button x:Name="DeferButton" Content="Defer" Margin="0,0,0,4"/>
                                        </WrapPanel>
                                        <TextBlock Style="{StaticResource Hint}" TextWrapping="Wrap" Margin="0,4,0,0" Text="A decision is written in the assessment and in the documents. Nothing is applied to the tenant."/>
                                        <TextBlock Text="Change the priority" Style="{StaticResource SectionTitle}" Margin="0,16,0,6"/>
                                        <WrapPanel>
                                            <ComboBox x:Name="NewPriorityCombo" Width="150" Margin="0,0,8,4" AutomationProperties.Name="New priority"/>
                                            <Button x:Name="SetPriorityButton" Content="Change" Margin="0,0,0,4"/>
                                        </WrapPanel>
                                    </StackPanel>
                                </ScrollViewer>
                            </TabItem>
                        </TabControl>
                    </Border>
                </Grid>
            </TabItem>
            <TabItem x:Name="DocumentsTab" Header="Documents">
                <Grid>
                    <Grid.ColumnDefinitions><ColumnDefinition Width="2*" MinWidth="380"/><ColumnDefinition Width="10"/><ColumnDefinition Width="3*" MinWidth="380"/></Grid.ColumnDefinitions>
                    <Border Style="{StaticResource Card}" Margin="0">
                        <DockPanel>
                            <StackPanel DockPanel.Dock="Bottom" Margin="0,10,0,0">
                                <TextBlock x:Name="ExportError" Style="{StaticResource ErrorText}" Visibility="Collapsed" TextWrapping="Wrap" Margin="0,0,0,6"/>
                                <Button x:Name="ExportButton" Content="Write the documents" Style="{StaticResource PrimaryButton}" HorizontalAlignment="Left" Margin="0"/>
                            </StackPanel>
                            <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False">
                                <StackPanel>
                                    <TextBlock Text="Documents" Style="{StaticResource SectionTitle}"/>
                                    <CheckBox x:Name="AsIsCheck" Content="Current design (Word): the configuration as it is, no opinion" IsChecked="True" Margin="0,2"/>
                                    <CheckBox x:Name="ChangesCheck" Content="List of changes (Excel)" IsChecked="True" Margin="0,2"/>
                                    <CheckBox x:Name="TargetCheck" Content="Target design (Word): decisions, roadmap, accepted changes" Margin="0,2"/>
                                    <CheckBox x:Name="DraftCheck" Content="Draft: allow a target design with open P1 or P2 recommendations" Margin="22,2,0,2"/>
                                    <TextBlock x:Name="TargetText" Style="{StaticResource Hint}" TextWrapping="Wrap" Margin="22,2,0,8"/>
                                    <TextBlock Text="Language" Style="{StaticResource FieldLabel}"/>
                                    <ComboBox x:Name="LanguageCombo" Width="180" HorizontalAlignment="Left" AutomationProperties.Name="Language of the documents"/>
                                    <TextBlock Text="Level of detail (Word)" Style="{StaticResource FieldLabel}" Margin="0,8,0,4"/>
                                    <ComboBox x:Name="DetailCombo" Width="330" HorizontalAlignment="Left" AutomationProperties.Name="Level of detail"/>
                                    <CheckBox x:Name="AnonymizeCheck" Content="Anonymize: replace the names by aliases" Margin="0,12,0,2"/>
                                    <StackPanel x:Name="AnonymizePanel" Margin="22,2,0,0" Visibility="Collapsed">
                                        <TextBlock Text="Other words to replace, with commas (brand, site, project)" Style="{StaticResource FieldLabel}"/>
                                        <TextBox x:Name="TermBox" AutomationProperties.Name="Other words to replace"/>
                                        <TextBlock Style="{StaticResource Hint}" Margin="0,4,0,0" TextWrapping="Wrap" Text="Read the documents before you share them: a name typed in a free text can stay."/>
                                    </StackPanel>
                                    <Border Background="{StaticResource Iad.WarningSoft}" BorderBrush="{StaticResource Iad.WarningText}" BorderThickness="1" CornerRadius="8" Padding="10,6" Margin="0,14,0,0">
                                        <TextBlock x:Name="DocumentWarning" TextWrapping="Wrap" Foreground="{StaticResource Iad.WarningText}"/>
                                    </Border>
                                </StackPanel>
                            </ScrollViewer>
                        </DockPanel>
                    </Border>
                    <Border Grid.Column="2" Style="{StaticResource Card}" Margin="0">
                        <DockPanel>
                          <TabControl x:Name="DocumentTabs">
                           <TabItem Header="Files written">
                            <DockPanel>
                            <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
                                <Button x:Name="OpenDocumentButton" Content="Open"/>
                                <Button x:Name="OpenDocumentFolderButton" Content="Open folder" Margin="0"/>
                            </WrapPanel>
                            <DataGrid x:Name="DocumentsGrid" IsReadOnly="True" AutomationProperties.Name="Files written" Margin="0,6,0,0">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="File" Binding="{Binding Name}" Width="*" MinWidth="220"/>
                                    <DataGridTextColumn Header="Size" Binding="{Binding Size}" SortMemberPath="Length" Width="80"/>
                                    <DataGridTextColumn Header="Date" Binding="{Binding Date}" Width="125"/>
                                </DataGrid.Columns>
                            </DataGrid>
                            </DockPanel>
                           </TabItem>
                           <TabItem Header="Aliases">
                            <DockPanel>
                                <TextBlock x:Name="AliasesText" DockPanel.Dock="Bottom" Style="{StaticResource Hint}" TextWrapping="Wrap" Margin="0,8,0,0"/>
                                <DataGrid x:Name="AliasesGrid" IsReadOnly="True" AutomationProperties.Name="Aliases" Margin="0,6,0,0">
                                    <DataGrid.Columns>
                                        <DataGridTextColumn Header="Alias in the documents" Binding="{Binding Alias}" Width="230"/>
                                        <DataGridTextColumn Header="Real value" Binding="{Binding Value}" Width="*" MinWidth="200"/>
                                    </DataGrid.Columns>
                                </DataGrid>
                            </DockPanel>
                           </TabItem>
                          </TabControl>
                        </DockPanel>
                    </Border>
                </Grid>
            </TabItem>
        </TabControl>
    </DockPanel>
</Window>
'@

$script:IadGuiExceptionXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Add an exception" SizeToContent="Height" Width="480" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IAD-THEME-->
    </Window.Resources>
    <StackPanel Margin="16">
        <Border Style="{StaticResource Card}">
            <StackPanel>
                <TextBlock x:Name="ScopeText" TextWrapping="Wrap" FontWeight="SemiBold" Margin="0,0,0,8"/>
                <TextBlock Text="The finding stays visible. After the last day, the exception no longer counts." Style="{StaticResource Hint}" TextWrapping="Wrap" Margin="0,0,0,8"/>
                <TextBlock Text="Reason" Style="{StaticResource FieldLabel}"/>
                <TextBox x:Name="ReasonInput" Height="58" TextWrapping="Wrap" AcceptsReturn="True" VerticalContentAlignment="Top" AutomationProperties.Name="Reason of the exception"/>
                <TextBlock Text="Accepted by" Style="{StaticResource FieldLabel}" Margin="0,8,0,4"/>
                <TextBox x:Name="AuthorInput" AutomationProperties.Name="Accepted by"/>
                <TextBlock Text="Last day (yyyy-MM-dd)" Style="{StaticResource FieldLabel}" Margin="0,8,0,4"/>
                <TextBox x:Name="UntilInput" Width="140" HorizontalAlignment="Left" AutomationProperties.Name="Last day, year month day"/>
                <TextBlock x:Name="ErrorLine" Style="{StaticResource ErrorText}" Visibility="Collapsed" TextWrapping="Wrap" Margin="0,8,0,0"/>
            </StackPanel>
        </Border>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="SaveButton" Content="Add exception" IsDefault="True" Style="{StaticResource PrimaryButton}"/>
            <Button x:Name="CancelButton" Content="Cancel" IsCancel="True" Margin="0"/>
        </StackPanel>
    </StackPanel>
</Window>
'@
