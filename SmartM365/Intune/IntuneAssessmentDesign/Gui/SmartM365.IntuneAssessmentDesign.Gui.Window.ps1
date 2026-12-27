#Requires -Version 7.5
<#
.SYNOPSIS
    Layout of the windows of Smart Intune Assessment & Design. Dot-sourced; no logic.

.VERSION
    1.0.0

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
                                <TextBlock x:Name="DataRootNotice" DockPanel.Dock="Top" Style="{StaticResource Hint}" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,0,0,8" Visibility="Collapsed"/>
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
                                    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
                                    <TextBlock Text="Tenant profile" VerticalAlignment="Center"/>
                                    <ComboBox x:Name="ProfileCombo" Grid.Column="1" Margin="0,0,8,0" AutomationProperties.Name="Tenant profile"/>
                                    <Button x:Name="ImportProfilesButton" Grid.Column="2" Content="Import..." Margin="0" ToolTip="Copies profiles once from a file that you choose. No link is kept."/>
                                    <TextBlock x:Name="ProfileText" Grid.Row="1" Grid.Column="1" Grid.ColumnSpan="2" Style="{StaticResource Hint}" Margin="0,4,0,8" TextWrapping="Wrap"/>
                                    <TextBlock Grid.Row="2" Text="Sign-in" VerticalAlignment="Center"/>
                                    <ComboBox x:Name="SignInCombo" Grid.Row="2" Grid.Column="1" Grid.ColumnSpan="2" Margin="0,0,0,8" AutomationProperties.Name="Sign-in"/>
                                    <TextBlock Grid.Row="3" Text="Encryption" VerticalAlignment="Center"/>
                                    <ComboBox x:Name="EncryptionCombo" Grid.Row="3" Grid.Column="1" Grid.ColumnSpan="2" AutomationProperties.Name="Encryption"/>
                                    <StackPanel x:Name="PasswordPanel" Grid.Row="4" Grid.Column="1" Grid.ColumnSpan="2" Margin="0,8,0,0" Visibility="Collapsed">
                                        <TextBlock Text="Password (12 characters or more)" Style="{StaticResource FieldLabel}"/>
                                        <PasswordBox x:Name="NewPassword" AutomationProperties.Name="Password"/>
                                        <TextBlock Text="Password again" Style="{StaticResource FieldLabel}" Margin="0,6,0,4"/>
                                        <PasswordBox x:Name="NewPasswordAgain" AutomationProperties.Name="Password again"/>
                                    </StackPanel>
                                    <StackPanel x:Name="CertificatePanel" Grid.Row="4" Grid.Column="1" Grid.ColumnSpan="2" Margin="0,8,0,0" Visibility="Collapsed">
                                        <TextBlock Text="Thumbprint of a certificate of this computer" Style="{StaticResource FieldLabel}"/>
                                        <TextBox x:Name="ThumbprintBox" AutomationProperties.Name="Certificate thumbprint"/>
                                    </StackPanel>
                                </Grid>
                                <StackPanel DockPanel.Dock="Bottom" Margin="0,10,0,0">
                                    <TextBlock x:Name="CollectError" Style="{StaticResource ErrorText}" Visibility="Collapsed" Margin="0,0,0,6"/>
                                    <Button x:Name="CollectButton" Content="Read this tenant" Style="{StaticResource PrimaryButton}" HorizontalAlignment="Left" Margin="0"/>
                                    <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0" TextWrapping="Wrap" Text="Only GET requests are sent to Microsoft Graph. The result is saved, then assessed. The types marked (Entra) are optional: they need one more permission, Policy.Read.All."/>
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
                            <DockPanel x:Name="QuestionsBar" DockPanel.Dock="Bottom" Margin="0,8,0,0">
                                <Button x:Name="QuestionsButton" DockPanel.Dock="Right" Content="Questions..." Margin="8,0,0,0" ToolTip="What Intune cannot say, such as an antivirus of another vendor"/>
                                <TextBlock x:Name="QuestionsText" VerticalAlignment="Center" TextWrapping="Wrap"/>
                            </DockPanel>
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

$script:IadGuiPlaintextXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Files without encryption" SizeToContent="Height" Width="600" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IAD-THEME-->
    </Window.Resources>
    <StackPanel Margin="16">
        <TextBlock Text="The collection and the assessment will be readable by anyone who has the files." FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,0,0,8"/>
        <ItemsControl x:Name="RiskList" Focusable="False">
            <ItemsControl.ItemTemplate>
                <DataTemplate>
                    <DockPanel Margin="0,0,0,6">
                        <TextBlock Text="&#x2022;" Margin="4,0,8,0"/>
                        <TextBlock Text="{Binding}" TextWrapping="Wrap"/>
                    </DockPanel>
                </DataTemplate>
            </ItemsControl.ItemTemplate>
        </ItemsControl>
        <TextBlock Text="Accepted by (written in the log and in the files)" Style="{StaticResource FieldLabel}" Margin="0,8,0,4"/>
        <TextBox x:Name="AuthorInput" AutomationProperties.Name="Accepted by"/>
        <CheckBox x:Name="AcceptCheck" Margin="0,12,0,14">
            <TextBlock Text="I have read these risks and I accept them." TextWrapping="Wrap"/>
        </CheckBox>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="AcceptButton" Content="Continue without encryption" IsEnabled="False"/>
            <Button x:Name="BackButton" Content="Go back" IsCancel="True" IsDefault="True" Style="{StaticResource PrimaryButton}" Margin="0"/>
        </StackPanel>
    </StackPanel>
</Window>
'@

$script:IadGuiQuestionXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Questions about this tenant" SizeToContent="Height" Width="680" MaxHeight="760" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IAD-THEME-->
    </Window.Resources>
    <DockPanel Margin="16">
        <TextBlock DockPanel.Dock="Top" TextWrapping="Wrap" Margin="0,0,0,10" Text="Intune does not know these facts. Your answers change the results at once and can be changed later. Without an answer, what was not found in Intune stays a manual check."/>
        <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="SaveButton" Content="Save the answers" IsDefault="True" Style="{StaticResource PrimaryButton}"/>
            <Button x:Name="LaterButton" Content="Later" IsCancel="True" Margin="0"/>
        </StackPanel>
        <TextBlock x:Name="ErrorLine" DockPanel.Dock="Bottom" Style="{StaticResource ErrorText}" Visibility="Collapsed" TextWrapping="Wrap" Margin="0,0,0,8"/>
        <DockPanel DockPanel.Dock="Bottom" Margin="0,8,0,10">
            <TextBlock Text="Answered by" Style="{StaticResource FieldLabel}" VerticalAlignment="Center" Margin="0,0,8,0"/>
            <TextBox x:Name="AuthorInput" Width="220" HorizontalAlignment="Left" AutomationProperties.Name="Answered by"/>
        </DockPanel>
        <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False">
            <ItemsControl x:Name="QuestionList" Focusable="False">
                <ItemsControl.ItemTemplate>
                    <DataTemplate>
                        <Border Style="{StaticResource Card}" Margin="0,0,0,8">
                            <StackPanel>
                                <TextBlock Text="{Binding Text}" FontWeight="SemiBold" TextWrapping="Wrap"/>
                                <TextBlock Text="{Binding Why}" Style="{StaticResource Hint}" TextWrapping="Wrap" Margin="0,2,0,6"/>
                                <ComboBox ItemsSource="{Binding Options}" SelectedIndex="{Binding Choice, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" AutomationProperties.Name="{Binding Text}"/>
                                <DockPanel Margin="0,6,0,0">
                                    <TextBlock Text="Product or tool (optional)" Style="{StaticResource FieldLabel}" VerticalAlignment="Center" Margin="0,0,8,0"/>
                                    <TextBox Text="{Binding Product, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" MaxLength="200" AutomationProperties.Name="Product or tool, optional"/>
                                </DockPanel>
                            </StackPanel>
                        </Border>
                    </DataTemplate>
                </ItemsControl.ItemTemplate>
            </ItemsControl>
        </ScrollViewer>
    </DockPanel>
</Window>
'@

$script:IadGuiProgressXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="Height" Width="460" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IAD-THEME-->
    </Window.Resources>
    <StackPanel Margin="16">
        <Border Style="{StaticResource Card}">
            <StackPanel>
                <TextBlock x:Name="SummaryText" FontSize="15" FontWeight="SemiBold" AutomationProperties.LiveSetting="Polite"/>
                <ProgressBar x:Name="StepProgress" Height="8" Margin="0,10,0,6" Minimum="0" Maximum="100" AutomationProperties.Name="Progress of the analysis"/>
                <TextBlock x:Name="DetailText" Foreground="{StaticResource Iad.Muted}" TextTrimming="CharacterEllipsis" MinHeight="18" Margin="0,0,0,8"/>
                <ItemsControl x:Name="StepList" Focusable="False" AutomationProperties.Name="Steps of the analysis">
                    <ItemsControl.ItemTemplate>
                        <DataTemplate>
                            <DockPanel Margin="0,3">
                                <TextBlock x:Name="MarkText" Text="{Binding Mark}" Width="24" Foreground="{StaticResource Iad.Muted}"/>
                                <TextBlock x:Name="LineText" Text="{Binding Text}" AutomationProperties.Name="{Binding Name}" Foreground="{StaticResource Iad.Muted}"/>
                            </DockPanel>
                            <DataTemplate.Triggers>
                                <DataTrigger Binding="{Binding State}" Value="Now">
                                    <Setter TargetName="LineText" Property="FontWeight" Value="SemiBold"/>
                                    <Setter TargetName="LineText" Property="Foreground" Value="{StaticResource Iad.Ink}"/>
                                    <Setter TargetName="MarkText" Property="Foreground" Value="{StaticResource Iad.AccentText}"/>
                                </DataTrigger>
                                <DataTrigger Binding="{Binding State}" Value="Done">
                                    <Setter TargetName="LineText" Property="Foreground" Value="{StaticResource Iad.Ink}"/>
                                    <Setter TargetName="MarkText" Property="Foreground" Value="{StaticResource Iad.AccentText}"/>
                                </DataTrigger>
                            </DataTemplate.Triggers>
                        </DataTemplate>
                    </ItemsControl.ItemTemplate>
                </ItemsControl>
            </StackPanel>
        </Border>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="StopButton" Content="Stop"/>
            <Button x:Name="HideButton" Content="Hide" IsCancel="True" Margin="0" ToolTip="The analysis goes on. The status bar shows where it is."/>
        </StackPanel>
    </StackPanel>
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBKq0gEA4liQ6Am
# xixf5Hd5d7vRTVRM2XVuMU3FSW+NnaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
# s0Q4yPEDH+JoMA0GCSqGSIb3DQEBCwUAME4xHjAcBgNVBAMMFXdvcmtwbGFjZWNs
# b3VkaHViLmNvbTEsMCoGCSqGSIb3DQEJARYdY29udGFjdEB3b3JrcGxhY2VjbG91
# ZGh1Yi5jb20wHhcNMjYwNzEzMDgyMjM1WhcNMjkwNzEzMDgzMjI5WjBOMR4wHAYD
# VQQDDBV3b3JrcGxhY2VjbG91ZGh1Yi5jb20xLDAqBgkqhkiG9w0BCQEWHWNvbnRh
# Y3RAd29ya3BsYWNlY2xvdWRodWIuY29tMIIBojANBgkqhkiG9w0BAQEFAAOCAY8A
# MIIBigKCAYEAse6XztERSyHn9DVqj8Rdv0qjc5owqvgAIGaYxBmfiQuoM48Fo4Xt
# 1ovi9brLUtf55G4XgthNPCoanxfCRRg30IVRxaDfdPXJzYmgsM5tXlsuNU49lE7E
# PJk3+jEOgSCt8NKzmVPKpNRG0NmK0a8wm12cceYZOZlSYE0+ZtT6wy5PQQjMUqIx
# XnGjt4H0nfgZZa7D4FyARKOVg/Xr9sUq5jIn3zszvg4jjeb4b0DKJtfbHukhWc2Y
# oVFgswxVBXCWIaBnfF/cjqMfK/CaToT2trVb4hG4qcQ31s1nR4keoRaOw/vyd6ap
# rEtCsT22N/Jx0dz7fIo1tVyvIaVcHdN9LW3chn0en0OKZ6Ke1OH9wf2prl4KA6Ww
# VzrAZrOlXTAItdK7D9kKO/HeJd4PZvO53oy1LdmMGLSz3OLB9e5q7yo8rfqi5Ka9
# KzM2CrSzz1yphn/H90wz7Q2pm4FIlWdcj86A/0kmhYg+5Wqqbg1drrPXu4nEBwWN
# /dzoGtKZKHTdAgMBAAGjgZYwgZMwDgYDVR0PAQH/BAQDAgeAMBMGA1UdJQQMMAoG
# CCsGAQUFBwMDMD8GA1UdEQQ4MDaBHWNvbnRhY3RAd29ya3BsYWNlY2xvdWRodWIu
# Y29tghV3b3JrcGxhY2VjbG91ZGh1Yi5jb20wDAYDVR0TAQH/BAIwADAdBgNVHQ4E
# FgQUXIOOADQM78XfPAncirgCECedg9gwDQYJKoZIhvcNAQELBQADggGBADhZUB2R
# 5J/Jw030xodhEWeCQ0vnJRaiEsjOxuArQREKH3lCrQ3UsUVl292d6LnQUSTH/jF7
# rovEZ+JN2GQ/LCrXRaCuwCEGZKzlSEbtYWhfwDyj6GpIPq8Y4SeXyjdq4/rrI1bm
# iTK4Sq7EoBlGJuX6l2nfvx1tTioSr11FoDfllJR7EYawRj9hBFJ0gG0b2SuYZMgW
# gaDKefcnJDmOwcRNAZUII0ss8EeyANukWSkNN5ILZ+iKDpQgZxgDLPTiRguCyx45
# PI5wrVTjV/pR7IrtSIfq8UladlrSZJyyDn3NV2ATvIZ6wNxbTmPFcE0uMg/EYzwd
# Tek+CgXL3TxUKeldJM4YDWPimNBRhOPXzBDiOQIj6WNswt/KM1oDLnA00CNtciPN
# dn+dXlneMvTEUah9wyt8o8tkLpoBw+KN+Bq/K0O1qPtS7umi70l45pPiej+mwbwq
# ztcaoVD7a8ggHP1Vdp/rnafM4GtyCAE6b7U9Yzgvp1/a1kh7XffmqVhRRjCCBY0w
# ggR1oAMCAQICEA6bGI750C3n79tQ4ghAGFowDQYJKoZIhvcNAQEMBQAwZTELMAkG
# A1UEBhMCVVMxFTATBgNVBAoTDERpZ2lDZXJ0IEluYzEZMBcGA1UECxMQd3d3LmRp
# Z2ljZXJ0LmNvbTEkMCIGA1UEAxMbRGlnaUNlcnQgQXNzdXJlZCBJRCBSb290IENB
# MB4XDTIyMDgwMTAwMDAwMFoXDTMxMTEwOTIzNTk1OVowYjELMAkGA1UEBhMCVVMx
# FTATBgNVBAoTDERpZ2lDZXJ0IEluYzEZMBcGA1UECxMQd3d3LmRpZ2ljZXJ0LmNv
# bTEhMB8GA1UEAxMYRGlnaUNlcnQgVHJ1c3RlZCBSb290IEc0MIICIjANBgkqhkiG
# 9w0BAQEFAAOCAg8AMIICCgKCAgEAv+aQc2jeu+RdSjwwIjBpM+zCpyUuySE98orY
# WcLhKac9WKt2ms2uexuEDcQwH/MbpDgW61bGl20dq7J58soR0uRf1gU8Ug9SH8ae
# FaV+vp+pVxZZVXKvaJNwwrK6dZlqczKU0RBEEC7fgvMHhOZ0O21x4i0MG+4g1ckg
# HWMpLc7sXk7Ik/ghYZs06wXGXuxbGrzryc/NrDRAX7F6Zu53yEioZldXn1RYjgwr
# t0+nMNlW7sp7XeOtyU9e5TXnMcvak17cjo+A2raRmECQecN4x7axxLVqGDgDEI3Y
# 1DekLgV9iPWCPhCRcKtVgkEy19sEcypukQF8IUzUvK4bA3VdeGbZOjFEmjNAvwjX
# WkmkwuapoGfdpCe8oU85tRFYF/ckXEaPZPfBaYh2mHY9WV1CdoeJl2l6SPDgohIb
# Zpp0yt5LHucOY67m1O+SkjqePdwA5EUlibaaRBkrfsCUtNJhbesz2cXfSwQAzH0c
# lcOP9yGyshG3u3/y1YxwLEFgqrFjGESVGnZifvaAsPvoZKYz0YkH4b235kOkGLim
# dwHhD5QMIR2yVCkliWzlDlJRR3S+Jqy2QXXeeqxfjT/JvNNBERJb5RBQ6zHFynIW
# IgnffEx1P2PsIV/EIFFrb7GrhotPwtZFX50g/KEexcCPorF+CiaZ9eRpL5gdLfXZ
# qbId5RsCAwEAAaOCATowggE2MA8GA1UdEwEB/wQFMAMBAf8wHQYDVR0OBBYEFOzX
# 44LScV1kTN8uZz/nupiuHA9PMB8GA1UdIwQYMBaAFEXroq/0ksuCMS1Ri6enIZ3z
# bcgPMA4GA1UdDwEB/wQEAwIBhjB5BggrBgEFBQcBAQRtMGswJAYIKwYBBQUHMAGG
# GGh0dHA6Ly9vY3NwLmRpZ2ljZXJ0LmNvbTBDBggrBgEFBQcwAoY3aHR0cDovL2Nh
# Y2VydHMuZGlnaWNlcnQuY29tL0RpZ2lDZXJ0QXNzdXJlZElEUm9vdENBLmNydDBF
# BgNVHR8EPjA8MDqgOKA2hjRodHRwOi8vY3JsMy5kaWdpY2VydC5jb20vRGlnaUNl
# cnRBc3N1cmVkSURSb290Q0EuY3JsMBEGA1UdIAQKMAgwBgYEVR0gADANBgkqhkiG
# 9w0BAQwFAAOCAQEAcKC/Q1xV5zhfoKN0Gz22Ftf3v1cHvZqsoYcs7IVeqRq7IviH
# GmlUIu2kiHdtvRoU9BNKei8ttzjv9P+Aufih9/Jy3iS8UgPITtAq3votVs/59Pes
# MHqai7Je1M/RQ0SbQyHrlnKhSLSZy51PpwYDE3cnRNTnf+hZqPC/Lwum6fI0POz3
# A8eHqNJMQBk1RmppVLC4oVaO7KTVPeix3P0c2PR3WlxUjG/voVA9/HYJaISfb8rb
# II01YBwCA8sgsKxYoA5AY8WYIsGyWfVVa88nq2x2zm8jLfR+cWojayL/ErhULSd+
# 2DrZ8LaHlv1b0VysGMNNn3O3AamfV6peKOK5lDCCBrQwggScoAMCAQICEA3HrFcF
# /yGZLkBDIgw6SYYwDQYJKoZIhvcNAQELBQAwYjELMAkGA1UEBhMCVVMxFTATBgNV
# BAoTDERpZ2lDZXJ0IEluYzEZMBcGA1UECxMQd3d3LmRpZ2ljZXJ0LmNvbTEhMB8G
# A1UEAxMYRGlnaUNlcnQgVHJ1c3RlZCBSb290IEc0MB4XDTI1MDUwNzAwMDAwMFoX
# DTM4MDExNDIzNTk1OVowaTELMAkGA1UEBhMCVVMxFzAVBgNVBAoTDkRpZ2lDZXJ0
# LCBJbmMuMUEwPwYDVQQDEzhEaWdpQ2VydCBUcnVzdGVkIEc0IFRpbWVTdGFtcGlu
# ZyBSU0E0MDk2IFNIQTI1NiAyMDI1IENBMTCCAiIwDQYJKoZIhvcNAQEBBQADggIP
# ADCCAgoCggIBALR4MdMKmEFyvjxGwBysddujRmh0tFEXnU2tjQ2UtZmWgyxU7UNq
# EY81FzJsQqr5G7A6c+Gh/qm8Xi4aPCOo2N8S9SLrC6Kbltqn7SWCWgzbNfiR+2fk
# HUiljNOqnIVD/gG3SYDEAd4dg2dDGpeZGKe+42DFUF0mR/vtLa4+gKPsYfwEu7EE
# bkC9+0F2w4QJLVSTEG8yAR2CQWIM1iI5PHg62IVwxKSpO0XaF9DPfNBKS7Zazch8
# NF5vp7eaZ2CVNxpqumzTCNSOxm+SAWSuIr21Qomb+zzQWKhxKTVVgtmUPAW35xUU
# FREmDrMxSNlr/NsJyUXzdtFUUt4aS4CEeIY8y9IaaGBpPNXKFifinT7zL2gdFpBP
# 9qh8SdLnEut/GcalNeJQ55IuwnKCgs+nrpuQNfVmUB5KlCX3ZA4x5HHKS+rqBvKW
# xdCyQEEGcbLe1b8Aw4wJkhU1JrPsFfxW1gaou30yZ46t4Y9F20HHfIY4/6vHespY
# MQmUiote8ladjS/nJ0+k6MvqzfpzPDOy5y6gqztiT96Fv/9bH7mQyogxG9QEPHrP
# V6/7umw052AkyiLA6tQbZl1KhBtTasySkuJDpsZGKdlsjg4u70EwgWbVRSX1Wd4+
# zoFpp4Ra+MlKM2baoD6x0VR4RjSpWM8o5a6D8bpfm4CLKczsG7ZrIGNTAgMBAAGj
# ggFdMIIBWTASBgNVHRMBAf8ECDAGAQH/AgEAMB0GA1UdDgQWBBTvb1NK6eQGfHrK
# 4pBW9i/USezLTjAfBgNVHSMEGDAWgBTs1+OC0nFdZEzfLmc/57qYrhwPTzAOBgNV
# HQ8BAf8EBAMCAYYwEwYDVR0lBAwwCgYIKwYBBQUHAwgwdwYIKwYBBQUHAQEEazBp
# MCQGCCsGAQUFBzABhhhodHRwOi8vb2NzcC5kaWdpY2VydC5jb20wQQYIKwYBBQUH
# MAKGNWh0dHA6Ly9jYWNlcnRzLmRpZ2ljZXJ0LmNvbS9EaWdpQ2VydFRydXN0ZWRS
# b290RzQuY3J0MEMGA1UdHwQ8MDowOKA2oDSGMmh0dHA6Ly9jcmwzLmRpZ2ljZXJ0
# LmNvbS9EaWdpQ2VydFRydXN0ZWRSb290RzQuY3JsMCAGA1UdIAQZMBcwCAYGZ4EM
# AQQCMAsGCWCGSAGG/WwHATANBgkqhkiG9w0BAQsFAAOCAgEAF877FoAc/gc9EXZx
# ML2+C8i1NKZ/zdCHxYgaMH9Pw5tcBnPw6O6FTGNpoV2V4wzSUGvI9NAzaoQk97fr
# PBtIj+ZLzdp+yXdhOP4hCFATuNT+ReOPK0mCefSG+tXqGpYZ3essBS3q8nL2UwM+
# NMvEuBd/2vmdYxDCvwzJv2sRUoKEfJ+nN57mQfQXwcAEGCvRR2qKtntujB71WPYA
# gwPyWLKu6RnaID/B0ba2H3LUiwDRAXx1Neq9ydOal95CHfmTnM4I+ZI2rVQfjXQA
# 1WSjjf4J2a7jLzWGNqNX+DF0SQzHU0pTi4dBwp9nEC8EAqoxW6q17r0z0noDjs6+
# BFo+z7bKSBwZXTRNivYuve3L2oiKNqetRHdqfMTCW/NmKLJ9M+MtucVGyOxiDf06
# VXxyKkOirv6o02OoXN4bFzK0vlNMsvhlqgF2puE6FndlENSmE+9JGYxOGLS/D284
# NHNboDGcmWXfwXRy4kbu4QFhOm0xJuF2EZAOk5eCkhSxZON3rGlHqhpB/8MluDez
# ooIs8CVnrpHMiD2wL40mm53+/j7tFaxYKIqL0Q4ssd8xHZnIn/7GELH3IdvG2XlM
# 9q7WP/UwgOkw/HQtyRN62JK4S1C8uw3PdBunvAZapsiI5YKdvlarEvf8EA+8hcpS
# M9LHJmyrxaFtoza2zNaQ9k+5t1wwggbtMIIE1aADAgECAhAIT9wzT35FTtvDD4/5
# khg1MA0GCSqGSIb3DQEBCwUAMGkxCzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdp
# Q2VydCwgSW5jLjFBMD8GA1UEAxM4RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3Rh
# bXBpbmcgUlNBNDA5NiBTSEEyNTYgMjAyNSBDQTEwHhcNMjYwODA1MDAwMDAwWhcN
# MzcxMTA0MjM1OTU5WjBjMQswCQYDVQQGEwJVUzEXMBUGA1UEChMORGlnaUNlcnQs
# IEluYy4xOzA5BgNVBAMTMkRpZ2lDZXJ0IFNIQTI1NiBSU0E0MDk2IFRpbWVzdGFt
# cCBSZXNwb25kZXIgMjAyNiAxMIICIjANBgkqhkiG9w0BAQEFAAOCAg8AMIICCgKC
# AgEAtnum8sn+zUr41JtMZbP9OMYw+HwJDpG5xkIu/lqcfNYmMX81YmsUiHLbh9yk
# peWBGKTLhYBrAN9Tdg/QEzG32XcObmgIblnr0CoQ3WSAeDZ6nH6X6VkFyYkJw3QB
# JREwvm4UhLzSxmwPA7cFKRTEOMsmEEj6qJk/dqLEAL+oQYuOwE2UuiX1Vnul8YRe
# IyWd4kgLn9gq6LNXM0UplkR6jL/QHxmb6fMoGBJYbnaUI7XD6cKDpekK2SVMld4i
# DbzeHDtOaaxldH5IxuNusQ69nd8/ZXEiB5Hbxj3RlK13cX1W4DlFXKdv/CEhM8Cj
# 1vvlmvhNroyPdRGbbpBlgyf8Wdu5N6ByhFwURn0U6ozlPoxN22v+fviUhP+6DR54
# 7OZnpBMWDfei1f5sVGwiiW/KQTWOK97g+4RJpPzPNV4VYMAwO2jM2Aty2QYPVmOQ
# TJm0msuXnJrSbl2gf9JylpkJlWXqk1Q4LJsxz+TELoQCZIljbgvTJgoPU2R12ydv
# 8i1UqL/adelA0y7U9Pmmtbze9Xx3rtajC5SzQd1jgfwAwsa90v9YcSPdmeoyoBBA
# /27cCL237l5DTYYPDLQ4ON3OLTGWnvRb6jDrf/T75gMRfUzSLCBQfBusm9+mSWRl
# C/Df6S/e9Q8i13CuhzOT2Jx+V/nlbXM4QoBwlUAhelwwJT0CAwEAAaOCAZUwggGR
# MAwGA1UdEwEB/wQCMAAwHQYDVR0OBBYEFBTJY4owLtRK+26U8+bjQH717M3iMB8G
# A1UdIwQYMBaAFO9vU0rp5AZ8esrikFb2L9RJ7MtOMA4GA1UdDwEB/wQEAwIHgDAW
# BgNVHSUBAf8EDDAKBggrBgEFBQcDCDCBlQYIKwYBBQUHAQEEgYgwgYUwJAYIKwYB
# BQUHMAGGGGh0dHA6Ly9vY3NwLmRpZ2ljZXJ0LmNvbTBdBggrBgEFBQcwAoZRaHR0
# cDovL2NhY2VydHMuZGlnaWNlcnQuY29tL0RpZ2lDZXJ0VHJ1c3RlZEc0VGltZVN0
# YW1waW5nUlNBNDA5NlNIQTI1NjIwMjVDQTEuY3J0MF8GA1UdHwRYMFYwVKBSoFCG
# Tmh0dHA6Ly9jcmwzLmRpZ2ljZXJ0LmNvbS9EaWdpQ2VydFRydXN0ZWRHNFRpbWVT
# dGFtcGluZ1JTQTQwOTZTSEEyNTYyMDI1Q0ExLmNybDAgBgNVHSAEGTAXMAgGBmeB
# DAEEAjALBglghkgBhv1sBwEwDQYJKoZIhvcNAQELBQADggIBAI3FOmEenVIK35ms
# CYB+fShAsWvSYvLBItoNdAgQ2jIqrGsVsluXMJU/+mRebBc52s6lbKAvOVPXaizm
# KkMLLflEEKDZQx4CkS2t8aHPjkXha3hYZ010htFa3dhNgmalH5vuWvh3tTCf4frT
# S7gPtGc4Z/xaPhQ2AB1mR8eEe/WbH0RWHvVIl6VwQ3+g5FKNfN2N/DWJkf13w2H+
# 2GfqEfbd35Ww8CvoYBjLNIDTadcPWdgsjsiOaK/7EsKJgLjUNIVgvcaFOLLQ/Glr
# A+0ZHJoFUbOr5SJN8zykPspXIXlpDJY/gqFUZRROeab9GVgmhbdOJcD/63RhxPah
# FUGbckRONqMe6DYAv6/mOG0pWd3cPStsdcS7buj5DyniwRY8yooMH6ptx5vpP/pZ
# zBPBeZD2U4IsthyxB5Jaa8qrOkB5z160TXiM5ADMspZ0TfD9MJoq0tFpFPssKRFh
# WeEDYPvcUuN7U7lvcdHl4ezQ3NT/7Ffs1sR1yh/LRbdZ3B3Vc6q2WmD8mDC0p9kz
# l2o73iVtS946IkEj7FkRsZGww1teYxERROC745xrtjvcw9ZyyUjHZWGRIpJeMNsP
# quCDf0fkyHtB+J4AiNZqCQk23rxh+KbpyMTNVKItJ5l92Svl20U9NbqMBOVYl1h5
# 4NEYLJq1/xHWFKPNK903zJZA9P2DMYIFvjCCBboCAQEwYjBOMR4wHAYDVQQDDBV3
# b3JrcGxhY2VjbG91ZGh1Yi5jb20xLDAqBgkqhkiG9w0BCQEWHWNvbnRhY3RAd29y
# a3BsYWNlY2xvdWRodWIuY29tAhAebu87xzjhs0Q4yPEDH+JoMA0GCWCGSAFlAwQC
# AQUAoIGEMBgGCisGAQQBgjcCAQwxCjAIoAKAAKECgAAwGQYJKoZIhvcNAQkDMQwG
# CisGAQQBgjcCAQQwHAYKKwYBBAGCNwIBCzEOMAwGCisGAQQBgjcCARUwLwYJKoZI
# hvcNAQkEMSIEIGZipSzaRh5ly6dsgP95D3YHzCAgzsHO2wCbdM26rUkzMA0GCSqG
# SIb3DQEBAQUABIIBgKggxIhzxVCQh0wMwJ3j5Sx/+lSObaw5KPdkWc7TYNsvwApt
# 91TuRBUcUSkv3fytVkQGVCbuZ3kq4CU3YYa6WryVRg3GtrBAhM9NkK90aZDjldXQ
# uyDncVI9/WCT2q+QFh5uR6KSc//Gn0oJcHCrVJP4xLRYKvMeuUQUkh6g6GmPDSvU
# GvciQl98InrKxpwIIJ+ITq4DPb7aPuYmvQUkNzdAN62LKlyilC29fax+DYG2Q1+w
# qvciZNR/9MmMa1Vl4J9z85JlR/WZTc5q9HrAxxIUlC/NTnJ0+W+R1eUIRYamUaXg
# DpT1MHJvPL24wvjHHKWFsfiNUlagb5gdxkHdjkaB6YmQFnsiwmrwoT/t5LdGmiAD
# l1vnXK5cXrrUFixvLhvhUoZS0mQ4BkpDnOfIOLX+KGxxSq2+KUJSN+IKXXmOmKv4
# 42Etv6um9w63bektHjvOU2t1g0umyDZ2ybO1eh+V62NH4xWvNM5RNtXUgrxigi7R
# W/Mh7mUqy1EbTWiP2aGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxMDQy
# NDJaMC8GCSqGSIb3DQEJBDEiBCA6XbsFIpscwl0tVrSxMcvqcqhCFr0UScDTHRim
# uyAlZTANBgkqhkiG9w0BAQEFAASCAgCQySG9uSGCAYuYJ1LaWPA46u/d8F/UZp4f
# Q0Mmf/HW3MjguODSe7F0HXLhcFUC7MzEZXC5ZQ6W9B/cCB5XI9wWpyNCbRR5LeNk
# lQSVB/9C9xmu8Z0plcWzjUlgWAtJugV9pTOnEXlH8tFzSMGbABEYWUMg/NQqjj27
# Z9oe0C0O7N2H88DaJtDApYgRU5PM+1c6EBU/AhrBdFEBW4t0ZprxT+vu/yYCQYY1
# ukr2RL16ljzU5G7ETvJkRD7tkjKKkeocqngrhDFavjshy5SudseUfhMDoIy2IpaL
# fUXDui5VLeGSZs1uvcEOvdpLEe4Whdng7cxc0BsIAt8OdENuBqZkuJYreAtdWr92
# LtxingkeWDORAKbtAT+SppUCsjWWcunNkO5BJY0IAxLxfV5zEYwIHmDCITuYK1PO
# 7huGj1NeIJcGii/Kt9hOAjBXHXMFD8N2tXRM82RY73lGL+5+BX6wc7tvDlHuFXpV
# ETdd4P8CPQvSIsm8Gw3i/2IzUFs7nrErK0cSHfbePin6YE9yXogbMhnQgWh2iy09
# V2IwiDmiaHH4Gx7yTZc6Z3NtrXV06QWappBvkVaLhg0XcQyvSeBxMj12k5w5llW1
# 5phjbHNjQi66Zszjx/aLDtXrmejlYKpdtZnolz/pAn4dHMfNXNmZZK0bjzZ3WIaA
# KqEokKF1Yg==
# SIG # End signature block
