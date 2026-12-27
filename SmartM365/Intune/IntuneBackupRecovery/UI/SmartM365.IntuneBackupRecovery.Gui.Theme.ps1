#Requires -Version 7.5
<#
.SYNOPSIS
    Shared look of the Smart Intune Backup & Recovery windows.

.DESCRIPTION
    Dot-sourced by each window script. Contains the WPF styles (colors, buttons, fields, lists,
    tabs, tables, scroll bars, cards) and a few display functions. It holds no backup, restore or
    protection logic, connects to nothing and writes no file.

    A window declares the marker <!--IBR-THEME--> once inside <Window.Resources> and is loaded with
    New-IbrGuiThemedWindow: the styles replace the marker before the XAML is read, so the window can
    use {StaticResource ...} for the named styles.

.VERSION
    1.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

# Loaded here: the functions below name WPF types in their parameters.
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

$script:IbrGuiThemeMarker = '<!--IBR-THEME-->'

$script:IbrGuiThemeXaml = @'
        <SolidColorBrush x:Key="Ibr.Page" Color="#F5F8FB"/>
        <SolidColorBrush x:Key="Ibr.Surface" Color="#FFFFFF"/>
        <SolidColorBrush x:Key="Ibr.SurfaceAlt" Color="#F6FAFD"/>
        <SolidColorBrush x:Key="Ibr.Border" Color="#DDE7F0"/>
        <SolidColorBrush x:Key="Ibr.ButtonBorder" Color="#B9C8D7"/>
        <SolidColorBrush x:Key="Ibr.FieldBorder" Color="#8090A2"/>
        <SolidColorBrush x:Key="Ibr.Ink" Color="#1F2937"/>
        <SolidColorBrush x:Key="Ibr.Muted" Color="#5F6B7A"/>
        <SolidColorBrush x:Key="Ibr.Accent" Color="#0078D4"/>
        <SolidColorBrush x:Key="Ibr.AccentHover" Color="#106EBE"/>
        <SolidColorBrush x:Key="Ibr.AccentPressed" Color="#005A9E"/>
        <SolidColorBrush x:Key="Ibr.AccentSoft" Color="#E6F4FF"/>
        <SolidColorBrush x:Key="Ibr.AccentSoftBorder" Color="#B9DDF7"/>
        <SolidColorBrush x:Key="Ibr.AccentText" Color="#005A9E"/>
        <SolidColorBrush x:Key="Ibr.Hover" Color="#F1F8FE"/>
        <SolidColorBrush x:Key="Ibr.Disabled" Color="#EEF2F6"/>
        <SolidColorBrush x:Key="Ibr.DisabledText" Color="#66727F"/>
        <SolidColorBrush x:Key="Ibr.DisabledBorder" Color="#D3DCE5"/>
        <SolidColorBrush x:Key="Ibr.Danger" Color="#B42318"/>
        <SolidColorBrush x:Key="Ibr.DangerHover" Color="#9B1C12"/>
        <SolidColorBrush x:Key="Ibr.DangerPressed" Color="#7A160E"/>
        <SolidColorBrush x:Key="Ibr.DangerSoft" Color="#FEF0EE"/>
        <SolidColorBrush x:Key="Ibr.SuccessSoft" Color="#E7F6EC"/>
        <SolidColorBrush x:Key="Ibr.SuccessText" Color="#025C37"/>
        <SolidColorBrush x:Key="Ibr.WarningSoft" Color="#FFF4E5"/>
        <SolidColorBrush x:Key="Ibr.WarningText" Color="#8A3B00"/>
        <SolidColorBrush x:Key="Ibr.Thumb" Color="#9AA8B7"/>
        <SolidColorBrush x:Key="Ibr.ThumbHover" Color="#6F7F90"/>
        <SolidColorBrush x:Key="Ibr.OnAccent" Color="#FFFFFF"/>

        <Style x:Key="Ibr.FocusRing">
            <Setter Property="Control.Template">
                <Setter.Value>
                    <ControlTemplate>
                        <Rectangle Margin="-3" RadiusX="9" RadiusY="9" Stroke="#0078D4" StrokeThickness="2" SnapsToDevicePixels="True"/>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="Ibr.FocusRingTight">
            <Setter Property="Control.Template">
                <Setter.Value>
                    <ControlTemplate>
                        <Rectangle Margin="-5,-4" RadiusX="6" RadiusY="6" Stroke="#0078D4" StrokeThickness="2" SnapsToDevicePixels="True"/>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="Button">
            <Setter Property="Height" Value="34"/>
            <Setter Property="MinWidth" Value="84"/>
            <Setter Property="Padding" Value="14,0"/>
            <Setter Property="Margin" Value="0,0,8,0"/>
            <Setter Property="Background" Value="{StaticResource Ibr.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Ibr.ButtonBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="HorizontalContentAlignment" Value="Center"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource Ibr.FocusRing}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="Root" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="8" SnapsToDevicePixels="True">
                            <ContentPresenter Margin="{TemplateBinding Padding}" HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}" RecognizesAccessKey="True"/>
                        </Border>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="{StaticResource Ibr.Hover}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
                </Trigger>
                <Trigger Property="IsPressed" Value="True">
                    <Setter Property="Background" Value="{StaticResource Ibr.AccentSoft}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.AccentPressed}"/>
                </Trigger>
                <Trigger Property="IsEnabled" Value="False">
                    <Setter Property="Background" Value="{StaticResource Ibr.Disabled}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.DisabledBorder}"/>
                    <Setter Property="Foreground" Value="{StaticResource Ibr.DisabledText}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style x:Key="PrimaryButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
            <Setter Property="Background" Value="{StaticResource Ibr.Accent}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.OnAccent}"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="{StaticResource Ibr.AccentHover}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.AccentHover}"/>
                </Trigger>
                <Trigger Property="IsPressed" Value="True">
                    <Setter Property="Background" Value="{StaticResource Ibr.AccentPressed}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.AccentPressed}"/>
                </Trigger>
                <Trigger Property="IsEnabled" Value="False">
                    <Setter Property="Background" Value="{StaticResource Ibr.Disabled}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.DisabledBorder}"/>
                    <Setter Property="Foreground" Value="{StaticResource Ibr.DisabledText}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style x:Key="DangerButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
            <Setter Property="Background" Value="{StaticResource Ibr.Danger}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Ibr.Danger}"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.OnAccent}"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="{StaticResource Ibr.DangerHover}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.DangerHover}"/>
                </Trigger>
                <Trigger Property="IsPressed" Value="True">
                    <Setter Property="Background" Value="{StaticResource Ibr.DangerPressed}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.DangerPressed}"/>
                </Trigger>
                <Trigger Property="IsEnabled" Value="False">
                    <Setter Property="Background" Value="{StaticResource Ibr.Disabled}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.DisabledBorder}"/>
                    <Setter Property="Foreground" Value="{StaticResource Ibr.DisabledText}"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style TargetType="TextBox">
            <Setter Property="MinHeight" Value="34"/>
            <Setter Property="Padding" Value="8,4"/>
            <Setter Property="Background" Value="{StaticResource Ibr.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Ibr.FieldBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="CaretBrush" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="SelectionBrush" Value="{StaticResource Ibr.Accent}"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Grid SnapsToDevicePixels="True">
                            <Border x:Name="Root" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6"/>
                            <Border x:Name="Focus" BorderBrush="{StaticResource Ibr.Accent}" BorderThickness="2" CornerRadius="6" Visibility="Collapsed"/>
                            <ScrollViewer x:Name="PART_ContentHost" Margin="1" Padding="{TemplateBinding Padding}" Focusable="False" VerticalContentAlignment="{TemplateBinding VerticalContentAlignment}"/>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsReadOnly" Value="True">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.SurfaceAlt}"/>
                            </Trigger>
                            <Trigger Property="Tag" Value="Error">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.Danger}"/>
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.DangerSoft}"/>
                                <Setter TargetName="Focus" Property="BorderBrush" Value="{StaticResource Ibr.Danger}"/>
                            </Trigger>
                            <Trigger Property="IsKeyboardFocused" Value="True">
                                <Setter TargetName="Focus" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.Disabled}"/>
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.DisabledBorder}"/>
                                <Setter Property="Foreground" Value="{StaticResource Ibr.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="PasswordBox">
            <Setter Property="MinHeight" Value="34"/>
            <Setter Property="Padding" Value="8,4"/>
            <Setter Property="Background" Value="{StaticResource Ibr.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Ibr.FieldBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="CaretBrush" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="SelectionBrush" Value="{StaticResource Ibr.Accent}"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="PasswordBox">
                        <Grid SnapsToDevicePixels="True">
                            <Border x:Name="Root" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6"/>
                            <Border x:Name="Focus" BorderBrush="{StaticResource Ibr.Accent}" BorderThickness="2" CornerRadius="6" Visibility="Collapsed"/>
                            <ScrollViewer x:Name="PART_ContentHost" Margin="1" Padding="{TemplateBinding Padding}" Focusable="False" VerticalContentAlignment="{TemplateBinding VerticalContentAlignment}"/>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
                            </Trigger>
                            <Trigger Property="Tag" Value="Error">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.Danger}"/>
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.DangerSoft}"/>
                                <Setter TargetName="Focus" Property="BorderBrush" Value="{StaticResource Ibr.Danger}"/>
                            </Trigger>
                            <Trigger Property="IsKeyboardFocused" Value="True">
                                <Setter TargetName="Focus" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.Disabled}"/>
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.DisabledBorder}"/>
                                <Setter Property="Foreground" Value="{StaticResource Ibr.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="ComboBoxItem">
            <Setter Property="Padding" Value="8,6"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="HorizontalContentAlignment" Value="Stretch"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ComboBoxItem">
                        <Border x:Name="Root" Background="Transparent" BorderBrush="Transparent" BorderThickness="1" CornerRadius="4" Padding="{TemplateBinding Padding}">
                            <ContentPresenter/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.AccentSoft}"/>
                                <Setter Property="Foreground" Value="{StaticResource Ibr.AccentText}"/>
                            </Trigger>
                            <Trigger Property="IsHighlighted" Value="True">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.AccentSoft}"/>
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter Property="Foreground" Value="{StaticResource Ibr.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="ComboBox">
            <Setter Property="MinHeight" Value="34"/>
            <Setter Property="Padding" Value="8,4"/>
            <Setter Property="Background" Value="{StaticResource Ibr.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Ibr.FieldBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="MaxDropDownHeight" Value="320"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ComboBox">
                        <Grid SnapsToDevicePixels="True">
                            <Border x:Name="Root" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6"/>
                            <Border x:Name="Focus" BorderBrush="{StaticResource Ibr.Accent}" BorderThickness="2" CornerRadius="6" Visibility="Collapsed"/>
                            <ToggleButton Focusable="False" ClickMode="Press" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
                                <ToggleButton.Template>
                                    <ControlTemplate TargetType="ToggleButton">
                                        <Border Background="Transparent"/>
                                    </ControlTemplate>
                                </ToggleButton.Template>
                            </ToggleButton>
                            <DockPanel IsHitTestVisible="False">
                                <Path x:Name="Arrow" DockPanel.Dock="Right" Margin="4,0,12,0" VerticalAlignment="Center" Data="M0,0 L4,4 L8,0" Stroke="{StaticResource Ibr.Muted}" StrokeThickness="1.5"/>
                                <ContentPresenter Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}" Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}" ContentStringFormat="{TemplateBinding SelectionBoxItemStringFormat}"/>
                            </DockPanel>
                            <Popup x:Name="PART_Popup" Placement="Bottom" AllowsTransparency="True" Focusable="False" IsOpen="{TemplateBinding IsDropDownOpen}">
                                <Border Margin="0,2,0,6" Background="{StaticResource Ibr.Surface}" BorderBrush="{StaticResource Ibr.ButtonBorder}" BorderThickness="1" CornerRadius="6" Padding="3" MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}" MaxHeight="{TemplateBinding MaxDropDownHeight}">
                                    <ScrollViewer>
                                        <ItemsPresenter KeyboardNavigation.DirectionalNavigation="Contained"/>
                                    </ScrollViewer>
                                </Border>
                            </Popup>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
                            </Trigger>
                            <Trigger Property="Tag" Value="Error">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.Danger}"/>
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.DangerSoft}"/>
                                <Setter TargetName="Focus" Property="BorderBrush" Value="{StaticResource Ibr.Danger}"/>
                            </Trigger>
                            <Trigger Property="IsKeyboardFocusWithin" Value="True">
                                <Setter TargetName="Focus" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.Disabled}"/>
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.DisabledBorder}"/>
                                <Setter TargetName="Arrow" Property="Stroke" Value="{StaticResource Ibr.Thumb}"/>
                                <Setter Property="Foreground" Value="{StaticResource Ibr.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="CheckBox">
            <Setter Property="Margin" Value="0,4,16,4"/>
            <Setter Property="VerticalAlignment" Value="Center"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="Background" Value="{StaticResource Ibr.Surface}"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource Ibr.FocusRingTight}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="CheckBox">
                        <Grid Background="Transparent">
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="Auto"/>
                                <ColumnDefinition Width="*"/>
                            </Grid.ColumnDefinitions>
                            <Border x:Name="Box" Width="18" Height="18" CornerRadius="4" VerticalAlignment="Center" Background="{TemplateBinding Background}" BorderBrush="{StaticResource Ibr.FieldBorder}" BorderThickness="1.5">
                                <Grid>
                                    <Path x:Name="Tick" Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center" Data="M0,4 L3.5,7.5 L10,0.5" Stroke="{StaticResource Ibr.OnAccent}" StrokeThickness="2"/>
                                    <Rectangle x:Name="Mixed" Visibility="Collapsed" Width="9" Height="2" Fill="{StaticResource Ibr.OnAccent}"/>
                                </Grid>
                            </Border>
                            <ContentPresenter x:Name="Label" Grid.Column="1" Margin="8,0,0,0" VerticalAlignment="{TemplateBinding VerticalContentAlignment}" RecognizesAccessKey="True"/>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="HasContent" Value="False">
                                <Setter TargetName="Label" Property="Visibility" Value="Collapsed"/>
                            </Trigger>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Box" Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="Tick" Property="Visibility" Value="Visible"/>
                                <Setter TargetName="Box" Property="Background" Value="{StaticResource Ibr.Accent}"/>
                                <Setter TargetName="Box" Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsChecked" Value="{x:Null}">
                                <Setter TargetName="Mixed" Property="Visibility" Value="Visible"/>
                                <Setter TargetName="Box" Property="Background" Value="{StaticResource Ibr.Accent}"/>
                                <Setter TargetName="Box" Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
                            </Trigger>
                            <Trigger Property="Tag" Value="Error">
                                <Setter TargetName="Box" Property="BorderBrush" Value="{StaticResource Ibr.Danger}"/>
                                <Setter TargetName="Box" Property="Background" Value="{StaticResource Ibr.DangerSoft}"/>
                            </Trigger>
                            <MultiTrigger>
                                <MultiTrigger.Conditions>
                                    <Condition Property="Tag" Value="Error"/>
                                    <Condition Property="IsChecked" Value="True"/>
                                </MultiTrigger.Conditions>
                                <Setter TargetName="Tick" Property="Stroke" Value="{StaticResource Ibr.Danger}"/>
                            </MultiTrigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Box" Property="Background" Value="{StaticResource Ibr.Disabled}"/>
                                <Setter TargetName="Box" Property="BorderBrush" Value="{StaticResource Ibr.ButtonBorder}"/>
                                <Setter TargetName="Tick" Property="Stroke" Value="{StaticResource Ibr.DisabledText}"/>
                                <Setter TargetName="Mixed" Property="Fill" Value="{StaticResource Ibr.DisabledText}"/>
                                <Setter Property="Foreground" Value="{StaticResource Ibr.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="GridCheckBox" TargetType="CheckBox" BasedOn="{StaticResource {x:Type CheckBox}}">
            <Setter Property="Margin" Value="0"/>
            <Setter Property="HorizontalAlignment" Value="Center"/>
            <Setter Property="IsHitTestVisible" Value="False"/>
            <Setter Property="Focusable" Value="False"/>
        </Style>
        <Style x:Key="GridCheckBoxEdit" TargetType="CheckBox" BasedOn="{StaticResource {x:Type CheckBox}}">
            <Setter Property="Margin" Value="0"/>
            <Setter Property="HorizontalAlignment" Value="Center"/>
        </Style>

        <Style TargetType="TabControl">
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Padding" Value="0"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabControl">
                        <Grid KeyboardNavigation.TabNavigation="Local">
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                            </Grid.RowDefinitions>
                            <WrapPanel x:Name="HeaderPanel" IsItemsHost="True" Margin="3,3,0,5" KeyboardNavigation.TabIndex="1" KeyboardNavigation.TabNavigation="Once"/>
                            <Border Grid.Row="1" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" KeyboardNavigation.TabIndex="2" KeyboardNavigation.TabNavigation="Local" KeyboardNavigation.DirectionalNavigation="Contained">
                                <ContentPresenter x:Name="PART_SelectedContentHost" ContentSource="SelectedContent" Margin="{TemplateBinding Padding}"/>
                            </Border>
                        </Grid>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <!-- The tab colors sit on the title only: set on the TabItem, its content would inherit them. -->
        <Style TargetType="TabItem">
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="Background" Value="{StaticResource Ibr.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Ibr.Border}"/>
            <Setter Property="Padding" Value="16,0"/>
            <Setter Property="Height" Value="32"/>
            <Setter Property="Margin" Value="0,0,8,5"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource Ibr.FocusRing}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabItem">
                        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="8" SnapsToDevicePixels="True">
                            <ContentPresenter x:Name="Title" ContentSource="Header" Margin="{TemplateBinding Padding}" HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="True" TextElement.FontWeight="SemiBold" TextElement.Foreground="{StaticResource Ibr.Muted}"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="Title" Property="TextElement.Foreground" Value="{StaticResource Ibr.AccentText}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Title" Property="TextElement.Foreground" Value="{StaticResource Ibr.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="{StaticResource Ibr.Hover}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.AccentSoftBorder}"/>
                </Trigger>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="{StaticResource Ibr.AccentSoft}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
                </Trigger>
                <Trigger Property="IsEnabled" Value="False">
                    <Setter Property="Background" Value="{StaticResource Ibr.Disabled}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Ibr.DisabledBorder}"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style x:Key="Ibr.ScrollPage" TargetType="RepeatButton">
            <Setter Property="Focusable" Value="False"/>
            <Setter Property="IsTabStop" Value="False"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="RepeatButton">
                        <Border Background="Transparent"/>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="Ibr.ScrollThumb" TargetType="Thumb">
            <Setter Property="IsTabStop" Value="False"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Thumb">
                        <Border Background="Transparent">
                            <Border x:Name="Bar" Margin="3" CornerRadius="3" Background="{StaticResource Ibr.Thumb}"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Bar" Property="Background" Value="{StaticResource Ibr.ThumbHover}"/>
                            </Trigger>
                            <Trigger Property="IsDragging" Value="True">
                                <Setter TargetName="Bar" Property="Background" Value="{StaticResource Ibr.Accent}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <ControlTemplate x:Key="Ibr.ScrollBarVertical" TargetType="ScrollBar">
            <Border Background="{TemplateBinding Background}">
                <Track x:Name="PART_Track" IsDirectionReversed="True">
                    <Track.Resources>
                        <sys:Double xmlns:sys="clr-namespace:System;assembly=mscorlib" x:Key="{x:Static SystemParameters.VerticalScrollBarButtonHeightKey}">56</sys:Double>
                    </Track.Resources>
                    <Track.DecreaseRepeatButton>
                        <RepeatButton Command="ScrollBar.PageUpCommand" Style="{StaticResource Ibr.ScrollPage}"/>
                    </Track.DecreaseRepeatButton>
                    <Track.IncreaseRepeatButton>
                        <RepeatButton Command="ScrollBar.PageDownCommand" Style="{StaticResource Ibr.ScrollPage}"/>
                    </Track.IncreaseRepeatButton>
                    <Track.Thumb>
                        <Thumb Style="{StaticResource Ibr.ScrollThumb}"/>
                    </Track.Thumb>
                </Track>
            </Border>
        </ControlTemplate>
        <ControlTemplate x:Key="Ibr.ScrollBarHorizontal" TargetType="ScrollBar">
            <Border Background="{TemplateBinding Background}">
                <Track x:Name="PART_Track">
                    <Track.Resources>
                        <sys:Double xmlns:sys="clr-namespace:System;assembly=mscorlib" x:Key="{x:Static SystemParameters.HorizontalScrollBarButtonWidthKey}">56</sys:Double>
                    </Track.Resources>
                    <Track.DecreaseRepeatButton>
                        <RepeatButton Command="ScrollBar.PageLeftCommand" Style="{StaticResource Ibr.ScrollPage}"/>
                    </Track.DecreaseRepeatButton>
                    <Track.IncreaseRepeatButton>
                        <RepeatButton Command="ScrollBar.PageRightCommand" Style="{StaticResource Ibr.ScrollPage}"/>
                    </Track.IncreaseRepeatButton>
                    <Track.Thumb>
                        <Thumb Style="{StaticResource Ibr.ScrollThumb}"/>
                    </Track.Thumb>
                </Track>
            </Border>
        </ControlTemplate>
        <Style TargetType="ScrollBar">
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="Width" Value="14"/>
            <Setter Property="MinWidth" Value="14"/>
            <Setter Property="Template" Value="{StaticResource Ibr.ScrollBarVertical}"/>
            <Style.Triggers>
                <Trigger Property="Orientation" Value="Horizontal">
                    <Setter Property="Width" Value="Auto"/>
                    <Setter Property="MinWidth" Value="0"/>
                    <Setter Property="Height" Value="14"/>
                    <Setter Property="MinHeight" Value="14"/>
                    <Setter Property="Template" Value="{StaticResource Ibr.ScrollBarHorizontal}"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style x:Key="Ibr.HeaderGripper" TargetType="Thumb">
            <Setter Property="Width" Value="8"/>
            <Setter Property="Cursor" Value="SizeWE"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Thumb">
                        <Border Background="Transparent"/>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="DataGridColumnHeader">
            <Setter Property="Height" Value="32"/>
            <Setter Property="Padding" Value="8,0"/>
            <Setter Property="Background" Value="{StaticResource Ibr.SurfaceAlt}"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Muted}"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="DataGridColumnHeader">
                        <Grid>
                            <Border x:Name="Root" Background="{TemplateBinding Background}" BorderBrush="{StaticResource Ibr.Border}" BorderThickness="0,0,1,1">
                                <DockPanel Margin="{TemplateBinding Padding}">
                                    <Path x:Name="Sort" DockPanel.Dock="Right" Visibility="Collapsed" Margin="6,0,0,0" VerticalAlignment="Center" Fill="{StaticResource Ibr.AccentText}" Data="M0,5 L4,0 L8,5 Z"/>
                                    <ContentPresenter VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/>
                                </DockPanel>
                            </Border>
                            <Thumb x:Name="PART_LeftHeaderGripper" HorizontalAlignment="Left" Style="{StaticResource Ibr.HeaderGripper}"/>
                            <Thumb x:Name="PART_RightHeaderGripper" HorizontalAlignment="Right" Style="{StaticResource Ibr.HeaderGripper}"/>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.AccentSoft}"/>
                            </Trigger>
                            <Trigger Property="SortDirection" Value="Ascending">
                                <Setter TargetName="Sort" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="SortDirection" Value="Descending">
                                <Setter TargetName="Sort" Property="Visibility" Value="Visible"/>
                                <Setter TargetName="Sort" Property="Data" Value="M0,0 L8,0 L4,5 Z"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="DataGridRow">
            <Setter Property="Background" Value="{StaticResource Ibr.Surface}"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="{StaticResource Ibr.Hover}"/>
                </Trigger>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="{StaticResource Ibr.AccentSoft}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <!-- Without its own color, WPF writes a selected line in white once the table has the focus. -->
        <Style TargetType="DataGridCell">
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="Padding" Value="5,0"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="DataGridCell">
                        <Border x:Name="Root" Background="Transparent" BorderBrush="Transparent" BorderThickness="1" SnapsToDevicePixels="True">
                            <ContentPresenter Margin="{TemplateBinding Padding}" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsKeyboardFocusWithin" Value="True">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter Property="Foreground" Value="{StaticResource Ibr.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="DataGrid">
            <Setter Property="AutoGenerateColumns" Value="False"/>
            <Setter Property="CanUserAddRows" Value="False"/>
            <Setter Property="CanUserDeleteRows" Value="False"/>
            <Setter Property="HeadersVisibility" Value="Column"/>
            <Setter Property="GridLinesVisibility" Value="Horizontal"/>
            <Setter Property="HorizontalGridLinesBrush" Value="{StaticResource Ibr.Border}"/>
            <Setter Property="Background" Value="{StaticResource Ibr.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Ibr.Border}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="RowHeight" Value="28"/>
            <Setter Property="SelectionMode" Value="Single"/>
            <Setter Property="VirtualizingPanel.VirtualizationMode" Value="Recycling"/>
        </Style>

        <Style x:Key="GridText" TargetType="TextBlock">
            <Setter Property="Margin" Value="2,0"/>
            <Setter Property="VerticalAlignment" Value="Center"/>
            <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
            <Setter Property="ToolTip" Value="{Binding Text, RelativeSource={RelativeSource Self}}"/>
            <Style.Triggers>
                <Trigger Property="Text" Value="">
                    <Setter Property="ToolTip" Value="{x:Null}"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <!-- The selected line is the Tab stop, not the tree: a tree gives the focus back to that line, and Shift+Tab could never leave it. -->
        <Style TargetType="TreeView">
            <Setter Property="IsTabStop" Value="False"/>
            <Setter Property="KeyboardNavigation.TabNavigation" Value="Local"/>
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/>
        </Style>
        <Style TargetType="TreeViewItem">
            <Setter Property="IsTabStop" Value="False"/>
            <Setter Property="KeyboardNavigation.TabNavigation" Value="Continue"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="Padding" Value="8,6"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TreeViewItem">
                        <StackPanel>
                            <Border x:Name="Root" Background="Transparent" BorderBrush="Transparent" BorderThickness="2" CornerRadius="6" Padding="{TemplateBinding Padding}">
                                <DockPanel>
                                    <ToggleButton x:Name="Expander" Width="14" Margin="0,0,4,0" Focusable="False" ClickMode="Press" IsChecked="{Binding IsExpanded, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
                                        <ToggleButton.Template>
                                            <ControlTemplate TargetType="ToggleButton">
                                                <Border Background="Transparent">
                                                    <Path x:Name="Chevron" HorizontalAlignment="Center" VerticalAlignment="Center" Data="M0,0 L4,4 L0,8" Stroke="{StaticResource Ibr.Muted}" StrokeThickness="1.5"/>
                                                </Border>
                                                <ControlTemplate.Triggers>
                                                    <Trigger Property="IsChecked" Value="True">
                                                        <Setter TargetName="Chevron" Property="Data" Value="M0,0 L4,4 L8,0"/>
                                                    </Trigger>
                                                </ControlTemplate.Triggers>
                                            </ControlTemplate>
                                        </ToggleButton.Template>
                                    </ToggleButton>
                                    <ContentPresenter x:Name="PART_Header" ContentSource="Header" VerticalAlignment="Center"/>
                                </DockPanel>
                            </Border>
                            <ItemsPresenter x:Name="Children" Margin="14,0,0,0"/>
                        </StackPanel>
                        <ControlTemplate.Triggers>
                            <Trigger SourceName="Root" Property="IsMouseOver" Value="True">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.Hover}"/>
                            </Trigger>
                            <Trigger Property="HasItems" Value="False">
                                <Setter TargetName="Expander" Property="Visibility" Value="Hidden"/>
                            </Trigger>
                            <Trigger Property="IsExpanded" Value="False">
                                <Setter TargetName="Children" Property="Visibility" Value="Collapsed"/>
                            </Trigger>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Ibr.AccentSoft}"/>
                                <Setter TargetName="PART_Header" Property="TextElement.Foreground" Value="{StaticResource Ibr.AccentText}"/>
                            </Trigger>
                            <Trigger Property="IsKeyboardFocused" Value="True">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Ibr.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter Property="Foreground" Value="{StaticResource Ibr.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
            <Style.Triggers>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="IsTabStop" Value="True"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style TargetType="ProgressBar">
            <Setter Property="Height" Value="6"/>
            <Setter Property="Background" Value="{StaticResource Ibr.Border}"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Accent}"/>
            <Setter Property="BorderThickness" Value="0"/>
        </Style>
        <Style TargetType="ToolTip">
            <Setter Property="Background" Value="{StaticResource Ibr.Surface}"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Ibr.ButtonBorder}"/>
            <Setter Property="Padding" Value="8,5"/>
            <Setter Property="MaxWidth" Value="420"/>
        </Style>

        <Style x:Key="FieldLabel" TargetType="TextBlock">
            <Setter Property="Margin" Value="0,0,8,0"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Muted}"/>
            <Setter Property="VerticalAlignment" Value="Center"/>
        </Style>
        <Style x:Key="AppTitle" TargetType="TextBlock">
            <Setter Property="FontSize" Value="22"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
        </Style>
        <Style x:Key="SectionTitle" TargetType="TextBlock">
            <Setter Property="FontSize" Value="15"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Foreground" Value="{StaticResource Ibr.Ink}"/>
            <Setter Property="Margin" Value="0,0,0,8"/>
        </Style>
        <Style x:Key="Hint" TargetType="TextBlock">
            <Setter Property="Foreground" Value="{StaticResource Ibr.Muted}"/>
            <Setter Property="TextWrapping" Value="Wrap"/>
            <Setter Property="Margin" Value="0,0,0,8"/>
        </Style>
        <Style x:Key="ErrorText" TargetType="TextBlock">
            <Setter Property="Foreground" Value="{StaticResource Ibr.Danger}"/>
            <Setter Property="TextWrapping" Value="Wrap"/>
            <Setter Property="Margin" Value="0,4,0,0"/>
        </Style>
        <Style x:Key="Card" TargetType="Border">
            <Setter Property="Background" Value="{StaticResource Ibr.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Ibr.Border}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="CornerRadius" Value="8"/>
            <Setter Property="Padding" Value="14"/>
            <Setter Property="Margin" Value="0,0,0,10"/>
        </Style>
        <Style x:Key="Pill" TargetType="Border">
            <Setter Property="Background" Value="{StaticResource Ibr.AccentSoft}"/>
            <Setter Property="TextElement.Foreground" Value="{StaticResource Ibr.AccentText}"/>
            <Setter Property="TextElement.FontWeight" Value="SemiBold"/>
            <Setter Property="TextElement.FontSize" Value="12"/>
            <Setter Property="CornerRadius" Value="11"/>
            <Setter Property="Padding" Value="10,3"/>
            <Setter Property="Margin" Value="0,0,6,0"/>
            <Setter Property="HorizontalAlignment" Value="Left"/>
            <Setter Property="VerticalAlignment" Value="Center"/>
        </Style>
        <Style x:Key="PillSuccess" TargetType="Border" BasedOn="{StaticResource Pill}">
            <Setter Property="Background" Value="{StaticResource Ibr.SuccessSoft}"/>
            <Setter Property="TextElement.Foreground" Value="{StaticResource Ibr.SuccessText}"/>
        </Style>
        <Style x:Key="PillWarning" TargetType="Border" BasedOn="{StaticResource Pill}">
            <Setter Property="Background" Value="{StaticResource Ibr.WarningSoft}"/>
            <Setter Property="TextElement.Foreground" Value="{StaticResource Ibr.WarningText}"/>
        </Style>
        <Style x:Key="PillDanger" TargetType="Border" BasedOn="{StaticResource Pill}">
            <Setter Property="Background" Value="{StaticResource Ibr.DangerSoft}"/>
            <Setter Property="TextElement.Foreground" Value="{StaticResource Ibr.Danger}"/>
        </Style>
'@

$script:IbrGuiMessageXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="WidthAndHeight" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        Background="#F5F8FB" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IBR-THEME-->
    </Window.Resources>
    <DockPanel MinWidth="380" MaxWidth="640">
        <Border DockPanel.Dock="Bottom" Padding="16,12">
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button x:Name="AcceptButton" IsDefault="True" Style="{StaticResource PrimaryButton}"/>
                <Button x:Name="DeclineButton" IsCancel="True" Margin="0"/>
            </StackPanel>
        </Border>
        <Border Background="{StaticResource Ibr.Surface}" BorderBrush="{StaticResource Ibr.Border}" BorderThickness="0,0,0,1" Padding="16">
            <StackPanel>
                <Border x:Name="KindPill" Margin="0,0,0,10">
                    <TextBlock x:Name="KindText"/>
                </Border>
                <ScrollViewer MaxHeight="420" VerticalScrollBarVisibility="Auto">
                    <TextBlock x:Name="MessageText" TextWrapping="Wrap" Foreground="{StaticResource Ibr.Ink}"/>
                </ScrollViewer>
            </StackPanel>
        </Border>
    </DockPanel>
</Window>
'@

$script:IbrGuiPasswordXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Encrypted backup" SizeToContent="WidthAndHeight" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IBR-THEME-->
    </Window.Resources>
    <StackPanel Margin="16" Width="400">
        <Border Style="{StaticResource Card}">
            <StackPanel>
                <TextBlock x:Name="PromptText" TextWrapping="Wrap" Margin="0,0,0,8"/>
                <PasswordBox x:Name="PasswordInput" AutomationProperties.Name="Backup password"/>
            </StackPanel>
        </Border>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="AcceptButton" Content="Open" IsDefault="True" Style="{StaticResource PrimaryButton}"/>
            <Button x:Name="CancelButton" Content="Cancel" IsCancel="True" Margin="0"/>
        </StackPanel>
    </StackPanel>
</Window>
'@

$script:IbrGuiTermsXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Terms of use" Width="760" Height="600" MinWidth="480" MinHeight="360" WindowStartupLocation="CenterOwner"
        Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IBR-THEME-->
    </Window.Resources>
    <DockPanel Margin="16">
        <DockPanel DockPanel.Dock="Bottom" Margin="0,12,0,0">
            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
                <Button x:Name="AcceptButton" Content="I accept" Style="{StaticResource PrimaryButton}"/>
                <Button x:Name="DeclineButton" Content="I do not accept" IsCancel="True" Margin="0"/>
            </StackPanel>
            <TextBlock x:Name="TermsHintText" TextWrapping="Wrap" Margin="0,0,16,0" VerticalAlignment="Center" Foreground="{StaticResource Ibr.Muted}" Text="The application opens only if you accept. You can read this text again from the restore page."/>
        </DockPanel>
        <TextBox x:Name="TermsBox" IsReadOnly="True" TextWrapping="Wrap" Padding="12,10" VerticalScrollBarVisibility="Auto" VerticalContentAlignment="Top" AutomationProperties.Name="Terms of use"/>
    </DockPanel>
</Window>
'@

function New-IbrGuiThemedWindow {
    <#
    .SYNOPSIS
        Loads a window from XAML after replacing the theme marker with the shared styles.
    #>
    param([Parameter(Mandatory = $true)][string]$Xaml)
    $count = [regex]::Matches($Xaml, [regex]::Escape($script:IbrGuiThemeMarker)).Count
    if ($count -ne 1) { throw "The window must contain the theme marker once; found $count." }
    return [Windows.Markup.XamlReader]::Parse($Xaml.Replace($script:IbrGuiThemeMarker, $script:IbrGuiThemeXaml))
}

function Move-IbrGuiGridFocus {
    <#
    .SYNOPSIS
        Tab in a table: goes to the control after it, or before it with -Back. WPF would stop on
        every cell. Returns $false, for the usual behavior, when no cell or an edited cell has the focus.
    #>
    param([AllowNull()]$Element, [bool]$Back)
    while ($Element -is [Windows.Media.Visual] -and $Element -isnot [Windows.Controls.DataGridCell]) { $Element = [Windows.Media.VisualTreeHelper]::GetParent($Element) }
    if ($Element -isnot [Windows.Controls.DataGridCell] -or $Element.IsEditing) { return $false }
    $panel = [Windows.Media.VisualTreeHelper]::GetParent($Element)
    $edge = [Windows.Media.VisualTreeHelper]::GetChild($panel, $(if ($Back) { 0 } else { [Windows.Media.VisualTreeHelper]::GetChildrenCount($panel) - 1 }))
    $grid = $panel
    while ($grid -and $grid -isnot [Windows.Controls.DataGrid]) { $grid = [Windows.Media.VisualTreeHelper]::GetParent($grid) }
    if (-not $grid) { return $false }
    # 'Once' leaves the whole table, but WPF never enters such a table with Shift+Tab: set for this move only.
    $usual = [Windows.Input.KeyboardNavigation]::GetTabNavigation($grid)
    [Windows.Input.KeyboardNavigation]::SetTabNavigation($grid, 'Once')
    try { return $edge.MoveFocus([Windows.Input.TraversalRequest]::new($(if ($Back) { 'Previous' } else { 'Next' }))) }
    finally { [Windows.Input.KeyboardNavigation]::SetTabNavigation($grid, $usual) }
}

function Switch-IbrGuiCheckCell {
    <#
    .SYNOPSIS
        Changes the check box of a table line on the first click; WPF only selects the line on that
        click. Returns $false, for the usual behavior, on any other cell, a read-only or disabled one,
        or one being edited. The lines must come from a DataTable.
    #>
    param([Parameter(Mandatory = $true)][Windows.Controls.DataGrid]$Grid, [AllowNull()]$Element)
    while ($Element -is [Windows.Media.Visual] -and $Element -isnot [Windows.Controls.DataGridCell]) { $Element = [Windows.Media.VisualTreeHelper]::GetParent($Element) }
    if ($Element -isnot [Windows.Controls.DataGridCell] -or $Element.Column -isnot [Windows.Controls.DataGridCheckBoxColumn]) { return $false }
    if ($Element.IsReadOnly -or $Element.IsEditing -or -not $Element.IsEnabled -or $Element.DataContext -isnot [Data.DataRowView]) { return $false }
    $line = $Element.DataContext
    [void]$Element.Focus()
    $Grid.SelectedItem = $line
    $name = $Element.Column.Binding.Path.Path
    $line.Row[$name] = -not [bool]$line.Row[$name]
    return $true
}

function Initialize-IbrGuiGrid {
    <#
    .SYNOPSIS
        Table texts that do not fit end with an ellipsis and show in full in a tooltip. A column
        never gets narrower than its set width: the table scrolls instead. Tab and Shift+Tab enter and
        leave a table once; the arrow keys move inside it.
    #>
    param([Parameter(Mandatory = $true)][Windows.Controls.DataGrid]$Grid)
    [Windows.Input.KeyboardNavigation]::SetTabNavigation($Grid, 'Local')
    $Grid.Add_PreviewKeyDown({
            param($eventSource, $eventData)
            [void]$eventSource
            # Compared with the enumeration: WPF converts the text 'None' to something else.
            $modifiers = [Windows.Input.Keyboard]::Modifiers
            if ($eventData.Key -eq 'Tab' -and $modifiers -in [Windows.Input.ModifierKeys]::None, [Windows.Input.ModifierKeys]::Shift) { $eventData.Handled = Move-IbrGuiGridFocus -Element ([Windows.Input.Keyboard]::FocusedElement) -Back ($modifiers -eq [Windows.Input.ModifierKeys]::Shift) }
        })
    $Grid.Add_PreviewMouseLeftButtonDown({
            param($eventSource, $eventData)
            if ([Windows.Input.Keyboard]::Modifiers -eq [Windows.Input.ModifierKeys]::None) { $eventData.Handled = Switch-IbrGuiCheckCell -Grid $eventSource -Element $eventData.OriginalSource }
        })
    foreach ($column in $Grid.Columns) {
        if ($column -is [Windows.Controls.DataGridTextColumn]) { $column.ElementStyle = $Grid.FindResource('GridText') }
        if ($column.Width.IsAbsolute) { $column.MinWidth = $column.Width.Value }
    }
}

function Set-IbrGuiFieldError {
    <#
    .SYNOPSIS
        Shows a field in the error state with its message, or clears it when Message is empty.
    #>
    param([Parameter(Mandatory = $true)][Windows.Controls.Control]$Control, [AllowEmptyString()][string]$Message = '')
    $Control.Tag = $(if ($Message) { 'Error' } else { $null })
    $Control.ToolTip = $(if ($Message) { $Message } else { $null })
    [Windows.Automation.AutomationProperties]::SetHelpText($Control, $Message)
}

function New-IbrGuiMessageWindow {
    <#
    .SYNOPSIS
        Builds a message window without showing it. Like the Windows message box it replaces, the
        first button (OK or Yes) is the default. Escape or closing the window answers No.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Text,
        [string]$Title = '',
        [ValidateSet('Information', 'Warning', 'Error', 'Question')][string]$Icon = 'Information',
        [ValidateSet('OK', 'YesNo')][string]$Buttons = 'OK',
        [Windows.Window]$Owner
    )
    $window = New-IbrGuiThemedWindow -Xaml $script:IbrGuiMessageXaml
    $window.Title = $Title
    if ($Owner) { $window.Owner = $Owner; $window.Icon = $Owner.Icon } else { $window.WindowStartupLocation = 'CenterScreen' }
    $window.FindName('MessageText').Text = $Text
    $window.FindName('KindText').Text = $(if ($Icon -eq 'Question') { 'Confirmation' } else { $Icon })
    $pill = switch ($Icon) { 'Warning' { 'PillWarning' } 'Error' { 'PillDanger' } default { 'Pill' } }
    $window.FindName('KindPill').Style = $window.FindResource($pill)
    $accept = $window.FindName('AcceptButton')
    $decline = $window.FindName('DeclineButton')
    if ($Buttons -eq 'YesNo') { $accept.Content = '_Yes'; $decline.Content = '_No' }
    else { $accept.Content = 'OK'; $accept.IsCancel = $true; $accept.Margin = '0'; $decline.IsCancel = $false; $decline.Visibility = 'Collapsed' }
    $accept.Add_Click({ $window.DialogResult = $true }.GetNewClosure())
    $window.Add_ContentRendered({ [void]$accept.Focus() }.GetNewClosure())
    return $window
}

function Show-IbrGuiMessageWindow {
    <#
    .SYNOPSIS
        Shows a message window and returns OK, Yes or No.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Text,
        [string]$Title = '',
        [ValidateSet('Information', 'Warning', 'Error', 'Question')][string]$Icon = 'Information',
        [ValidateSet('OK', 'YesNo')][string]$Buttons = 'OK',
        [Windows.Window]$Owner
    )
    $accepted = (New-IbrGuiMessageWindow @PSBoundParameters).ShowDialog()
    if ($Buttons -eq 'OK') { return 'OK' }
    return $(if ($accepted) { 'Yes' } else { 'No' })
}

function New-IbrGuiTermsWindow {
    <#
    .SYNOPSIS
        Builds the window of the terms of use, without showing it. Enter alone does not accept; Escape
        declines. With -ReadOnly, the text is only shown again.
    #>
    param([Parameter(Mandatory = $true)][string]$Text, [switch]$ReadOnly, [Windows.Window]$Owner)
    $window = New-IbrGuiThemedWindow -Xaml $script:IbrGuiTermsXaml
    if ($Owner) { $window.Owner = $Owner; $window.Icon = $Owner.Icon } else { $window.WindowStartupLocation = 'CenterScreen' }
    $window.FindName('TermsBox').Text = $Text
    if ($ReadOnly) {
        $window.FindName('AcceptButton').Visibility = 'Collapsed'
        $window.FindName('TermsHintText').Visibility = 'Collapsed'
        $window.FindName('DeclineButton').Content = 'Close'
    }
    else { $window.FindName('AcceptButton').Add_Click({ $window.DialogResult = $true }.GetNewClosure()) }
    [void]$window.FindName('TermsBox').Focus()
    return $window
}

$script:IbrGuiUnencryptedXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Backup without encryption" Width="600" SizeToContent="Height" MaxHeight="640" ResizeMode="NoResize" ShowInTaskbar="False"
        WindowStartupLocation="CenterOwner" Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IBR-THEME-->
    </Window.Resources>
    <DockPanel Margin="16">
        <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,14,0,0">
            <Button x:Name="AcceptButton" Content="Back up without encryption" Style="{StaticResource DangerButton}" IsEnabled="False"/>
            <Button x:Name="DeclineButton" Content="Cancel" IsCancel="True" IsDefault="True" Margin="0"/>
        </StackPanel>
        <CheckBox x:Name="RiskCheck" DockPanel.Dock="Bottom" Content="I understand these risks and I accept them" Margin="0,12,0,0"/>
        <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False">
            <StackPanel>
                <Border x:Name="KindPill" Style="{StaticResource PillWarning}" HorizontalAlignment="Left" Margin="0,0,0,8"><TextBlock x:Name="KindText"/></Border>
                <TextBlock x:Name="TenantText" TextWrapping="Wrap" Margin="0,0,0,8"/>
                <TextBlock x:Name="RiskText" TextWrapping="Wrap"/>
            </StackPanel>
        </ScrollViewer>
    </DockPanel>
</Window>
'@

function New-IbrGuiUnencryptedWindow {
    <#
    .SYNOPSIS
        Builds the window that shows the risks of a backup without encryption, without showing it.
        The backup is possible only once the box is ticked; Enter and Escape cancel.
    #>
    param([Parameter(Mandatory = $true)][string]$Tenant, [string]$Environment = '', [string]$Folder = '', [Parameter(Mandatory = $true)][string[]]$Risk, [Windows.Window]$Owner)
    $window = New-IbrGuiThemedWindow -Xaml $script:IbrGuiUnencryptedXaml
    if ($Owner) { $window.Owner = $Owner; $window.Icon = $Owner.Icon } else { $window.WindowStartupLocation = 'CenterScreen' }
    $window.FindName('KindText').Text = $(if ($Environment) { '{0} tenant' -f $Environment } else { 'Warning' })
    if ($Environment -ne 'Test') { $window.FindName('KindPill').Style = $window.FindResource('PillDanger') }
    $window.FindName('TenantText').Text = "The backup of '{0}' will be readable without a password or a certificate.{1}" -f $Tenant, $(if ($Folder) { "`nFolder: $Folder" } else { '' })
    $window.FindName('RiskText').Text = '- ' + ($Risk -join "`n`n- ")
    $accept = $window.FindName('AcceptButton')
    $check = $window.FindName('RiskCheck')
    $check.Add_Click({ $accept.IsEnabled = [bool]$check.IsChecked }.GetNewClosure())
    $accept.Add_Click({ if ([bool]$check.IsChecked) { $window.DialogResult = $true } }.GetNewClosure())
    [void]$check.Focus()
    return $window
}

$script:IbrGuiProgressXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Backup in progress" Width="560" Height="470" MinWidth="420" MinHeight="340" ShowInTaskbar="False"
        WindowStartupLocation="CenterOwner" Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IBR-THEME-->
    </Window.Resources>
    <Border Style="{StaticResource Card}" Margin="12" Padding="16,14">
        <DockPanel>
            <TextBlock x:Name="StepText" DockPanel.Dock="Top" Text="Preparing the backup..." Style="{StaticResource SectionTitle}" AutomationProperties.LiveSetting="Polite"/>
            <TextBlock x:Name="CurrentText" DockPanel.Dock="Top" TextTrimming="CharacterEllipsis" Margin="0,4,0,8"/>
            <ProgressBar x:Name="StepBar" DockPanel.Dock="Top" Height="8" IsIndeterminate="True" AutomationProperties.Name="Progress of the backup"/>
            <TextBlock x:Name="CountText" DockPanel.Dock="Top" Foreground="{StaticResource Ibr.Muted}" Margin="0,8,0,10"/>
            <DockPanel DockPanel.Dock="Bottom" Margin="0,12,0,0">
                <Button x:Name="HideButton" DockPanel.Dock="Right" Content="Hide" Margin="12,0,0,0" IsCancel="True" VerticalAlignment="Center"/>
                <TextBlock Text="The backup goes on when this window is hidden." TextWrapping="Wrap" VerticalAlignment="Center" Foreground="{StaticResource Ibr.Muted}"/>
            </DockPanel>
            <DataGrid x:Name="StepsGrid" AutomationProperties.Name="Steps of the backup" AutoGenerateColumns="False" IsReadOnly="True" HeadersVisibility="Column" CanUserSortColumns="False">
                <DataGrid.Columns>
                    <DataGridTextColumn Header="#" Binding="{Binding Number}" Width="44"/>
                    <DataGridTextColumn Header="Step" Binding="{Binding Name}" Width="*">
                        <DataGridTextColumn.ElementStyle>
                            <Style TargetType="TextBlock">
                                <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
                                <Setter Property="ToolTip" Value="{Binding Name}"/>
                            </Style>
                        </DataGridTextColumn.ElementStyle>
                    </DataGridTextColumn>
                    <DataGridTextColumn Header="State" Binding="{Binding State}" Width="90"/>
                </DataGrid.Columns>
            </DataGrid>
        </DockPanel>
    </Border>
</Window>
'@

function New-IbrGuiProgressWindow {
    <#
    .SYNOPSIS
        Builds the window that follows a backup, without showing it. Closing it never stops the backup.
    #>
    param([Windows.Window]$Owner)
    $window = New-IbrGuiThemedWindow -Xaml $script:IbrGuiProgressXaml
    if ($Owner) { $window.Owner = $Owner; $window.Icon = $Owner.Icon } else { $window.WindowStartupLocation = 'CenterScreen' }
    $window.FindName('HideButton').Add_Click({ $window.Close() }.GetNewClosure())
    return $window
}

function Update-IbrGuiProgressWindow {
    <#
    .SYNOPSIS
        Shows the steps of a backup: the current one, those done and those left. Index starts at 0.
    #>
    param(
        [Parameter(Mandatory = $true)][Windows.Window]$Window, [Parameter(Mandatory = $true)][string[]]$Step, [Parameter(Mandatory = $true)][int]$Index,
        [AllowEmptyString()][string]$Detail = '', [int]$Objects = 0, [timespan]$Elapsed = [timespan]::Zero
    )
    $left = $Step.Count - $Index - 1
    $Window.FindName('StepText').Text = 'Step {0} of {1} - {2}' -f ($Index + 1), $Step.Count, $(if ($left -eq 0) { 'last step' } elseif ($left -eq 1) { '1 step left' } else { "$left steps left" })
    $Window.FindName('CurrentText').Text = $Step[$Index] + $(if ($Detail) { ' - ' + $Detail } else { '' })
    $Window.FindName('CountText').Text = '{0} object(s) saved, {1:hh\:mm\:ss} elapsed' -f $Objects, $Elapsed
    $bar = $Window.FindName('StepBar')
    $bar.IsIndeterminate = $false
    $bar.Maximum = $Step.Count
    $bar.Value = $Index
    $grid = $Window.FindName('StepsGrid')
    if ($Window.Tag -is [int] -and $Window.Tag -eq $Index -and $grid.Items.Count -eq $Step.Count) { return }
    $Window.Tag = $Index
    $number = 0
    $rows = @(foreach ($name in $Step) { [pscustomobject]@{ Number = ++$number; Name = $name; State = $(if ($number -le $Index) { 'Done' } elseif ($number -eq $Index + 1) { 'Running' } else { 'Waiting' }) } })
    $grid.ItemsSource = $rows
    $grid.SelectedIndex = $Index
    # A few of the next steps stay visible.
    $grid.ScrollIntoView($rows[[math]::Min($rows.Count - 1, $Index + 3)])
}

function New-IbrGuiPasswordWindow {
    <#
    .SYNOPSIS
        Builds the window that asks the password of an encrypted backup, without showing it. The
        caller reads PasswordInput.SecurePassword; no plain text is read or kept.
    #>
    param([Parameter(Mandatory = $true)][string]$FileName, [Windows.Window]$Owner)
    $window = New-IbrGuiThemedWindow -Xaml $script:IbrGuiPasswordXaml
    if ($Owner) { $window.Owner = $Owner; $window.Icon = $Owner.Icon } else { $window.WindowStartupLocation = 'CenterScreen' }
    $window.FindName('PromptText').Text = 'Password of {0}' -f $FileName
    $window.FindName('AcceptButton').Add_Click({ $window.DialogResult = $true }.GetNewClosure())
    [void]$window.FindName('PasswordInput').Focus()
    return $window
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCC+KYBmpBpV1dLa
# UiP6+HtkgJxa/LJ3aqk1eV6X9Om+/KCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINjHQAmwlkZL4Ht7qvC3o+OEXfNJk2w1AWldzHidY3riMA0GCSqG
# SIb3DQEBAQUABIIBgBAiY8ToownF0C2z8elcJJ+Sib++X4cbmvZxiBIN4MLkXztG
# mq/bZFiE2wk5XvGjCTscdtgPniEqlrpWvuw8VMy3a1V8901PAIBAXZ4vjuyN3puu
# HZNKR60FqXetYQXaY4+QlvgEJifXfYb2SP3+xBurT/jDU7nRj/SZvN6qR5YguCcR
# Piaoa4qMRmckrNRgIesezI/bvsVKRyvUO3Y3UrdiPAnL0jAvyng8eHxV894uKnYK
# p0DPjFx8U9ZzWm6862MyYnkXIqwncyGRkHbyGO+fMUiM9yEQQP6t9b9DHGyaEAKz
# 5C+OLCxIuGTZ2e7Ww+p9sSfAO3fPz4en/wamrZRMQfg1WWCeZGCHQWNH3nuuWVzX
# /zjPEs8Hk6CK6Eldr+BWfqAy2XTKUJ7GNt/zWKFrW7kifgkK4B7ITEp0kF1kUeiT
# yAt6RWxtizINIVcQ14utlUORRSGEgWiJsniL+Bwn8LdFuz521tQY56BGVV7OBOTY
# aDz24iVZxNYsOTry1aGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# NDJaMC8GCSqGSIb3DQEJBDEiBCC1kX/z0/WQ8UkM/VRyxo2owMF2/gyDdh432LqW
# AfV/EDANBgkqhkiG9w0BAQEFAASCAgBbcB9ooGx2gFp++82m24ymCUmzSnLHMKUj
# LqsvJPJ3vv0j8aUfG8lcjPtrpL9vU20+cT9MEVaZiRS/pvpwK9UnBDa+gS5UYrjb
# CgVYQ7WPX2QGhxrMV/fms/+wJ9ARn/dsrYkoqJG0iVude4z8F45yacCzhcIlvGBQ
# 8+2mHXRdcd0HLJeDzEZh9oT1SOR+HYfpIa8rv3ry2y0JnLqSod1okalMHDskyGWC
# ldm3z+Pz5VxKeHRBtaWqkBAufucuumG7dU50jioZ1XnOkXWH6ps9XntECx3KMpff
# e/x0NcuNs6rtb6T5mWRwl7bAjyFLwKI/12fdN7JxqnEloK1ikm3JX6+zdHi9EmGY
# gTPJD13zzM9WQTx0tb8PSAFOxCiZGvD8cbvkCPdgcg30n8GuReaQZc2RzeUgLGfV
# asXuLqik034XdFyCdoVnhKdD5tVxYc+lwPB7DwIzAVhOfsyztf2wZLYnW9nT9gK3
# 13Riqr7IGwf/8GMUo41iXZJ7UDRZFOZdaCXW2oK0KlZzVurBX8upZ5F0DAYFS6N6
# V1Fydsv8SfsaZ789d1vRaofhg66dE9TTymUkWaqAyysm4q9qJGn0zbC+jSCjn6Mt
# L42MHOzHXmByZTFhL+ppkHtwyLGduW9sgcwKn1Qh32UHQTplOFPVjdDQNMhwMI9e
# sHzLR1poEw==
# SIG # End signature block
