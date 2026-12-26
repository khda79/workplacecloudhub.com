#Requires -Version 7.5
<#
.SYNOPSIS
    Shared look of the Smart Intune Assessment & Design windows.

.DESCRIPTION
    Dot-sourced by each window script. Contains the WPF styles (colors, buttons, fields, lists,
    tabs, tables, scroll bars, cards) and a few display functions. It connects to nothing and writes no file.

    A window declares the marker <!--IAD-THEME--> once inside <Window.Resources> and is loaded with
    New-IadGuiThemedWindow: the styles replace the marker before the XAML is read, so the window can
    use {StaticResource ...} for the named styles.

.VERSION
    0.5.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

# Loaded here: the functions below name WPF types in their parameters.
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

$script:IadGuiThemeMarker = '<!--IAD-THEME-->'

$script:IadGuiThemeXaml = @'
        <SolidColorBrush x:Key="Iad.Page" Color="#F5F8FB"/>
        <SolidColorBrush x:Key="Iad.Surface" Color="#FFFFFF"/>
        <SolidColorBrush x:Key="Iad.SurfaceAlt" Color="#F6FAFD"/>
        <SolidColorBrush x:Key="Iad.Border" Color="#DDE7F0"/>
        <SolidColorBrush x:Key="Iad.ButtonBorder" Color="#B9C8D7"/>
        <SolidColorBrush x:Key="Iad.FieldBorder" Color="#8090A2"/>
        <SolidColorBrush x:Key="Iad.Ink" Color="#1F2937"/>
        <SolidColorBrush x:Key="Iad.Muted" Color="#5F6B7A"/>
        <SolidColorBrush x:Key="Iad.Accent" Color="#0078D4"/>
        <SolidColorBrush x:Key="Iad.AccentHover" Color="#106EBE"/>
        <SolidColorBrush x:Key="Iad.AccentPressed" Color="#005A9E"/>
        <SolidColorBrush x:Key="Iad.AccentSoft" Color="#E6F4FF"/>
        <SolidColorBrush x:Key="Iad.AccentSoftBorder" Color="#B9DDF7"/>
        <SolidColorBrush x:Key="Iad.AccentText" Color="#005A9E"/>
        <SolidColorBrush x:Key="Iad.Hover" Color="#F1F8FE"/>
        <SolidColorBrush x:Key="Iad.Disabled" Color="#EEF2F6"/>
        <SolidColorBrush x:Key="Iad.DisabledText" Color="#66727F"/>
        <SolidColorBrush x:Key="Iad.DisabledBorder" Color="#D3DCE5"/>
        <SolidColorBrush x:Key="Iad.Danger" Color="#B42318"/>
        <SolidColorBrush x:Key="Iad.DangerHover" Color="#9B1C12"/>
        <SolidColorBrush x:Key="Iad.DangerPressed" Color="#7A160E"/>
        <SolidColorBrush x:Key="Iad.DangerSoft" Color="#FEF0EE"/>
        <SolidColorBrush x:Key="Iad.SuccessSoft" Color="#E7F6EC"/>
        <SolidColorBrush x:Key="Iad.SuccessText" Color="#025C37"/>
        <SolidColorBrush x:Key="Iad.WarningSoft" Color="#FFF4E5"/>
        <SolidColorBrush x:Key="Iad.WarningText" Color="#8A3B00"/>
        <SolidColorBrush x:Key="Iad.Thumb" Color="#9AA8B7"/>
        <SolidColorBrush x:Key="Iad.ThumbHover" Color="#6F7F90"/>
        <SolidColorBrush x:Key="Iad.OnAccent" Color="#FFFFFF"/>

        <Style x:Key="Iad.FocusRing">
            <Setter Property="Control.Template">
                <Setter.Value>
                    <ControlTemplate>
                        <Rectangle Margin="-3" RadiusX="9" RadiusY="9" Stroke="#0078D4" StrokeThickness="2" SnapsToDevicePixels="True"/>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="Iad.FocusRingTight">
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
            <Setter Property="Background" Value="{StaticResource Iad.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Iad.ButtonBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="HorizontalContentAlignment" Value="Center"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource Iad.FocusRing}"/>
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
                    <Setter Property="Background" Value="{StaticResource Iad.Hover}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
                </Trigger>
                <Trigger Property="IsPressed" Value="True">
                    <Setter Property="Background" Value="{StaticResource Iad.AccentSoft}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.AccentPressed}"/>
                </Trigger>
                <Trigger Property="IsEnabled" Value="False">
                    <Setter Property="Background" Value="{StaticResource Iad.Disabled}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.DisabledBorder}"/>
                    <Setter Property="Foreground" Value="{StaticResource Iad.DisabledText}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style x:Key="PrimaryButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
            <Setter Property="Background" Value="{StaticResource Iad.Accent}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.OnAccent}"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="{StaticResource Iad.AccentHover}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.AccentHover}"/>
                </Trigger>
                <Trigger Property="IsPressed" Value="True">
                    <Setter Property="Background" Value="{StaticResource Iad.AccentPressed}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.AccentPressed}"/>
                </Trigger>
                <Trigger Property="IsEnabled" Value="False">
                    <Setter Property="Background" Value="{StaticResource Iad.Disabled}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.DisabledBorder}"/>
                    <Setter Property="Foreground" Value="{StaticResource Iad.DisabledText}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style x:Key="DangerButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
            <Setter Property="Background" Value="{StaticResource Iad.Danger}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Iad.Danger}"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.OnAccent}"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="{StaticResource Iad.DangerHover}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.DangerHover}"/>
                </Trigger>
                <Trigger Property="IsPressed" Value="True">
                    <Setter Property="Background" Value="{StaticResource Iad.DangerPressed}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.DangerPressed}"/>
                </Trigger>
                <Trigger Property="IsEnabled" Value="False">
                    <Setter Property="Background" Value="{StaticResource Iad.Disabled}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.DisabledBorder}"/>
                    <Setter Property="Foreground" Value="{StaticResource Iad.DisabledText}"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style TargetType="TextBox">
            <Setter Property="MinHeight" Value="34"/>
            <Setter Property="Padding" Value="8,4"/>
            <Setter Property="Background" Value="{StaticResource Iad.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Iad.FieldBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="CaretBrush" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="SelectionBrush" Value="{StaticResource Iad.Accent}"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Grid SnapsToDevicePixels="True">
                            <Border x:Name="Root" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6"/>
                            <Border x:Name="Focus" BorderBrush="{StaticResource Iad.Accent}" BorderThickness="2" CornerRadius="6" Visibility="Collapsed"/>
                            <ScrollViewer x:Name="PART_ContentHost" Margin="1" Padding="{TemplateBinding Padding}" Focusable="False" VerticalContentAlignment="{TemplateBinding VerticalContentAlignment}"/>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsReadOnly" Value="True">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.SurfaceAlt}"/>
                            </Trigger>
                            <Trigger Property="Tag" Value="Error">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.Danger}"/>
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.DangerSoft}"/>
                                <Setter TargetName="Focus" Property="BorderBrush" Value="{StaticResource Iad.Danger}"/>
                            </Trigger>
                            <Trigger Property="IsKeyboardFocused" Value="True">
                                <Setter TargetName="Focus" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.Disabled}"/>
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.DisabledBorder}"/>
                                <Setter Property="Foreground" Value="{StaticResource Iad.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="PasswordBox">
            <Setter Property="MinHeight" Value="34"/>
            <Setter Property="Padding" Value="8,4"/>
            <Setter Property="Background" Value="{StaticResource Iad.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Iad.FieldBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="CaretBrush" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="SelectionBrush" Value="{StaticResource Iad.Accent}"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="PasswordBox">
                        <Grid SnapsToDevicePixels="True">
                            <Border x:Name="Root" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6"/>
                            <Border x:Name="Focus" BorderBrush="{StaticResource Iad.Accent}" BorderThickness="2" CornerRadius="6" Visibility="Collapsed"/>
                            <ScrollViewer x:Name="PART_ContentHost" Margin="1" Padding="{TemplateBinding Padding}" Focusable="False" VerticalContentAlignment="{TemplateBinding VerticalContentAlignment}"/>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
                            </Trigger>
                            <Trigger Property="Tag" Value="Error">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.Danger}"/>
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.DangerSoft}"/>
                                <Setter TargetName="Focus" Property="BorderBrush" Value="{StaticResource Iad.Danger}"/>
                            </Trigger>
                            <Trigger Property="IsKeyboardFocused" Value="True">
                                <Setter TargetName="Focus" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.Disabled}"/>
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.DisabledBorder}"/>
                                <Setter Property="Foreground" Value="{StaticResource Iad.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="ComboBoxItem">
            <Setter Property="Padding" Value="8,6"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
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
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.AccentSoft}"/>
                                <Setter Property="Foreground" Value="{StaticResource Iad.AccentText}"/>
                            </Trigger>
                            <Trigger Property="IsHighlighted" Value="True">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.AccentSoft}"/>
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter Property="Foreground" Value="{StaticResource Iad.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="ComboBox">
            <Setter Property="MinHeight" Value="34"/>
            <Setter Property="Padding" Value="8,4"/>
            <Setter Property="Background" Value="{StaticResource Iad.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Iad.FieldBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="MaxDropDownHeight" Value="320"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ComboBox">
                        <Grid SnapsToDevicePixels="True">
                            <Border x:Name="Root" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6"/>
                            <Border x:Name="Focus" BorderBrush="{StaticResource Iad.Accent}" BorderThickness="2" CornerRadius="6" Visibility="Collapsed"/>
                            <ToggleButton Focusable="False" ClickMode="Press" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
                                <ToggleButton.Template>
                                    <ControlTemplate TargetType="ToggleButton">
                                        <Border Background="Transparent"/>
                                    </ControlTemplate>
                                </ToggleButton.Template>
                            </ToggleButton>
                            <DockPanel IsHitTestVisible="False">
                                <Path x:Name="Arrow" DockPanel.Dock="Right" Margin="4,0,12,0" VerticalAlignment="Center" Data="M0,0 L4,4 L8,0" Stroke="{StaticResource Iad.Muted}" StrokeThickness="1.5"/>
                                <ContentPresenter Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}" Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}" ContentStringFormat="{TemplateBinding SelectionBoxItemStringFormat}"/>
                            </DockPanel>
                            <Popup x:Name="PART_Popup" Placement="Bottom" AllowsTransparency="True" Focusable="False" IsOpen="{TemplateBinding IsDropDownOpen}">
                                <Border Margin="0,2,0,6" Background="{StaticResource Iad.Surface}" BorderBrush="{StaticResource Iad.ButtonBorder}" BorderThickness="1" CornerRadius="6" Padding="3" MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}" MaxHeight="{TemplateBinding MaxDropDownHeight}">
                                    <ScrollViewer>
                                        <ItemsPresenter KeyboardNavigation.DirectionalNavigation="Contained"/>
                                    </ScrollViewer>
                                </Border>
                            </Popup>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
                            </Trigger>
                            <Trigger Property="Tag" Value="Error">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.Danger}"/>
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.DangerSoft}"/>
                                <Setter TargetName="Focus" Property="BorderBrush" Value="{StaticResource Iad.Danger}"/>
                            </Trigger>
                            <Trigger Property="IsKeyboardFocusWithin" Value="True">
                                <Setter TargetName="Focus" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.Disabled}"/>
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.DisabledBorder}"/>
                                <Setter TargetName="Arrow" Property="Stroke" Value="{StaticResource Iad.Thumb}"/>
                                <Setter Property="Foreground" Value="{StaticResource Iad.DisabledText}"/>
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
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="Background" Value="{StaticResource Iad.Surface}"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource Iad.FocusRingTight}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="CheckBox">
                        <Grid Background="Transparent">
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="Auto"/>
                                <ColumnDefinition Width="*"/>
                            </Grid.ColumnDefinitions>
                            <Border x:Name="Box" Width="18" Height="18" CornerRadius="4" VerticalAlignment="Center" Background="{TemplateBinding Background}" BorderBrush="{StaticResource Iad.FieldBorder}" BorderThickness="1.5">
                                <Grid>
                                    <Path x:Name="Tick" Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center" Data="M0,4 L3.5,7.5 L10,0.5" Stroke="{StaticResource Iad.OnAccent}" StrokeThickness="2"/>
                                    <Rectangle x:Name="Mixed" Visibility="Collapsed" Width="9" Height="2" Fill="{StaticResource Iad.OnAccent}"/>
                                </Grid>
                            </Border>
                            <ContentPresenter x:Name="Label" Grid.Column="1" Margin="8,0,0,0" VerticalAlignment="{TemplateBinding VerticalContentAlignment}" RecognizesAccessKey="True"/>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="HasContent" Value="False">
                                <Setter TargetName="Label" Property="Visibility" Value="Collapsed"/>
                            </Trigger>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Box" Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="Tick" Property="Visibility" Value="Visible"/>
                                <Setter TargetName="Box" Property="Background" Value="{StaticResource Iad.Accent}"/>
                                <Setter TargetName="Box" Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsChecked" Value="{x:Null}">
                                <Setter TargetName="Mixed" Property="Visibility" Value="Visible"/>
                                <Setter TargetName="Box" Property="Background" Value="{StaticResource Iad.Accent}"/>
                                <Setter TargetName="Box" Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
                            </Trigger>
                            <Trigger Property="Tag" Value="Error">
                                <Setter TargetName="Box" Property="BorderBrush" Value="{StaticResource Iad.Danger}"/>
                                <Setter TargetName="Box" Property="Background" Value="{StaticResource Iad.DangerSoft}"/>
                            </Trigger>
                            <MultiTrigger>
                                <MultiTrigger.Conditions>
                                    <Condition Property="Tag" Value="Error"/>
                                    <Condition Property="IsChecked" Value="True"/>
                                </MultiTrigger.Conditions>
                                <Setter TargetName="Tick" Property="Stroke" Value="{StaticResource Iad.Danger}"/>
                            </MultiTrigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Box" Property="Background" Value="{StaticResource Iad.Disabled}"/>
                                <Setter TargetName="Box" Property="BorderBrush" Value="{StaticResource Iad.ButtonBorder}"/>
                                <Setter TargetName="Tick" Property="Stroke" Value="{StaticResource Iad.DisabledText}"/>
                                <Setter TargetName="Mixed" Property="Fill" Value="{StaticResource Iad.DisabledText}"/>
                                <Setter Property="Foreground" Value="{StaticResource Iad.DisabledText}"/>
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
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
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
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="Background" Value="{StaticResource Iad.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Iad.Border}"/>
            <Setter Property="Padding" Value="16,0"/>
            <Setter Property="Height" Value="32"/>
            <Setter Property="Margin" Value="0,0,8,5"/>
            <Setter Property="FocusVisualStyle" Value="{StaticResource Iad.FocusRing}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabItem">
                        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="8" SnapsToDevicePixels="True">
                            <ContentPresenter x:Name="Title" ContentSource="Header" Margin="{TemplateBinding Padding}" HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="True" TextElement.FontWeight="SemiBold" TextElement.Foreground="{StaticResource Iad.Muted}"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="Title" Property="TextElement.Foreground" Value="{StaticResource Iad.AccentText}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Title" Property="TextElement.Foreground" Value="{StaticResource Iad.DisabledText}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="{StaticResource Iad.Hover}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.AccentSoftBorder}"/>
                </Trigger>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="{StaticResource Iad.AccentSoft}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
                </Trigger>
                <Trigger Property="IsEnabled" Value="False">
                    <Setter Property="Background" Value="{StaticResource Iad.Disabled}"/>
                    <Setter Property="BorderBrush" Value="{StaticResource Iad.DisabledBorder}"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style x:Key="Iad.ScrollPage" TargetType="RepeatButton">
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
        <Style x:Key="Iad.ScrollThumb" TargetType="Thumb">
            <Setter Property="IsTabStop" Value="False"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Thumb">
                        <Border Background="Transparent">
                            <Border x:Name="Bar" Margin="3" CornerRadius="3" Background="{StaticResource Iad.Thumb}"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Bar" Property="Background" Value="{StaticResource Iad.ThumbHover}"/>
                            </Trigger>
                            <Trigger Property="IsDragging" Value="True">
                                <Setter TargetName="Bar" Property="Background" Value="{StaticResource Iad.Accent}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <ControlTemplate x:Key="Iad.ScrollBarVertical" TargetType="ScrollBar">
            <Border Background="{TemplateBinding Background}">
                <Track x:Name="PART_Track" IsDirectionReversed="True">
                    <Track.Resources>
                        <sys:Double xmlns:sys="clr-namespace:System;assembly=mscorlib" x:Key="{x:Static SystemParameters.VerticalScrollBarButtonHeightKey}">56</sys:Double>
                    </Track.Resources>
                    <Track.DecreaseRepeatButton>
                        <RepeatButton Command="ScrollBar.PageUpCommand" Style="{StaticResource Iad.ScrollPage}"/>
                    </Track.DecreaseRepeatButton>
                    <Track.IncreaseRepeatButton>
                        <RepeatButton Command="ScrollBar.PageDownCommand" Style="{StaticResource Iad.ScrollPage}"/>
                    </Track.IncreaseRepeatButton>
                    <Track.Thumb>
                        <Thumb Style="{StaticResource Iad.ScrollThumb}"/>
                    </Track.Thumb>
                </Track>
            </Border>
        </ControlTemplate>
        <ControlTemplate x:Key="Iad.ScrollBarHorizontal" TargetType="ScrollBar">
            <Border Background="{TemplateBinding Background}">
                <Track x:Name="PART_Track">
                    <Track.Resources>
                        <sys:Double xmlns:sys="clr-namespace:System;assembly=mscorlib" x:Key="{x:Static SystemParameters.HorizontalScrollBarButtonWidthKey}">56</sys:Double>
                    </Track.Resources>
                    <Track.DecreaseRepeatButton>
                        <RepeatButton Command="ScrollBar.PageLeftCommand" Style="{StaticResource Iad.ScrollPage}"/>
                    </Track.DecreaseRepeatButton>
                    <Track.IncreaseRepeatButton>
                        <RepeatButton Command="ScrollBar.PageRightCommand" Style="{StaticResource Iad.ScrollPage}"/>
                    </Track.IncreaseRepeatButton>
                    <Track.Thumb>
                        <Thumb Style="{StaticResource Iad.ScrollThumb}"/>
                    </Track.Thumb>
                </Track>
            </Border>
        </ControlTemplate>
        <Style TargetType="ScrollBar">
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="Width" Value="14"/>
            <Setter Property="MinWidth" Value="14"/>
            <Setter Property="Template" Value="{StaticResource Iad.ScrollBarVertical}"/>
            <Style.Triggers>
                <Trigger Property="Orientation" Value="Horizontal">
                    <Setter Property="Width" Value="Auto"/>
                    <Setter Property="MinWidth" Value="0"/>
                    <Setter Property="Height" Value="14"/>
                    <Setter Property="MinHeight" Value="14"/>
                    <Setter Property="Template" Value="{StaticResource Iad.ScrollBarHorizontal}"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style x:Key="Iad.HeaderGripper" TargetType="Thumb">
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
            <Setter Property="Background" Value="{StaticResource Iad.SurfaceAlt}"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Muted}"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="DataGridColumnHeader">
                        <Grid>
                            <Border x:Name="Root" Background="{TemplateBinding Background}" BorderBrush="{StaticResource Iad.Border}" BorderThickness="0,0,1,1">
                                <DockPanel Margin="{TemplateBinding Padding}">
                                    <Path x:Name="Sort" DockPanel.Dock="Right" Visibility="Collapsed" Margin="6,0,0,0" VerticalAlignment="Center" Fill="{StaticResource Iad.AccentText}" Data="M0,5 L4,0 L8,5 Z"/>
                                    <ContentPresenter VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/>
                                </DockPanel>
                            </Border>
                            <Thumb x:Name="PART_LeftHeaderGripper" HorizontalAlignment="Left" Style="{StaticResource Iad.HeaderGripper}"/>
                            <Thumb x:Name="PART_RightHeaderGripper" HorizontalAlignment="Right" Style="{StaticResource Iad.HeaderGripper}"/>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.AccentSoft}"/>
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
            <Setter Property="Background" Value="{StaticResource Iad.Surface}"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="{StaticResource Iad.Hover}"/>
                </Trigger>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="{StaticResource Iad.AccentSoft}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <!-- Without its own color, WPF writes a selected line in white once the table has the focus. -->
        <Style TargetType="DataGridCell">
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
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
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter Property="Foreground" Value="{StaticResource Iad.DisabledText}"/>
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
            <Setter Property="HorizontalGridLinesBrush" Value="{StaticResource Iad.Border}"/>
            <Setter Property="Background" Value="{StaticResource Iad.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Iad.Border}"/>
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
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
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
                                                    <Path x:Name="Chevron" HorizontalAlignment="Center" VerticalAlignment="Center" Data="M0,0 L4,4 L0,8" Stroke="{StaticResource Iad.Muted}" StrokeThickness="1.5"/>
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
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.Hover}"/>
                            </Trigger>
                            <Trigger Property="HasItems" Value="False">
                                <Setter TargetName="Expander" Property="Visibility" Value="Hidden"/>
                            </Trigger>
                            <Trigger Property="IsExpanded" Value="False">
                                <Setter TargetName="Children" Property="Visibility" Value="Collapsed"/>
                            </Trigger>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="Root" Property="Background" Value="{StaticResource Iad.AccentSoft}"/>
                                <Setter TargetName="PART_Header" Property="TextElement.Foreground" Value="{StaticResource Iad.AccentText}"/>
                            </Trigger>
                            <Trigger Property="IsKeyboardFocused" Value="True">
                                <Setter TargetName="Root" Property="BorderBrush" Value="{StaticResource Iad.Accent}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter Property="Foreground" Value="{StaticResource Iad.DisabledText}"/>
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
            <Setter Property="Background" Value="{StaticResource Iad.Border}"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Accent}"/>
            <Setter Property="BorderThickness" Value="0"/>
        </Style>
        <Style TargetType="ToolTip">
            <Setter Property="Background" Value="{StaticResource Iad.Surface}"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Iad.ButtonBorder}"/>
            <Setter Property="Padding" Value="8,5"/>
            <Setter Property="MaxWidth" Value="420"/>
        </Style>

        <Style x:Key="FieldLabel" TargetType="TextBlock">
            <Setter Property="Margin" Value="0,0,0,4"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Muted}"/>
            <Setter Property="VerticalAlignment" Value="Center"/>
        </Style>
        <Style x:Key="AppTitle" TargetType="TextBlock">
            <Setter Property="FontSize" Value="22"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
        </Style>
        <Style x:Key="SectionTitle" TargetType="TextBlock">
            <Setter Property="FontSize" Value="15"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Foreground" Value="{StaticResource Iad.Ink}"/>
            <Setter Property="Margin" Value="0,0,0,8"/>
        </Style>
        <Style x:Key="Hint" TargetType="TextBlock">
            <Setter Property="Foreground" Value="{StaticResource Iad.Muted}"/>
            <Setter Property="TextWrapping" Value="Wrap"/>
            <Setter Property="Margin" Value="0,0,0,8"/>
        </Style>
        <Style x:Key="ErrorText" TargetType="TextBlock">
            <Setter Property="Foreground" Value="{StaticResource Iad.Danger}"/>
            <Setter Property="TextWrapping" Value="Wrap"/>
            <Setter Property="Margin" Value="0,4,0,0"/>
        </Style>
        <Style x:Key="Card" TargetType="Border">
            <Setter Property="Background" Value="{StaticResource Iad.Surface}"/>
            <Setter Property="BorderBrush" Value="{StaticResource Iad.Border}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="CornerRadius" Value="8"/>
            <Setter Property="Padding" Value="14"/>
            <Setter Property="Margin" Value="0,0,0,10"/>
        </Style>
        <Style x:Key="Pill" TargetType="Border">
            <Setter Property="Background" Value="{StaticResource Iad.AccentSoft}"/>
            <Setter Property="TextElement.Foreground" Value="{StaticResource Iad.AccentText}"/>
            <Setter Property="TextElement.FontWeight" Value="SemiBold"/>
            <Setter Property="TextElement.FontSize" Value="12"/>
            <Setter Property="CornerRadius" Value="11"/>
            <Setter Property="Padding" Value="10,3"/>
            <Setter Property="Margin" Value="0,0,6,0"/>
            <Setter Property="HorizontalAlignment" Value="Left"/>
            <Setter Property="VerticalAlignment" Value="Center"/>
        </Style>
        <Style x:Key="PillSuccess" TargetType="Border" BasedOn="{StaticResource Pill}">
            <Setter Property="Background" Value="{StaticResource Iad.SuccessSoft}"/>
            <Setter Property="TextElement.Foreground" Value="{StaticResource Iad.SuccessText}"/>
        </Style>
        <Style x:Key="PillWarning" TargetType="Border" BasedOn="{StaticResource Pill}">
            <Setter Property="Background" Value="{StaticResource Iad.WarningSoft}"/>
            <Setter Property="TextElement.Foreground" Value="{StaticResource Iad.WarningText}"/>
        </Style>
        <Style x:Key="PillDanger" TargetType="Border" BasedOn="{StaticResource Pill}">
            <Setter Property="Background" Value="{StaticResource Iad.DangerSoft}"/>
            <Setter Property="TextElement.Foreground" Value="{StaticResource Iad.Danger}"/>
        </Style>
'@

$script:IadGuiMessageXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="WidthAndHeight" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        Background="#F5F8FB" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IAD-THEME-->
    </Window.Resources>
    <DockPanel MinWidth="380" MaxWidth="640">
        <Border DockPanel.Dock="Bottom" Padding="16,12">
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button x:Name="AcceptButton" IsDefault="True" Style="{StaticResource PrimaryButton}"/>
                <Button x:Name="DeclineButton" IsCancel="True" Margin="0"/>
            </StackPanel>
        </Border>
        <Border Background="{StaticResource Iad.Surface}" BorderBrush="{StaticResource Iad.Border}" BorderThickness="0,0,0,1" Padding="16">
            <StackPanel>
                <Border x:Name="KindPill" Margin="0,0,0,10">
                    <TextBlock x:Name="KindText"/>
                </Border>
                <ScrollViewer MaxHeight="420" VerticalScrollBarVisibility="Auto">
                    <TextBlock x:Name="MessageText" TextWrapping="Wrap" Foreground="{StaticResource Iad.Ink}"/>
                </ScrollViewer>
            </StackPanel>
        </Border>
    </DockPanel>
</Window>
'@

$script:IadGuiPasswordXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Encrypted file" SizeToContent="WidthAndHeight" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IAD-THEME-->
    </Window.Resources>
    <StackPanel Margin="16" Width="400">
        <Border Style="{StaticResource Card}">
            <StackPanel>
                <TextBlock x:Name="PromptText" TextWrapping="Wrap" Margin="0,0,0,8"/>
                <PasswordBox x:Name="PasswordInput" AutomationProperties.Name="Password of the file"/>
            </StackPanel>
        </Border>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="AcceptButton" Content="Open" IsDefault="True" Style="{StaticResource PrimaryButton}"/>
            <Button x:Name="CancelButton" Content="Cancel" IsCancel="True" Margin="0"/>
        </StackPanel>
    </StackPanel>
</Window>
'@

function New-IadGuiThemedWindow {
    <#
    .SYNOPSIS
        Loads a window from XAML after replacing the theme marker with the shared styles.
    #>
    param([Parameter(Mandatory = $true)][string]$Xaml)
    $count = [regex]::Matches($Xaml, [regex]::Escape($script:IadGuiThemeMarker)).Count
    if ($count -ne 1) { throw "The window must contain the theme marker once; found $count." }
    return [Windows.Markup.XamlReader]::Parse($Xaml.Replace($script:IadGuiThemeMarker, $script:IadGuiThemeXaml))
}

function Move-IadGuiGridFocus {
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

function Switch-IadGuiCheckCell {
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

function Initialize-IadGuiGrid {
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
            if ($eventData.Key -eq 'Tab' -and $modifiers -in [Windows.Input.ModifierKeys]::None, [Windows.Input.ModifierKeys]::Shift) { $eventData.Handled = Move-IadGuiGridFocus -Element ([Windows.Input.Keyboard]::FocusedElement) -Back ($modifiers -eq [Windows.Input.ModifierKeys]::Shift) }
        })
    $Grid.Add_PreviewMouseLeftButtonDown({
            param($eventSource, $eventData)
            if ([Windows.Input.Keyboard]::Modifiers -eq [Windows.Input.ModifierKeys]::None) { $eventData.Handled = Switch-IadGuiCheckCell -Grid $eventSource -Element $eventData.OriginalSource }
        })
    foreach ($column in $Grid.Columns) {
        if ($column -is [Windows.Controls.DataGridTextColumn]) { $column.ElementStyle = $Grid.FindResource('GridText') }
        if ($column.Width.IsAbsolute) { $column.MinWidth = $column.Width.Value }
    }
}

function Set-IadGuiFieldError {
    <#
    .SYNOPSIS
        Shows a field in the error state with its message, or clears it when Message is empty.
    #>
    param([Parameter(Mandatory = $true)][Windows.Controls.Control]$Control, [AllowEmptyString()][string]$Message = '')
    $Control.Tag = $(if ($Message) { 'Error' } else { $null })
    $Control.ToolTip = $(if ($Message) { $Message } else { $null })
    [Windows.Automation.AutomationProperties]::SetHelpText($Control, $Message)
}

function New-IadGuiMessageWindow {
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
    $window = New-IadGuiThemedWindow -Xaml $script:IadGuiMessageXaml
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

function Show-IadGuiMessageWindow {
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
    $accepted = (New-IadGuiMessageWindow @PSBoundParameters).ShowDialog()
    if ($Buttons -eq 'OK') { return 'OK' }
    return $(if ($accepted) { 'Yes' } else { 'No' })
}

function New-IadGuiPasswordWindow {
    <#
    .SYNOPSIS
        Builds the window that asks the password of an encrypted file, without showing it. The
        caller reads PasswordInput.SecurePassword; no plain text is read or kept.
    #>
    param([Parameter(Mandatory = $true)][string]$FileName, [Windows.Window]$Owner)
    $window = New-IadGuiThemedWindow -Xaml $script:IadGuiPasswordXaml
    if ($Owner) { $window.Owner = $Owner; $window.Icon = $Owner.Icon } else { $window.WindowStartupLocation = 'CenterScreen' }
    $window.FindName('PromptText').Text = 'Password of {0}' -f $FileName
    $window.FindName('AcceptButton').Add_Click({ $window.DialogResult = $true }.GetNewClosure())
    [void]$window.FindName('PasswordInput').Focus()
    return $window
}
