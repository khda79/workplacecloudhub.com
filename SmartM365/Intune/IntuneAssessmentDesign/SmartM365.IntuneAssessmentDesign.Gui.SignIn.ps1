#Requires -Version 7.5
<#
.SYNOPSIS
    Opens the Microsoft sign-in over the window of Smart Intune Assessment & Design, not behind it.

.DESCRIPTION
    The only file of the tool that calls Windows functions: owner and style of its own console.

.VERSION
    0.5.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

function Set-IadGuiSignInOwner {
    <#
    .SYNOPSIS
        Makes a window the owner of the Windows sign-in (WAM), or gives the console its first state
        back when no window is given.
    .DESCRIPTION
        Microsoft Graph PowerShell opens the sign-in over the root owner of the console. That console
        is hidden, so the sign-in opened behind this window. A console that the user sees is left as
        it is. The state must be given back before the window closes: Windows closes what it owns.
    #>
    param([Windows.Window]$Window)
    if (-not ('SmartIad.SignInOwner' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
namespace SmartIad {
    public static class SignInOwner {
        [DllImport("kernel32.dll")] static extern IntPtr GetConsoleWindow();
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassNameW(IntPtr window, StringBuilder name, int size);
        [DllImport("user32.dll", EntryPoint = "GetWindowLongPtrW")] static extern IntPtr GetValue(IntPtr window, int index);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtrW")] static extern IntPtr SetValue(IntPtr window, int index, IntPtr value);
        const int Style = -16, Owner = -8;
        static IntPtr console = IntPtr.Zero, firstStyle, firstOwner;
        public static bool Attach(IntPtr window) {
            Detach();
            IntPtr found = GetConsoleWindow();
            if (found == IntPtr.Zero || window == IntPtr.Zero) { return false; }
            StringBuilder name = new StringBuilder(64);
            GetClassNameW(found, name, name.Capacity);
            if (name.ToString() != "PseudoConsoleWindow" && IsWindowVisible(found)) { return false; }
            firstStyle = GetValue(found, Style); firstOwner = GetValue(found, Owner); console = found;
            SetValue(found, Style, new IntPtr(firstStyle.ToInt64() | 0x80000000L));
            SetValue(found, Owner, window);
            return true;
        }
        public static void Detach() {
            if (console == IntPtr.Zero) { return; }
            SetValue(console, Owner, firstOwner); SetValue(console, Style, firstStyle);
            console = IntPtr.Zero;
        }
    }
}
'@
    }
    if ($Window) { return [SmartIad.SignInOwner]::Attach([Windows.Interop.WindowInteropHelper]::new($Window).Handle) }
    [SmartIad.SignInOwner]::Detach()
}
