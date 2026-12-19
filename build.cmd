@echo off
rem Build DoujinViewer.exe with the C# compiler bundled in Windows
setlocal
set F=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319
set W=%WINDIR%\System32\WinMetadata
set WPF=%F%\WPF
cd /d "%~dp0"
"%F%\csc.exe" -nologo -target:winexe -optimize+ -out:DoujinViewer.exe -win32manifest:src\app.manifest -win32icon:src\app.ico ^
 -r:"%F%\System.Runtime.dll" -r:"%F%\System.Runtime.WindowsRuntime.dll" -r:"%F%\System.Threading.Tasks.dll" ^
 -r:"%F%\System.Xaml.dll" -r:"%F%\System.IO.Compression.dll" ^
 -r:"%WPF%\PresentationCore.dll" -r:"%WPF%\PresentationFramework.dll" -r:"%WPF%\WindowsBase.dll" ^
 -r:"%W%\Windows.Data.winmd" -r:"%W%\Windows.Foundation.winmd" -r:"%W%\Windows.Storage.winmd" ^
 src\DoujinViewer.cs
