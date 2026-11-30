@echo off
for /f "tokens=*" %%i in ('git describe --tags') do set VERSION=%%i
echo "building WerkplekGebondenPrinter-%VERSION%.zip"
msbuild WerkplekGebondenPrinter.csproj /t:build /p:Version=%VERSION:~1% /p:Configuration=Release /p:DebugSymbols=false /p:DebugType=None /p:OutputPath=build\WerkplekGebondenPrinter-%VERSION%
signtool.exe sign /fd SHA256 /td SHA256 build\WerkplekGebondenPrinter-%VERSION%\WerkplekGebondenPrinter-%VERSION:~1%.exe
powershell -Command "Compress-Archive -Path build\WerkplekGebondenPrinter-%VERSION%\* -DestinationPath build\WerkplekGebondenPrinter-%VERSION%.zip"