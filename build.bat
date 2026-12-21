@echo off
for /f "tokens=*" %%i in ('git describe --tags') do set VERSION=%%i
echo "building WerkplekGebondenPrinter-%VERSION%.zip"

msbuild WerkplekGebondenPrinter.csproj /restore /t:build /p:Version=%VERSION:~1% /p:Configuration=Release /p:DebugSymbols=false /p:DebugType=None /p:OutputPath=build\WerkplekGebondenPrinter-%VERSION%
powershell -Command "Compress-Archive -Force -Path build\WerkplekGebondenPrinter-%VERSION%\* -DestinationPath build\WerkplekGebondenPrinter-%VERSION%.zip"
