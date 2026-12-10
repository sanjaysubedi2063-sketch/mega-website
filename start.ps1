foreach ($port in @(8000, 3000)) {
    Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue |
        Select-Object -ExpandProperty OwningProcess -Unique |
        ForEach-Object { Stop-Process -Id $_ -Force -ErrorAction SilentlyContinue }
}
Start-Sleep -Milliseconds 400
Start-Process powershell -ArgumentList '-NoExit', '-Command', 'cd C:\Projects\Converter-File-GitHub\converter-backend; .\.venv\Scripts\python.exe -m uvicorn main:app --host 0.0.0.0 --port 8000'
cd C:\Projects\Converter-File-GitHub
npx --yes serve out -p 3000
