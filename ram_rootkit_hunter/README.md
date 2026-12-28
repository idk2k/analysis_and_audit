
# RAM Analyzer for rootkits or something

Step-by-step analysis:
1. go-winpmem_amd64_1.0-rc2_signed.exe (https://github.com/Velocidex/WinPmem/releases)
2. Volatility 3
3. KVRT

For ram analysis run:
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\dump_and_analyze.ps1

#


Check for passwords:

@'
rule password_leak_check {
    strings:
        $p1 = "мой_секретный_пароль" wide ascii
        $p2 = "password=" nocase wide ascii
        $p3 = "Authorization: Bearer " ascii
    condition:
        any of them
}
'@ | Out-File -Encoding ascii pass_check.yar


docker run --rm -v ${PWD}:/data vol3 -s /data/cache -q -f /data/physmem.raw windows.vadyarascan.VadYaraScan --yara-file /data/pass_check.yar > pass_leaks.txt
