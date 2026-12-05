# -*- coding: utf-8 -*-
"""win-legacy-scan 单元测试：python -m unittest -v test_win_legacy_scan

在 Windows 上会多跑几项：把生成的 bat 写法真的丢给 cmd + PowerShell 执行。
设环境变量 WLS_REAL_VBA=某个真实 Excel 生成的 vbaProject.bin 或 .xlsm 路径，会多测一项真实文件解析。
"""
import csv
import hashlib
import io
import json
import os
import shutil
import struct
import subprocess
import sys
import tempfile
import unittest
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import win_legacy_scan as W  # noqa: E402

IS_WIN = os.name == "nt"


# ---------------------------------------------------------------------------
# 造测试用的 OLE 复合文档 + VBA 工程
# ---------------------------------------------------------------------------

def _bits(n):
    import math
    bc = max(math.ceil(math.log2(n)) if n > 1 else 0, 4)
    return bc, 0xFFFF >> bc


def ovba_compress(data: bytes) -> bytes:
    """MS-OVBA 压缩（贪心），只给测试造样本用。"""
    out = bytearray(b"\x01")
    for cs in range(0, len(data), 4096):
        chunk = data[cs:cs + 4096]
        body, i, heads = bytearray(), 0, {}
        while i < len(chunk):
            fp = len(body)
            body.append(0)
            flags = 0
            for bit in range(8):
                if i >= len(chunk):
                    break
                bc, mask = _bits(i)
                best_len, best_off = 0, 0
                for j in reversed(heads.get(chunk[i:i + 3], [])[-32:]):
                    if i - j > (1 << bc):
                        break
                    L = 0
                    while L < mask + 3 and i + L < len(chunk) and chunk[j + L] == chunk[i + L]:
                        L += 1
                    if L > best_len:
                        best_len, best_off = L, i - j
                step = best_len if best_len >= 3 else 1
                if best_len >= 3:
                    body += struct.pack("<H", ((best_off - 1) << (16 - bc)) | (best_len - 3))
                    flags |= 1 << bit
                else:
                    body.append(chunk[i])
                for k in range(i, i + step):
                    heads.setdefault(chunk[k:k + 3], []).append(k)
                i += step
            body[fp] = flags
        if len(body) > 4096 or (len(chunk) == 4096 and len(body) >= 4096):
            out += struct.pack("<H", 0x3FFF) + chunk + b"\0" * (4096 - len(chunk))
        else:
            out += struct.pack("<H", 0xB000 | (len(body) - 1)) + body
    return bytes(out)


def build_cfb(streams: dict) -> bytes:
    """{"VBA/dir": bytes, ...} → OLE 复合文档（v3，512 字节扇区，小于 4096 字节的流放进小流）。"""
    SS, MS, CUT = 512, 64, 4096
    FREE, END, FATSECT, NOS = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF
    root = {"name": "Root Entry", "type": 5, "kids": {}, "data": None}
    for path, data in streams.items():
        node = root
        parts = path.split("/")
        for p in parts[:-1]:
            node = node["kids"].setdefault(p, {"name": p, "type": 1, "kids": {}, "data": None})
        node["kids"][parts[-1]] = {"name": parts[-1], "type": 2, "kids": {}, "data": data}
    entries, queue = [], [root]
    while queue:
        e = queue.pop(0)
        e["sid"] = len(entries)
        entries.append(e)
        queue.extend(sorted(e["kids"].values(), key=lambda x: (len(x["name"]), x["name"].upper())))
    for e in entries:
        kids = sorted(e["kids"].values(), key=lambda x: (len(x["name"]), x["name"].upper()))
        e["child"] = kids[0]["sid"] if kids else NOS
        for a, b in zip(kids, kids[1:]):
            a["right"] = b["sid"]
    mini, minifat, big = bytearray(), [], []
    for e in entries:
        if e["type"] != 2:
            continue
        d = e["data"]
        if len(d) < CUT:
            n = (len(d) + MS - 1) // MS
            e["start"] = len(mini) // MS if n else END
            for k in range(n):
                minifat.append(e["start"] + k + 1 if k < n - 1 else END)
            mini += d + b"\0" * (n * MS - len(d))
        else:
            big.append(e)
    n_dir = (len(entries) * 128 + SS - 1) // SS
    n_mf = (len(minifat) * 4 + SS - 1) // SS
    n_ms = (len(mini) + SS - 1) // SS
    n_big = sum((len(e["data"]) + SS - 1) // SS for e in big)
    D, F = n_dir + n_mf + n_ms + n_big, 1
    while F * (SS // 4) < D + F:
        F += 1
    fat = [FREE] * (F * SS // 4)
    for k in range(F):
        fat[k] = FATSECT
    pos = [F]

    def chain(n):
        start = pos[0]
        for k in range(n):
            fat[start + k] = start + k + 1 if k < n - 1 else END
        pos[0] += n
        return start if n else END
    first_dir = chain(n_dir)
    first_mf = chain(n_mf)
    ms_start = chain(n_ms)
    for e in big:
        e["start"] = chain((len(e["data"]) + SS - 1) // SS)
    root["start"], root["data"] = ms_start, bytes(mini)
    dirb = bytearray()
    for e in entries:
        nm = e["name"].encode("utf-16-le")
        rec = bytearray(128)
        rec[:len(nm)] = nm
        struct.pack_into("<HBB", rec, 64, len(nm) + 2, e["type"], 1)
        struct.pack_into("<III", rec, 68, NOS, e.get("right", NOS), e["child"])
        size = len(e["data"]) if e["data"] is not None else 0
        struct.pack_into("<IQ", rec, 116, e.get("start", END) if e["type"] != 1 else 0, size)
        dirb += rec
    while len(dirb) % SS:
        empty = bytearray(128)
        struct.pack_into("<III", empty, 68, NOS, NOS, NOS)
        dirb += empty
    mfb = b"".join(struct.pack("<I", x) for x in minifat)
    mfb += b"\xff" * ((-len(mfb)) % SS)
    body = b"".join(struct.pack("<%dI" % (SS // 4), *fat[i * 128:(i + 1) * 128]) for i in range(F))
    body += bytes(dirb) + mfb + bytes(mini) + b"\0" * ((-len(mini)) % SS)
    for e in big:
        body += e["data"] + b"\0" * ((-len(e["data"])) % SS)
    hdr = bytearray(512)
    hdr[:8] = W.CFB_MAGIC
    struct.pack_into("<HHHHH", hdr, 0x18, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<IIIIIIIII", hdr, 0x28, 0, F, first_dir, 0, CUT, first_mf if n_mf else END, n_mf, END, 0)
    struct.pack_into("<109I", hdr, 0x4C, *(list(range(F)) + [FREE] * (109 - F)))
    return bytes(hdr) + body


REGEXP_LIBID = ("*\\G{3F4DACA7-160D-11D2-A8E9-00104B365C9F}#5.5#0#C:\\Windows\\System32\\vbscript.dll\\3#"
                "Microsoft VBScript Regular Expressions 5.5")


def build_vba(modules, codepage=936, prefix="", refs=()):
    """modules: [(名字, 源码)]；refs: [(引用名, libid)] → VBA 工程的流。"""
    enc = W._cp(codepage)

    def rec(rid, data):
        return struct.pack("<HI", rid, len(data)) + data
    d = bytearray()
    d += rec(0x0001, struct.pack("<I", 1)) + rec(0x0002, struct.pack("<I", 0x0804))
    d += rec(0x0014, struct.pack("<I", 0x0804)) + rec(0x0003, struct.pack("<H", codepage))
    d += rec(0x0004, b"VBAProject") + rec(0x0005, b"") + rec(0x0040, b"")
    d += rec(0x0006, b"") + rec(0x003D, b"") + rec(0x0007, struct.pack("<I", 0)) + rec(0x0008, struct.pack("<I", 0))
    d += struct.pack("<HI", 0x0009, 4) + struct.pack("<IH", 1, 0)
    d += rec(0x000C, b"") + rec(0x003C, b"")
    for name, libid in refs:  # REFERENCENAME + REFERENCEREGISTERED（MS-OVBA 2.3.4.2.2）
        lb = libid.encode("ascii")
        d += rec(0x0016, name.encode(enc)) + rec(0x003E, name.encode("utf-16-le"))
        d += rec(0x000D, struct.pack("<I", len(lb)) + lb + struct.pack("<IH", 0, 0))
    d += rec(0x000F, struct.pack("<H", len(modules))) + rec(0x0013, struct.pack("<H", 0xFFFF))
    streams = {}
    for name, code in modules:
        nb, nu = name.encode(enc), name.encode("utf-16-le")
        cache = b"\xAB" * 37  # 假的 performance cache，测 MODULEOFFSET
        d += rec(0x0019, nb) + rec(0x0047, nu) + rec(0x001A, nb) + rec(0x0032, nu)
        d += rec(0x001C, b"") + rec(0x0048, b"") + rec(0x0031, struct.pack("<I", len(cache)))
        d += rec(0x001E, struct.pack("<I", 0)) + rec(0x002C, struct.pack("<H", 0xFFFF))
        d += rec(0x0021, b"") + rec(0x002B, b"")
        src = ('Attribute VB_Name = "%s"\r\n' % name + code.replace("\n", "\r\n")).encode(enc, "replace")
        streams[prefix + "VBA/" + name] = cache + ovba_compress(src)
    d += struct.pack("<HI", 0x0010, 0)
    streams[prefix + "VBA/dir"] = ovba_compress(bytes(d))
    streams[prefix + "VBA/_VBA_PROJECT"] = b"\xcc\x61\xff\xff\x00\x00\x00"
    streams[prefix + "PROJECT"] = ("".join("Module=%s\r\n" % n for n, _ in modules)).encode(enc)
    return streams


def build_xlsm(vba_bin: bytes, part="xl/vbaProject.bin") -> bytes:
    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr(part, vba_bin)
    return bio.getvalue()


VBA_LICENSE = (
    "Function 机器码() As String\n"
    "    ' wmic csproduct get uuid  这一行是注释，不该报\n"
    "    Shell \"cmd /c wmic bios get serialnumber > %TEMP%\\sn.txt\", vbHide\n"
    "    Dim re As Object\n"
    "    Set re = CreateObject(\"VBScript.RegExp\")\n"
    "    Shell \"wscript.exe C:\\tools\\同步.vbs\"\n"
    "End Function\n"
)


def rules_of(findings):
    return sorted(f.rule for f in findings)


# ---------------------------------------------------------------------------

class TestWmicParse(unittest.TestCase):
    def ps(self, cmd, for_bat=False):
        info = W.parse_wmic(cmd)
        return W.wmic_to_ps(info, for_bat)

    def test_single_property(self):
        self.assertEqual(self.ps(" csproduct get uuid")[0], "(Get-CimInstance Win32_ComputerSystemProduct).UUID")
        self.assertEqual(self.ps(" bios get SerialNumber /value")[0], "(Get-CimInstance Win32_BIOS).SerialNumber")
        ps, note = self.ps(" baseboard get serialnumber")
        self.assertEqual(ps, "(Get-CimInstance Win32_BaseBoard).SerialNumber")
        self.assertIn("To be filled by O.E.M.", note)

    def test_multi_props_with_spaces(self):
        info = W.parse_wmic(" process get name, processid")
        self.assertEqual(info["props"], ["name", "processid"])
        self.assertEqual(W.wmic_to_ps(info)[0], "Get-CimInstance Win32_Process | Select-Object Name,ProcessId")

    def test_where_delete_process(self):
        ps, _ = self.ps(' process where name="notepad.exe" delete')
        self.assertEqual(ps, "Get-CimInstance Win32_Process -Filter \"name='notepad.exe'\" | Invoke-CimMethod -MethodName Terminate")
        ps, _ = self.ps(' process where "name=\'notepad.exe\'" delete', for_bat=True)
        self.assertEqual(ps, "Get-CimInstance Win32_Process -Filter 'name=''notepad.exe''' | Invoke-CimMethod -MethodName Terminate")
        self.assertNotIn('"', ps)

    def test_where_paren(self):
        ps, _ = self.ps(' logicaldisk where (DeviceID="C:") get freespace')
        self.assertEqual(ps, "(Get-CimInstance Win32_LogicalDisk -Filter \"DeviceID='C:'\").FreeSpace")

    def test_node(self):
        ps, note = self.ps(" /node:srv01 os get caption,version /format:list")
        self.assertEqual(ps, "Get-CimInstance Win32_OperatingSystem -ComputerName srv01 | Select-Object Caption,Version | Format-List")
        self.assertIn("DCOM", note)

    def test_localdatetime(self):
        self.assertEqual(self.ps(" os get localdatetime /value")[0], "Get-Date -Format yyyyMMddHHmmss")

    def test_path_class(self):
        self.assertEqual(self.ps(" path Win32_VideoController get name")[0], "(Get-CimInstance Win32_VideoController).Name")

    def test_call_create(self):
        self.assertEqual(self.ps(' process call create "notepad.exe C:\\a b.txt"')[0],
                         "Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{CommandLine='notepad.exe C:\\a b.txt'}")

    def test_set(self):
        ps, _ = self.ps(' computersystem where name="PC1" set AutomaticManagedPagefile=False')
        self.assertEqual(ps, "Get-CimInstance Win32_ComputerSystem -Filter \"name='PC1'\" | Set-CimInstance -Property @{AutomaticManagedPagefile=False}")

    def test_product_note(self):
        _, note = self.ps(" product get name,version")
        self.assertIn("Uninstall", note)

    def test_unknown_alias(self):
        ps, note = self.ps(" foobar get x")
        self.assertEqual(ps, "")
        self.assertIn("rules", note)

    def test_list_and_empty(self):
        self.assertEqual(self.ps(" startup list full")[0], "Get-CimInstance Win32_StartupCommand | Format-List")
        self.assertEqual(W.parse_wmic(""), {})
        self.assertEqual(W.parse_wmic(" /?"), {})

    def test_stops_at_pipe_and_redirect(self):
        info = W.parse_wmic(" cpu get name | findstr /v Name > a.txt")
        self.assertEqual(info["props"], ["name"])
        info = W.parse_wmic(" cpu get name ^| findstr x")
        self.assertEqual(info["props"], ["name"])

    def test_alias_table_sane(self):
        self.assertGreaterEqual(len(W.WMIC_ALIASES), 80)
        for k, v in W.WMIC_ALIASES.items():
            self.assertEqual(k, k.lower())
            self.assertRegex(v, r"^(Win32|CIM)_\w+$")
        for old, new, _n in W.WMIC_RECIPES:
            self.assertTrue(old.startswith("wmic "))
            self.assertTrue(new)

    def test_slmgr_map(self):
        cmd, how = W._slmgr_fix(" /ato")
        self.assertEqual(cmd, "Invoke-OSLicense -ActivateOnline")
        self.assertIn("微软原文", how)
        cmd, how = W._slmgr_fix(" -dlv")
        self.assertEqual(cmd, "Get-OSLicenseInfo")
        cmd, how = W._slmgr_fix(" /skms kms.example.local:1688")
        self.assertEqual(cmd, "Set-KmsLicenseInfo -ServerName kms.example.local -Port 1688")
        self.assertEqual(W._slmgr_fix(" -skms kms01")[0], "Set-KmsLicenseInfo -ServerName kms01")
        self.assertEqual(W._slmgr_fix(" /skms")[0], "Set-KmsLicenseInfo -ServerName <主机> [-Port <端口>]")
        self.assertIn("Get-Help", how)
        cmd, how = W._slmgr_fix(" /dti")
        self.assertEqual(cmd, "")
        self.assertIn("没核实", how)

    def test_mask_key(self):
        s = W.mask_secrets("slmgr /ipk ABCDE-FGHIJ-KLMNO-PQRST-UVWXY")
        self.assertNotIn("ABCDE", s)
        self.assertIn("UVWXY", s)


class TestScanText(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def put(self, name, text, enc="utf-8"):
        p = os.path.join(self.tmp, name)
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, "wb") as f:
            f.write(text.encode(enc) if isinstance(text, str) else text)
        return p

    def scan(self, *paths, **kw):
        return W.scan(list(paths) or [self.tmp], **kw)["findings"]

    def test_bat(self):
        self.put("授权.bat", "\r\n".join([
            "@echo off",
            "rem wmic csproduct get uuid",
            ":: wmic bios get serialnumber",
            "for /f \"skip=1 delims=\" %%a in ('wmic csproduct get uuid') do set ID=%%a",
            "DISM /Online /Add-Capability /CapabilityName:WMIC~~~~",
            "cscript //nologo C:\\tools\\clean.vbs",
            "cscript //nologo slmgr.vbs /ipk ABCDE-FGHIJ-KLMNO-PQRST-UVWXY",
            "winrm quickconfig -q",
            "powershell -Version 2 -File old.ps1",
            "powershell -v 2.0 -Command Get-Date",
            "powershell -Version 20 -Command x",
            "dism /online /enable-feature /featurename:MicrosoftWindowsPowerShellV2Root",
            "echo done",
        ]), enc="gbk")
        fs = self.scan()
        self.assertEqual(rules_of(fs), sorted(["W01", "W02", "V02", "V03", "V04", "P01", "P01", "P02"]))
        w01 = [f for f in fs if f.rule == "W01"][0]
        self.assertEqual(w01.line, 4)
        self.assertEqual(w01.level, "broken")
        self.assertIn("(Get-CimInstance Win32_ComputerSystemProduct).UUID", w01.fix)
        self.assertIn('for /f "usebackq delims="', w01.fix)
        self.assertIn("skip=1", w01.note)
        v03 = [f for f in fs if f.rule == "V03"][0]
        self.assertEqual(v03.fix, "Invoke-OSLicense -InstallProductKey <原密钥>")
        self.assertIn("UVWXY", W._clip(v03.code))
        self.assertNotIn("ABCDE", W._clip(v03.code))
        for f in fs:
            self.assertTrue(f.sources)
            for s in f.sources:
                self.assertIn(s, W.SOURCES)

    def test_utf16_bat(self):
        self.put("u16.cmd", "\ufeffwmic os get caption\r\n", enc="utf-16-le")
        self.assertEqual(rules_of(self.scan()), ["W01"])

    def test_ps1(self):
        self.put("a.ps1", "\n".join([
            "<#",
            "wmic cpu get name   块注释里，不该报",
            "#>",
            "# wmic bios get serialnumber",
            "$sn = wmic bios get serialnumber",
            "$x = Get-WmiObject Win32_BIOS",
            "$y = gwmi -Class Win32_OperatingSystem",
            "Set-Item WSMan:\\localhost\\Client\\TrustedHosts * -Force",
            "& cscript.exe //E:VBScript helper.txt",
        ]))
        fs = self.scan()
        self.assertEqual(rules_of(fs), ["P03", "P03", "V02", "W01"])
        w = [f for f in fs if f.rule == "W01"][0]
        self.assertEqual(w.line, 5)
        self.assertEqual(w.fix, "(Get-CimInstance Win32_BIOS).SerialNumber")
        p3 = [f for f in fs if f.rule == "P03"][0]
        self.assertIn("Get-CimInstance", p3.fix)

    def test_vbs_and_wsf_and_hta(self):
        self.put("x.vbs", "' 注释\nSet o = GetObject(\"winmgmts:\\\\.\\root\\cimv2\")\nSet re = New RegExp\n")
        self.put("y.wsf", '<job><script language="VBScript">WScript.Echo 1</script></job>')
        self.put("z.wsf", '<job><script language="JScript">WScript.Echo(1)</script></job>')
        self.put("w.hta", '<html><script type="text/vbscript">MsgBox 1</script></html>')
        self.put("e.vbe", b"#@~^AAAAAA==\x00\x01garbage")
        fs = self.scan()
        by_file = {}
        for f in fs:
            by_file.setdefault(os.path.basename(f.file), []).append(f.rule)
        self.assertEqual(by_file.get("x.vbs"), ["V01"])  # GetObject(winmgmts) 不是 wmic，不报
        self.assertEqual(by_file.get("y.wsf"), ["V01"])
        self.assertNotIn("z.wsf", by_file)
        self.assertEqual(by_file.get("w.hta"), ["V01"])
        self.assertEqual(by_file.get("e.vbe"), ["V01"])

    def test_source_code(self):
        self.put("app/main.py", "import subprocess\n# wmic 注释\nout = subprocess.check_output(['wmic', 'csproduct', 'get', 'uuid'])\nimport winrm\n")
        self.put("app/index.js", "// wmic\nexec('wmic process where name=\"node.exe\" get processid', cb)\n")
        self.put("readme.md", "用 wmic 查序列号\n")
        fs = self.scan()
        self.assertEqual(rules_of(fs), ["W01", "W01"])
        py = [f for f in fs if f.file.endswith("main.py")][0]
        self.assertEqual(py.fix, "(Get-CimInstance Win32_ComputerSystemProduct).UUID")
        js = [f for f in fs if f.file.endswith("index.js")][0]
        self.assertIn("-Filter \"name='node.exe'\"", js.fix)
        # --all-text 连文档也扫
        self.assertEqual(len(self.scan(all_text=True)), 3)

    def test_not_false_positive(self):
        self.put("ok.bat", "\r\n".join([
            "echo wmic_dlc.zip",
            "set X=mywmic",
            "powershell -NoProfile -Command \"(Get-CimInstance Win32_BIOS).SerialNumber\"",
            "cscript //nologo build.js",
        ]))
        self.assertEqual(self.scan(), [])

    def test_binary_and_size_skip(self):
        self.put("bin.ini", b"\x00\x01\x02wmic\x00" * 10)
        self.put("big.bat", "wmic os get caption\r\n" * 10)
        rep = W.scan([self.tmp], max_mb=0.0001)
        self.assertEqual(rep["findings"], [])
        self.assertTrue(rep["stats"]["skipped"])

    def test_relative_paths_and_prn(self):
        self.put("sub/deploy.cmd", "cscript %windir%\\System32\\Printing_Admin_Scripts\\zh-CN\\prnport.vbs -l\r\n")
        rep = W.scan([self.tmp])
        f = rep["findings"][0]
        self.assertEqual(f.rule, "V04")
        top = os.path.basename(self.tmp)
        self.assertEqual(f.file, os.path.join(top, "sub", "deploy.cmd"))
        self.assertNotIn(os.path.dirname(self.tmp), W.render_html(rep))

    def test_skip_dirs(self):
        self.put(".git/hooks/x.bat", "wmic os get caption")
        self.put("node_modules/pkg/index.js", "exec('wmic os get caption')")
        fs = self.scan()
        self.assertEqual(len(fs), 1)
        self.assertIn("node_modules", fs[0].file)


class TestVba(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def write(self, name, data):
        p = os.path.join(self.tmp, name)
        with open(p, "wb") as f:
            f.write(data)
        return p

    def test_ovba_roundtrip(self):
        for c in [b"", b"a", b"abcabcabc" * 50, ("Sub 测试()\r\nEnd Sub\r\n" * 600).encode("gbk"), b"\0" * 4096, b"x" * 4097]:
            self.assertEqual(W.ovba_decompress(ovba_compress(c)), c)
        with self.assertRaises(W.VbaError):
            W.ovba_decompress(b"\x02abc")

    def test_xlsm(self):
        vb = build_cfb(build_vba([("授权", VBA_LICENSE), ("空模块", "Sub A()\nEnd Sub\n")], refs=[("VBScript_RegExp_55", REGEXP_LIBID)]))
        p = self.write("报表.xlsm", build_xlsm(vb))
        mods = W.extract_vba(p)
        names = [m[0] for m in mods]
        self.assertEqual(names, ["<工程引用>", "授权", "空模块"])
        self.assertIn("CreateObject(\"VBScript.RegExp\")", mods[1][1])
        rep = W.scan([self.tmp])
        fs = rep["findings"]
        self.assertEqual(rep["stats"]["vba_modules"], 2)
        self.assertEqual(rules_of(fs), ["V02", "V05", "V05", "W01"])
        ref = [f for f in fs if f.line == 0][0]
        self.assertEqual(ref.rule, "V05")
        self.assertTrue(ref.file.endswith("!<工程引用>"))
        w = [f for f in fs if f.rule == "W01"][0]
        self.assertTrue(w.file.endswith("报表.xlsm!授权"))
        self.assertEqual(w.line, 4)  # 第 1 行是 Attribute VB_Name
        self.assertIn("WMI 没删", w.note)
        self.assertIn("(Get-CimInstance Win32_BIOS).SerialNumber", w.fix)
        self.assertIn('GetObject("winmgmts:\\\\.\\root\\cimv2").ExecQuery("SELECT SerialNumber FROM Win32_BIOS")', w.fix)
        self.assertNotIn("\r", w.fix)
        v5 = [f for f in fs if f.rule == "V05" and f.line][0]
        self.assertIn("2508", v5.fix)

    def test_xls_ole_and_doc(self):
        streams = build_vba([("Module1", "Sub X()\n    Shell \"wmic os get caption\"\nEnd Sub\n")], codepage=1252, prefix="_VBA_PROJECT_CUR/")
        streams["Workbook"] = b"\x09\x08" + b"\0" * 6000  # 大流，走普通扇区
        self.write("old.xls", build_cfb(streams))
        streams = build_vba([("NewMacros", "Sub Y()\n    x = 1\nEnd Sub\n")], codepage=1252, prefix="Macros/")
        streams["WordDocument"] = b"\xec\xa5" + b"\0" * 5000
        self.write("old.doc", build_cfb(streams))
        rep = W.scan([self.tmp])
        self.assertEqual(rep["stats"]["office_files"], 2)
        self.assertEqual(rep["stats"]["vba_modules"], 2)
        self.assertEqual(rules_of(rep["findings"]), ["W01"])

    def test_no_macro_and_broken(self):
        self.write("plain.xlsm", build_xlsm(b"", part="xl/workbook.xml"))
        self.write("bad.xls", W.CFB_MAGIC + b"\0" * 100)
        rep = W.scan([self.tmp])
        self.assertEqual(rep["findings"], [])
        self.assertEqual(rep["stats"]["office_files"], 1)
        self.assertEqual(len(rep["stats"]["errors"]), 1)

    @unittest.skipUnless(os.environ.get("WLS_REAL_VBA"), "没设 WLS_REAL_VBA（真实 Excel 生成的 vbaProject.bin 或 .xlsm）")
    def test_real_file(self):
        p = os.environ["WLS_REAL_VBA"]
        with open(p, "rb") as f:
            data = f.read()
        if data[:2] != b"PK" and not p.lower().endswith(".bin"):
            self.skipTest("不是 vbaProject.bin/.xlsm")
        mods = W.extract_vba(p, data if data[:2] == b"PK" else data)
        code_mods = [m for m in mods if m[0] != "<工程引用>"]
        self.assertTrue(code_mods)
        for name, code in code_mods:
            self.assertIn('Attribute VB_Name = "%s"' % name, code)
        refs = [m for m in mods if m[0] == "<工程引用>"]
        self.assertTrue(refs)
        self.assertRegex(refs[0][1], r"\*\\[GH]\{[0-9A-Fa-f-]{36}\}#")  # 引用串形如 *\G{GUID}#2.0#0#路径#名字


class TestReports(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        with open(os.path.join(self.tmp, "a&b.bat"), "w", encoding="utf-8") as f:
            f.write("wmic process where name=\"<script>.exe\" delete\nslmgr /ato\npowershell -version 2\n")
        self.rep = W.scan([self.tmp])

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_html(self):
        h = W.render_html(self.rep)
        self.assertNotIn("<script>", h)
        self.assertIn("&lt;script&gt;", h)
        self.assertIn("已经坏了", h)
        for v in W.SOURCES.values():
            self.assertIn(html_escape(v["url"]), h)
        self.assertIn("2026-08 / 2026-09", h)

    def test_csv(self):
        rows = list(csv.reader(io.StringIO(W.render_csv(self.rep))))
        self.assertEqual(rows[0], W.CSV_HEAD)
        self.assertEqual(len(rows), 4)
        self.assertEqual(rows[1][0], "已经坏了")
        self.assertIn("https://", rows[1][-1])

    def test_md_json(self):
        md = W.render_markdown(self.rep)
        self.assertIn("| 已经坏了 | 1 |", md)
        self.assertIn("| 定了要坏 | 1 |", md)
        self.assertIn("| 提示 | 1 |", md)
        j = json.loads(W.render_json(self.rep))
        self.assertEqual(j["summary"]["total"], 3)
        self.assertEqual(j["findings"][0]["source_refs"][0]["id"], "wmic_win11")

    def test_empty(self):
        rep = W.scan([os.path.join(self.tmp, "nothing")])
        self.assertIn("没有发现问题", W.render_html(rep))

    def test_rules_md(self):
        md = W.render_rules_md()
        self.assertIn("| csproduct | Win32_ComputerSystemProduct |", md)
        self.assertIn("Invoke-OSLicense -ActivateOnline", md)


def html_escape(s):
    import html
    return html.escape(s)


class TestCli(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.bat = os.path.join(self.tmp, "a.bat")
        with open(self.bat, "w", encoding="utf-8") as f:
            f.write("powershell -version 2 -file x.ps1\n")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def run_cli(self, *args):
        r = subprocess.run([sys.executable, os.path.join(HERE, "win_legacy_scan.py")] + list(args),
                           capture_output=True, timeout=120)
        return r.returncode, r.stdout.decode("utf-8", "replace"), r.stderr.decode("utf-8", "replace")

    def test_scan_outputs(self):
        for ext in ("html", "csv", "md", "json"):
            out = os.path.join(self.tmp, "r." + ext)
            rc, _o, err = self.run_cli("scan", self.tmp, "-o", out)
            self.assertEqual(rc, 0, err)
            self.assertTrue(os.path.getsize(out) > 100)
        with open(os.path.join(self.tmp, "r.csv"), "rb") as f:
            self.assertTrue(f.read().startswith(b"\xef\xbb\xbf"))

    def test_fail_on(self):
        self.assertEqual(self.run_cli("scan", self.tmp, "--fail-on", "info", "-o", os.path.join(self.tmp, "x.md"))[0], 1)
        self.assertEqual(self.run_cli("scan", self.tmp, "--fail-on", "broken", "-o", os.path.join(self.tmp, "x.md"))[0], 0)

    def test_rules_template_doctor(self):
        rc, out, _ = self.run_cli("rules")
        self.assertEqual(rc, 0)
        self.assertIn("Win32_BaseBoard", out)
        rc, out, _ = self.run_cli("template", "for-f")
        self.assertIn("usebackq", out)
        rc, out, _ = self.run_cli("doctor")
        self.assertEqual(rc, 0)
        self.assertTrue(out.strip())


class TestServerEol(unittest.TestCase):
    """Windows Server 2012/2016 停支持自查（纯函数，各平台都跑）。"""

    def eol(self, **kw):
        import datetime
        return dict(W.server_eol(kw, datetime.date(2026, 12, 5)))

    def test_ws2016_oem_physical(self):
        r = self.eol(build="14393", product="Windows Server 2016 Standard", edition_id="ServerStandard",
                     channel="OEM:DM", model="PowerEdge R730", manufacturer="Dell Inc.",
                     cores_per_proc=[10, 10], vcpus=40, lbfo_teams=2)
        self.assertIn("还剩 38 天", r["Server 停支持"])
        self.assertIn("OEM", r["许可通道"])
        self.assertIn("至少 20 核", r["ESU 计费核数"])
        self.assertIn("世纪互联", r["国内注意"])
        self.assertIn("2 个 NIC Teaming", r["升级路径"])

    def test_ws2016_small_physical_min16(self):
        r = self.eol(build="14393", product="Windows Server 2016 Standard", cores_per_proc=[4])
        self.assertIn("至少 16 核", r["ESU 计费核数"])

    def test_ws2016_two_small_cpus(self):
        r = self.eol(build="14393", product="Windows Server 2016 Standard", cores_per_proc=[4, 4])
        self.assertIn("至少 16 核", r["ESU 计费核数"])

    def test_ws2016_vm(self):
        r = self.eol(build="14393", product="Windows Server 2016 Datacenter", channel="Volume:GVLK",
                     model="VMware Virtual Platform", manufacturer="VMware, Inc.", cores_per_proc=[4], vcpus=4,
                     install_type="Server Core")
        self.assertIn("虚拟机", r["ESU 计费核数"])
        self.assertIn("至少 8 核", r["ESU 计费核数"])
        self.assertIn("批量许可", r["许可通道"])
        self.assertIn("Server Core", r["升级路径"])

    def test_ws2016_essentials(self):
        r = self.eol(build="14393", product="Windows Server 2016 Essentials", edition_id="ServerSolution")
        self.assertIn("Essentials", r["ESU 资格"])

    def test_after_end(self):
        import datetime
        r = dict(W.server_eol({"build": "14393", "product": "Windows Server 2016 Standard"}, datetime.date(2027, 2, 1)))
        self.assertIn("已于 2027-01-12 结束", r["Server 停支持"])

    def test_ws2012r2(self):
        r = self.eol(build="9600")
        self.assertIn("2026-10-13", r["Server 停支持"])

    def test_client_and_sql(self):
        r = self.eol(build="26100", sql=[("SQLEXPRESS", "13.0.6300.2")])
        self.assertNotIn("Server 停支持", r)
        self.assertIn("SQL Server 2016", r["SQL Server"])

    def test_min_cores(self):
        self.assertEqual(W.esu_min_cores(False, [6]), 16)
        self.assertEqual(W.esu_min_cores(False, [12, 12]), 24)
        self.assertEqual(W.esu_min_cores(True, [], 2), 8)
        self.assertEqual(W.esu_min_cores(True, [], 12), 12)


@unittest.skipUnless(IS_WIN, "只在 Windows 上跑")
class TestOnWindows(unittest.TestCase):
    """把生成的写法真的交给 cmd / PowerShell 执行。"""

    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def run_bat(self, text):
        p = os.path.join(self.tmp, "t.bat")
        with open(p, "w", encoding="gbk", newline="\r\n") as f:
            f.write(text)
        r = subprocess.run(["cmd", "/c", p], capture_output=True, timeout=180)
        return r.returncode, W.decode_text(r.stdout)

    def test_generated_for_f_lines(self):
        cases = [" os get caption", " logicaldisk where \"DeviceID='C:'\" get freespace",
                 ' process where name="explorer.exe" get processid', " os get localdatetime"]
        bat = "@echo off\n"
        for i, c in enumerate(cases):
            ps, _ = W.wmic_to_ps(W.parse_wmic(c), for_bat=True)
            bat += W.bat_line_for(ps, "V%d" % i).replace("%%%%", "%%") + "\n"
            bat += "echo V%d=%%V%d%%\n" % (i, i)
        rc, out = self.run_bat(bat)
        vals = dict(l.split("=", 1) for l in out.splitlines() if "=" in l)
        self.assertIn("Windows", vals.get("V0", ""))
        self.assertRegex(vals.get("V1", ""), r"^\d+$")
        self.assertRegex(vals.get("V3", ""), r"^\d{14}$")

    @unittest.skipUnless(os.path.exists(os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "vbscript.dll")),
                         "本机 VBScript 已不可用")
    def test_wql_line_runs_in_vbscript(self):
        """给 VBA 的 winmgmts 写法语法和 VBA 一样，用 cscript 跑一遍确认能取到值。"""
        lines = []
        for i, c in enumerate([" os get caption", " logicaldisk where \"DeviceID='C:'\" get freespace"]):
            lines.append(W.wmic_to_wql(W.parse_wmic(c)))
            lines.append("WScript.Echo \"R%d=\" & v" % i)
        p = os.path.join(self.tmp, "t.vbs")
        with open(p, "w", encoding="gbk", newline="\r\n") as f:
            f.write("\n".join(lines) + "\n")
        r = subprocess.run(["cscript", "//nologo", p], capture_output=True, timeout=120)
        vals = dict(l.split("=", 1) for l in W.decode_text(r.stdout).splitlines() if "=" in l)
        self.assertIn("Windows", vals.get("R0", ""))
        self.assertRegex(vals.get("R1", ""), r"^\d+$")

    def test_machine_id_fallback(self):
        fake = ("$c=@(@('UUID',{'FFFFFFFF-FFFF-FFFF-FFFF-FFFFFFFFFFFF'}),@('UUID2',{'00000000-0000-0000-0000-000000000000'}),"
                "@('UUID3',{'03000200-0400-0500-0006-000700080009'}),@('BASEBOARD',{'To be filled by O.E.M.'}),"
                "@('BIOS',{'   '}),@('X',{throw 'boom'}),@('DISK0',{'Default string'}),@('GOOD',{' ABC123 '}));")
        ps = W._MID_BAD + fake + W._MID_LOOP
        bat = ('@echo off\nfor /f "usebackq tokens=1,2,3 delims=|" %%a in (`powershell -NoProfile -Command "' + ps +
               '"`) do echo SRC=%%a& echo VAL=%%b& echo HASH=%%c\n')
        rc, out = self.run_bat(bat)
        vals = dict(l.split("=", 1) for l in out.splitlines() if "=" in l)
        self.assertEqual(vals.get("SRC"), "GOOD")
        self.assertEqual(vals.get("VAL"), "ABC123")
        self.assertEqual(vals.get("HASH"), hashlib.sha256(b"GOOD:ABC123").hexdigest().upper())

    def test_machine_id_template_runs(self):
        rc, out = self.run_bat(W.TEMPLATES["machine-id-bat"].replace("\r\n", "\n"))
        self.assertEqual(rc, 0, out)
        vals = dict(l.split("=", 1) for l in out.splitlines() if "=" in l)
        self.assertIn(vals.get("MID_SRC"), ("UUID", "BASEBOARD", "BIOS", "DISK0", "MACHINEGUID"))
        self.assertRegex(vals.get("MID_HASH", ""), r"^[0-9A-F]{64}$")
        self.assertEqual(vals["MID_HASH"], hashlib.sha256((vals["MID_SRC"] + ":" + vals["MID"]).encode("utf-8")).hexdigest().upper())

    def test_for_f_template_runs(self):
        rc, out = self.run_bat(W.TEMPLATES["for-f"].replace("\r\n", "\n"))
        vals = dict(l.split("=", 1) for l in out.splitlines() if "=" in l)
        self.assertRegex(vals.get("NOW", ""), r"^\d{14}$")
        self.assertRegex(vals.get("FREE_C", ""), r"^\d+$")
        self.assertTrue(vals.get("OS_NAME"))

    def test_ps1_template_runs(self):
        p = os.path.join(self.tmp, "mid.ps1")
        with open(p, "w", encoding="utf-8-sig", newline="") as f:
            f.write(W.TEMPLATES["machine-id-ps1"])
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command",
                            "(& '%s').Hash" % p], capture_output=True, timeout=120)
        self.assertRegex(r.stdout.decode("ascii", "replace").strip(), r"^[0-9A-F]{64}$")


if __name__ == "__main__":
    unittest.main()
