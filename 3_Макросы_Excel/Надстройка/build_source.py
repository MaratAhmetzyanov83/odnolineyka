"""Сборка XLAM из исходных модулей без автоматизации редактора VBA.
Вход: существующая надстройка проекта. Выход: новая копия с теми же ссылками Excel.
Не меняет параметры Office. Зависимости: pywin32, olefile.
"""
import io
import re
import sys
import tempfile
import zipfile
from pathlib import Path
from struct import pack, unpack_from

import olefile
import pythoncom
from build_addin import DEFAULT_OUT, RIBBON, number_lines, to_cp1251


def expand(data):
    assert data[0] == 1
    pos = 1
    result = bytearray()
    while pos < len(data):
        head = unpack_from('<H', data, pos)[0]
        end = pos + (head & 4095) + 3
        pos += 2
        if not head & 32768:
            result.extend(data[pos:end])
            pos = end
            continue
        chunk = bytearray()
        while pos < end:
            flags = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= end:
                    break
                if flags & (1 << bit):
                    token = unpack_from('<H', data, pos)[0]
                    pos += 2
                    shift = 16 - max(4, (len(chunk)-1).bit_length())
                    offset = (token >> shift) + 1
                    for _ in range((token & ((1 << shift)-1)) + 3):
                        chunk.append(chunk[-offset])
                else:
                    chunk.append(data[pos])
                    pos += 1
        result.extend(chunk)
    return bytes(result)


def compress(data):
    result = bytearray(b'\1')
    for start in range(0, len(data), 4096):
        part = data[start:start+4096]
        tokens = bytearray()
        pos = 0
        while pos < len(part):
            idx = len(tokens)
            tokens.append(0)
            for bit in range(8):
                if pos >= len(part):
                    break
                shift = 16 - max(4, (pos-1).bit_length())
                length = 3
                best = -1
                while pos+length <= len(part) and length <= (1 << shift)+2:
                    match = part.rfind(part[pos:pos+length], 0, pos)
                    if match < 0:
                        break
                    best = match
                    length += 1
                if best < 0:
                    tokens.append(part[pos])
                    pos += 1
                else:
                    tokens[idx] |= 1 << bit
                    tokens.extend(pack('<H', ((pos-best-1) << shift) | (length-4)))
                    pos += length-1
        assert len(tokens) <= 4096
        result.extend(pack('<H', 0xb000 | (len(tokens)-1)) + tokens)
    assert expand(result) == data
    return bytes(result)


def build_bin(raw, folder):
    with olefile.OleFileIO(io.BytesIO(raw)) as ole:
        read = lambda k: ole.openstream(k).read()
        project, names = read('PROJECT'), read('PROJECTwm')
        directory = expand(read('VBA/dir'))
        modules = {}
        # Сохранить только исходный текст модулей книги и листа.
        for name in re.findall(rb'Document=(.*?)/', project):
            i = directory.index(b'\x19\0'+pack('<I', len(name))+name)
            j = directory.index(b'\x31\0\x04\0\0\0', i)+6
            offset = unpack_from('<I', directory, j)[0]
            key = name.decode('cp1251')
            modules[key] = expand(read('VBA/'+key)[offset:])
    here = Path(__file__).parent
    for name in ['SX_Spec', 'SX_Groups', 'SX_Ribbon', 'SX_KJ', 'SX_Catalog', 'SX_Release', 'SX_Design', 'SX_Nodes', 'SX_RowNodes']:
        original = name in ('SX_Spec','SX_Groups')
        path = (here.parent if original else here) / (name+'.bas')
        txt = path.read_text(encoding='cp1251' if original else 'utf-8-sig').replace('\n','\r\n')
        if not original:
            txt = to_cp1251(number_lines(txt))
        assert txt.startswith(f'Attribute VB_Name = "{name}"'), name
        modules[name] = (txt.rstrip()+'\r\n').encode('cp1251')
        key = name.encode()
        if b'Module='+key+b'\r\n' not in project:
            project = project.replace(b'\r\nName="', b'\r\nModule='+key+b'\r\nName="',1)
            project += key+b'=0, 0, 0, 0, C\r\n'
            names = names[:-2]+key+b'\0'+name.encode('utf-16le')+b'\0'*4
    def rec(tag, value=b''):
        return pack('<HI',tag,len(value))+value
    marker = b'\x0f\0\x02\0\0\0'
    directory = directory[:directory.rindex(marker)] + rec(15,pack('<H',len(modules))) + rec(19,b'\xff\xff')
    for name in modules:
        key, wide = name.encode('cp1251'), name.encode('utf-16le')
        directory += (rec(25,key)+rec(71,wide)+rec(26,key)+rec(50,wide)+rec(28)+rec(72)
                      +rec(49,b'\0'*4)+rec(30,b'\0'*4)+rec(44,b'\xff\xff')
                      +rec(33 if name.startswith('SX_') else 34)+rec(43))
    directory += rec(16)
    dest = folder/'vbaProject.bin'
    flags = 0x1012
    root = pythoncom.StgCreateDocfile(str(dest),flags)
    vba = root.CreateStorage('VBA',flags,0,0)
    for k,data in [('PROJECT',project),('PROJECTwm',names)]:
        root.CreateStream(k,flags,0,0).Write(data)
    for k,data in [('_VBA_PROJECT',bytes.fromhex('CC61FFFF000000')),('dir',compress(directory))]:
        vba.CreateStream(k,flags,0,0).Write(data)
    for name,data in modules.items():
        vba.CreateStream(name,flags,0,0).Write(compress(data))
    vba.Commit(0)
    del vba
    root.Commit(0)
    del root
    return dest.read_bytes()


def build(path):
    with tempfile.TemporaryDirectory() as tmp, zipfile.ZipFile(DEFAULT_OUT) as src:
        binary = build_bin(src.read('xl/vbaProject.bin'), Path(tmp))
        with zipfile.ZipFile(path, 'x', zipfile.ZIP_DEFLATED) as dest:
            for name in src.namelist():
                data = src.read(name)
                if name == 'xl/vbaProject.bin':
                    data = binary
                if name == 'customUI/customUI14.xml':
                    data = RIBBON.encode()
                dest.writestr(name,data)


if __name__ == '__main__':
    build(sys.argv[1])
