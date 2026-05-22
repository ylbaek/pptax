import struct, glob

def read_font_names(path):
    with open(path, 'rb') as f:
        data = f.read()
    num_tables = struct.unpack('>H', data[4:6])[0]
    tables = {}
    for i in range(num_tables):
        tag = data[12+i*16:12+i*16+4].decode('ascii', errors='ignore')
        offset = struct.unpack('>I', data[12+i*16+8:12+i*16+12])[0]
        length = struct.unpack('>I', data[12+i*16+12:12+i*16+16])[0]
        tables[tag] = (offset, length)
    if 'name' not in tables:
        return {}
    off, _ = tables['name']
    count = struct.unpack('>H', data[off+2:off+4])[0]
    str_off = struct.unpack('>H', data[off+4:off+6])[0]
    names = {}
    for i in range(count):
        base = off + 6 + i*12
        pid, eid, lid, nid = struct.unpack('>HHHH', data[base:base+8])
        length, soff = struct.unpack('>HH', data[base+8:base+12])
        raw = data[off + str_off + soff : off + str_off + soff + length]
        try:
            text = raw.decode('utf-16-be') if pid == 3 else raw.decode('latin-1', errors='ignore')
        except Exception:
            continue
        if nid in (1, 2, 4) and pid == 3:
            names[nid] = text
    return names

for f in sorted(glob.glob('../font/Pretendard-*.ttf')):
    n = read_font_names(f)
    family = n.get(1, '?')
    style = n.get(2, '?')
    fullname = n.get(4, '?')
    print(f"{f}: family='{family}'  style='{style}'  fullname='{fullname}'")
