import os

path = r'e:\TestBus\Code.gs'
with open(path, 'r', encoding='utf-8') as f:
    lines = f.readlines()

new_lines = []
skip = False
for line in lines:
    if "let idxIssuer = findIdx(['คนขาย'" in line:
        new_lines.append("    let idxIssuer = findIdx(['คนขาย', 'ผู้ทำรายการ', 'ผู้ขาย', 'Issuer', 'เจ้าหน้าที่']);\n")
        new_lines.append("    if (idxIssuer === -1 && header.length >= 19) idxIssuer = 18;\n")
        new_lines.append("\n")
        new_lines.append("    const findLastIdx = (names) => {\n")
        new_lines.append("      for (let i = header.length - 1; i >= 0; i--) {\n")
        new_lines.append("        if (names.includes(header[i])) return i;\n")
        new_lines.append("      }\n")
        new_lines.append("      return -1;\n")
        new_lines.append("    };\n")
        new_lines.append("    let idxStatus = findLastIdx(['BookingStatus', 'สถานะ']);\n")
        new_lines.append("    if (idxStatus === -1) idxStatus = 21;\n")
        skip = True
    elif "let idxStatus = findIdx(['BookingStatus', 'สถานะ']);" in line:
        continue
    elif "if (idxStatus === -1) idxStatus = 21;" in line:
        continue
    elif "if (idxStatus === -1 && header.length >= 22) idxStatus = 21;" in line:
        continue
    else:
        if skip and line.strip() == "":
            skip = False
            continue
        new_lines.append(line)

with open(path, 'w', encoding='utf-8') as f:
    f.writelines(new_lines)
