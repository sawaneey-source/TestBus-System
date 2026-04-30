import os

path = r'e:\TestBus\Code.gs'
with open(path, 'rb') as f:
    content = f.read()

# Remove null bytes (common in UTF-16 interpreted as ASCII)
clean_content = content.replace(b'\x00', b'')

with open(path, 'wb') as f:
    f.write(clean_content)

# Now fix the last line specifically if it's still messed up
with open(path, 'r', encoding='utf-8', errors='ignore') as f:
    lines = f.readlines()

new_lines = []
for line in lines:
    if 'f u n c t i o n' in line:
        new_lines.append('function getAdminPin() { return ADMIN_PIN; }\n')
    else:
        new_lines.append(line)

with open(path, 'w', encoding='utf-8') as f:
    f.writelines(new_lines)
