import re

path = r'C:\Шестаков\Code\vscode\projects\civil-engineering-scripts\Python\СП16.13330.2017\check_sp16_edit.py'

with open(path, 'rb') as f:
    raw = f.read()

text = raw.decode('utf-8')
lines = text.split('\n')

DEDENT_KEYWORDS = ('else', 'elif', 'except', 'finally')

def fix_indentation(lines):
    result = []
    indent_level = 0
    i = 0
    
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        
        # Blank lines
        if not stripped:
            result.append('')
            i += 1
            continue
        
        # Top-level def/class
        if re.match(r'^def ', stripped) or re.match(r'^class ', stripped):
            indent_level = 0
            result.append(stripped)
            i += 1
            continue
        
        # Decorators at module level
        if stripped.startswith('@') and indent_level == 0:
            result.append(stripped)
            i += 1
            continue
        
        # Module-level imports
        if indent_level == 0 and (stripped.startswith('import ') or stripped.startswith('from ')):
            result.append(stripped)
            i += 1
            continue
        
        # Line ending with ':' (block start) - but not comments
        if stripped.endswith(':') and not stripped.startswith('#') and not stripped.startswith('//'):
            result.append('    ' * indent_level + stripped)
            indent_level += 1
            i += 1
            continue
        
        # else/elif/except/finally - dedent first, then add the line
        if any(stripped.startswith(kw) for kw in DEDENT_KEYWORDS):
            indent_level = max(0, indent_level - 1)
            result.append('    ' * indent_level + stripped)
            indent_level += 1
            i += 1
            continue
        
        # All other lines inside a block get indented
        if indent_level > 0:
            result.append('    ' * indent_level + stripped)
        else:
            result.append(stripped)
        
        i += 1
    
    return result

fixed_lines = fix_indentation(lines)

with open(path, 'w', encoding='utf-8', newline='\n') as f:
    f.write('\n'.join(fixed_lines))

print("Done. Fixed indentation.")
