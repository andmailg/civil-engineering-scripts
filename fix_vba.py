#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Fix corrupted VBA file where underscores in variable names were replaced with newlines.
Restores proper VBA indentation (4 spaces) and line continuations.
"""

import re

INPUT_FILE = r"C:\Шестаков\Code\vscode\projects\vba-tools\modAtlantPileComplete.bas"
OUTPUT_FILE = r"C:\Шестаков\Code\vscode\projects\vba-tools\modAtlantPileComplete_fixed.bas"

# VBA keywords and patterns that start a new statement
VBA_STATEMENT_STARTERS = [
    r'^\s*(Public\s+Function|Private\s+Function|Public\s+Sub|Private\s+Sub|Function|Sub|Property\s+Get|Property\s+Let|Property\s+Set)',
    r'^\s*(Dim|Dim\s+.*As|Static|Const|ReDim|Option\s+Explicit|Attribute)',
    r'^\s*(If\s+.*Then|Else\s*If|Else|End\s+If|Select\s+Case|Case|End\s+Select)',
    r'^\s*(For\s+.*To|Next|Do\s+While|Do\s+Until|Loop\s+While|Loop\s+Until|Loop|Exit\s+Function|Exit\s+Sub|Exit\s+For|Exit\s+Do)',
    r'^\s*(With|End\s+With|On\s+Error|GoTo|Call|Resume|End\s+Function|End\s+Sub|End\s+Property)',
    r'^\s*(Then|Else|End|Next|Loop)',
    r'^\s*\'',  # comments
    r'^\s*$',   # empty lines
]

def is_statement_start(line):
    """Check if a line starts a new VBA statement."""
    for pattern in VBA_STATEMENT_STARTERS:
        if re.match(pattern, line):
            return True
    return False

def fix_variable_splits(content):
    """Join lines where variable names were split at underscores."""
    lines = content.split('\n')
    joined_lines = []
    
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        
        # Skip empty lines and comments
        if stripped == '' or stripped.startswith("'"):
            joined_lines.append(line)
            i += 1
            continue
        
        # If this line starts a new statement, it's fine
        if is_statement_start(line):
            joined_lines.append(line)
            i += 1
            continue
        
        # This line is a continuation - join with previous line
        if joined_lines:
            prev = joined_lines[-1]
            # Remove trailing whitespace from previous line
            prev_stripped = prev.rstrip()
            joined_lines[-1] = prev_stripped + ' ' + stripped
        else:
            joined_lines.append(line)
        i += 1
    
    return '\n'.join(joined_lines)

def fix_line_continuations(line):
    """Fix line continuation spaces - align under the first char of the continued part."""
    # Lines ending with space+underscore are proper VBA continuations
    # We keep them as-is since they're correct VBA syntax
    return line

def calculate_indentation(line, in_block):
    """Calculate proper indentation level."""
    stripped = line.strip()
    
    if not stripped or stripped.startswith("'"):
        return line
    
    indent = 0
    for item in in_block:
        if item == 'Function' or item == 'Sub' or item == 'Property Get' or \
           item == 'Property Let' or item == 'Property Set' or item == 'If' or \
           item == 'For' or item == 'Do' or item == 'Select Case' or item == 'With':
            indent += 1
    
    # Determine dedent
    lower = stripped.lower()
    dedent = 0
    if lower.startswith('end ') or lower.startswith('else') or lower.startswith('elseif'):
        dedent = 1
    
    # Apply indentation
    actual_indent = max(0, indent - dedent)
    spaces = '    ' * actual_indent
    
    return spaces + stripped

def process_file(input_path, output_path):
    """Main processing pipeline."""
    with open(input_path, 'r', encoding='utf-8') as f:
        content = f.read()
    
    # Step 1: Join split variable names
    content = fix_variable_splits(content)
    
    # Step 2: Clean up multiple spaces
    lines = content.split('\n')
    cleaned_lines = []
    for line in lines:
        # Normalize multiple spaces to single space, but preserve intentional spacing
        cleaned = re.sub(r'  +', ' ', line)
        cleaned_lines.append(cleaned)
    
    # Step 3: Re-indent with proper VBA structure tracking
    lines = cleaned_lines
    in_block = []
    result_lines = []
    
    for line in lines:
        stripped = line.strip()
        
        # Handle empty lines and comments
        if stripped == '' or stripped.startswith("'"):
            result_lines.append(stripped)
            continue
        
        lower = stripped.lower()
        
        # Track block structure
        # Opening keywords
        if re.match(r'(public\s+)?(private\s+)?(function|sub)\s+\w+', lower):
            in_block.append('Function' if 'function' in lower else 'Sub')
            result_lines.append(calculate_indentation(line, in_block))
            continue
        
        if lower.startswith('if ') and 'then' in lower and not lower.startswith('end if'):
            in_block.append('If')
            result_lines.append(calculate_indentation(line, in_block))
            continue
        
        if re.match(r'for\s+\w+\s+to', lower):
            in_block.append('For')
            result_lines.append(calculate_indentation(line, in_block))
            continue
        
        if lower.startswith('do ') or lower == 'do':
            in_block.append('Do')
            result_lines.append(calculate_indentation(line, in_block))
            continue
        
        if lower.startswith('select case'):
            in_block.append('Select Case')
            result_lines.append(calculate_indentation(line, in_block))
            continue
        
        if lower.startswith('with'):
            in_block.append('With')
            result_lines.append(calculate_indentation(line, in_block))
            continue
        
        # Closing keywords
        if lower.startswith('end '):
            if in_block:
                in_block.pop()
            result_lines.append(calculate_indentation(line, in_block))
            continue
        
        if lower == 'else' or lower.startswith('elseif'):
            # Don't change indent level for else/elseif
            result_lines.append(calculate_indentation(line, in_block))
            continue
        
        if lower == 'then' or lower == 'else' or lower == 'end' or \
           lower == 'next' or lower == 'loop':
            result_lines.append(calculate_indentation(line, in_block))
            continue
        
        # Case statements
        if lower.startswith('case '):
            result_lines.append(calculate_indentation(line, in_block))
            continue
        
        # Default: calculate based on current block depth
        result_lines.append(calculate_indentation(line, in_block))
    
    # Step 4: Fix line continuations in parameter lists
    final_lines = []
    for line in result_lines:
        stripped = line.strip()
        if not stripped:
            final_lines.append('')
            continue
        
        # Check if line ends with comma (likely a parameter continuation)
        # and the next non-empty line doesn't start with a keyword
        final_lines.append(line)
    
    # Step 5: Post-process - fix multi-line parameter declarations
    # Join parameters that should be on the same line as function declarations
    final_lines = fix_param_continuations(final_lines)
    
    # Write output
    output = '\n'.join(final_lines)
    
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(output)
    
    print(f"Fixed file written to: {output_path}")
    print(f"Original lines: {len(lines)}")
    print(f"Fixed lines: {len(final_lines)}")

def fix_param_continuations(lines):
    """Fix function parameter declarations that got split across lines."""
    result = []
    i = 0
    
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        
        # Check if this is a function/sub declaration that doesn't end with )
        if (re.match(r'(public\s+)?(private\s+)?(function|sub)\s+\w+', stripped.lower()) and
            ')' not in stripped and i + 1 < len(lines)):
            # Join with next lines until we find )
            combined = stripped
            j = i + 1
            while j < len(lines):
                next_line = lines[j].strip()
                if not next_line or next_line.startswith("'"):
                    j += 1
                    continue
                combined = combined + ' ' + next_line
                if ')' in next_line:
                    break
                j += 1
            result.append(combined)
            i = j + 1
            continue
        
        result.append(line)
        i += 1
    
    return result

if __name__ == '__main__':
    process_file(INPUT_FILE, OUTPUT_FILE)
