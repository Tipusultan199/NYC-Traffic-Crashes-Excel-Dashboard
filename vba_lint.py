"""Static checks for VBA modules, to catch compile errors before Excel runs them.
Usage: vba_lint.py <office_constants.txt> <module.bas> [...]
Checks: undeclared identifiers (Option Explicit), unknown Excel/Office constants and types,
block balance (If/For/Do/While/With/Select), 'Expected: =' call syntax, Set misuse,
duplicate declarations, line length and continuation limits, non-ASCII characters."""
import re
import sys

VBA_WORDS = """
and as attribute base binary boolean byref byte byval call case cbool cbyte ccur cdate cdbl cdec cint clng clnglng clngptr compare
const csng cstr currency cvar date decimal declare dim do double each else elseif empty end enum eqv erase error event exit explicit
false for friend function get global gosub goto if imp implements in integer is let lib like long longlong longptr loop lset me mod
new next not nothing null on option optional or paramarray preserve print private property public raiseevent redim rem resume return
rset select set single static step stop string sub text then to true type typeof until variant wend while with withevents xor object
abs array asc ascb ascw atn callbyname chr chrb chrw chr$ chrb$ chrw$ command cos createobject curdir cvdate cverr dateadd datediff
datepart dateserial datevalue day ddb dir doevents environ eof error$ exp fileattr filedatetime filelen filter fix format format$
formatcurrency formatdatetime formatnumber formatpercent freefile fv getallsettings getattr getobject getsetting hex hex$ hour iif
input inputbox instr instrb instrrev int ipmt irr isarray isdate isempty iserror ismissing isnull isnumeric isobject join lbound lcase
lcase$ left left$ leftb len lenb loc lof log ltrim ltrim$ mid mid$ midb minute mirr month monthname msgbox now nper npv oct oct$ partition
pmt ppmt pv qbcolor rate replace rgb right right$ rightb rnd round rtrim rtrim$ second seek sgn shell sin sln space space$ spc split
sqr str str$ strcomp strconv string$ strreverse switch syd tab tan time timer timeserial timevalue trim trim$ typename ubound ucase
ucase$ val vartype weekday weekdayname year err kill mkdir rmdir name open close write line put collection debug filecopy chdir
chdrive appactivate beep sendkeys randomize savesetting deletesetting choose
vbnewline vbcrlf vblf vbcr vbtab vbnullstring vbnullchar vbobjecterror vbtextcompare vbbinarycompare vbokonly vbokcancel vbyesno
vbyesnocancel vbok vbcancel vbyes vbno vbinformation vbexclamation vbcritical vbquestion vbdirectory vbunicode vbfromunicode
vbstring vblong vbinteger vbdouble vbdate vbboolean vbempty vbnull vbobject vbvariant vbarray vbsingle vbcurrency vbbyte vbdecimal
vbnormal vbhidden vbsystem vbreadonly vbarchive vbdefaultbutton1 vbdefaultbutton2 vbsunday vbmonday vbpropercase vbuppercase vblowercase
application activesheet activewindow activeworkbook activecell activechart thisworkbook worksheets sheets workbooks range cells rows
columns names selection charts worksheetfunction evaluate intersect union calculate
""".split()

VALUE_TYPES = set("boolean byte currency date decimal double integer long longlong longptr single string variant".split())
NO_CALL_START = set("""if elseif else end for next do loop while wend with select case dim redim set call exit goto on resume static
const private public option attribute debug let get put open close print input line write erase return stop rem""".split())


def load_office(path):
    consts, types = set(), set()
    for raw in open(path, encoding='utf-8-sig'):
        kind, _, name = raw.strip().partition('\t')
        if kind == 'C':
            consts.add(name.lower())
        elif kind == 'T':
            types.add(name.lower())
    return consts, types


def strip_comment_and_strings(line):
    """Returns (code with string contents removed, code with strings kept) for one physical line."""
    out, kept, in_str, i = [], [], False, 0
    while i < len(line):
        ch = line[i]
        if in_str:
            if ch == '"':
                if i + 1 < len(line) and line[i + 1] == '"':
                    kept.append('""')
                    i += 2
                    continue
                in_str = False
                out.append('"')
            kept.append(ch)
        else:
            if ch == "'":
                break
            if ch == '"':
                in_str = True
                out.append('"')
            else:
                out.append(ch)
            kept.append(ch)
        i += 1
    return ''.join(out), ''.join(kept)


def split_top(text, sep=','):
    parts, depth, cur = [], 0, []
    for ch in text:
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
        if ch == sep and depth == 0:
            parts.append(''.join(cur))
            cur = []
        else:
            cur.append(ch)
    parts.append(''.join(cur))
    return parts


DECL_PIECE = re.compile(r'^\s*(?:WithEvents\s+)?(\w+)(\s*\([^)]*\))?\s*(?:As\s+(?:New\s+)?([\w.]+))?', re.I)
PROC_RE = re.compile(r'^(?:(Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)\s*\((.*)\)\s*(?:As\s+([\w.]+))?\s*$', re.I)


def parse_decls(text, is_const=False):
    found = []
    for piece in split_top(text):
        piece = piece.strip()
        if not piece:
            continue
        if is_const:
            piece = piece.split('=')[0]
        m = DECL_PIECE.match(piece)
        if m:
            found.append((m.group(1), (m.group(3) or 'variant').lower()))
    return found


def parse_params(text):
    found = []
    for piece in split_top(text):
        piece = re.sub(r'^\s*(Optional\s+)?(ByVal\s+|ByRef\s+)?(ParamArray\s+)?', '', piece.strip(), flags=re.I)
        piece = piece.split('=')[0]
        m = DECL_PIECE.match(piece)
        if m and m.group(1):
            found.append((m.group(1), (m.group(3) or 'variant').lower()))
    return found


def logical_lines(path, problems):
    raw_lines = open(path, encoding='utf-8').read().split('\n')
    result, buf, buf_kept, start, conts = [], '', '', 0, 0
    for n, raw in enumerate(raw_lines, 1):
        if len(raw) > 1000:
            problems.append(f'{path}:{n}: line longer than 1000 characters')
        if any(ord(c) > 127 for c in raw):
            problems.append(f'{path}:{n}: non-ASCII character (VBA import is ANSI): {raw.strip()[:60]}')
        code, kept = strip_comment_and_strings(raw)
        if not buf:
            start = n
        if code.rstrip().endswith(' _'):
            buf += code.rstrip()[:-1] + ' '
            buf_kept += kept.rstrip()[:-1] + ' '
            conts += 1
            if conts > 24:
                problems.append(f'{path}:{n}: more than 24 line continuations')
            continue
        buf += code
        buf_kept += kept
        result.append((start, buf.strip(), buf_kept.strip()))
        buf, buf_kept, conts = '', '', 0
    return result


def analyze(paths, consts, types):
    problems = []
    modules = {}
    global_names = set()
    # pass 1: collect module-level and procedure names
    for path in paths:
        lines = logical_lines(path, problems)
        modules[path] = lines
        in_proc = False
        for _, code, _ in lines:
            if not code or code.lower().startswith('attribute '):
                continue
            pm = PROC_RE.match(code)
            if pm:
                global_names.add(pm.group(3).lower())
                in_proc = True
                continue
            if re.match(r'^End\s+(Sub|Function|Property)\b', code, re.I):
                in_proc = False
                continue
            if not in_proc:
                dm = re.match(r'^(?:(?:Public|Private)\s+)?Declare\s+(?:PtrSafe\s+)?(?:Function|Sub)\s+(\w+)', code, re.I)
                if dm:
                    global_names.add(dm.group(1).lower())
                    continue
                m = re.match(r'^(Public|Private|Dim|Global)\s+(Const\s+)?(.*)$', code, re.I)
                if m:
                    for name, _ in parse_decls(m.group(3), bool(m.group(2))):
                        global_names.add(name.lower())
                m = re.match(r'^Const\s+(.*)$', code, re.I)
                if m:
                    for name, _ in parse_decls(m.group(1), True):
                        global_names.add(name.lower())
    module_types = {}
    for path, lines in modules.items():
        in_proc = False
        for _, code, _ in lines:
            m = re.match(r'^(Private|Dim|Public|Global)\s+(?!Const)(?!Sub\b)(?!Function\b)(.*)$', code, re.I)
            if m and not PROC_RE.match(code) and not in_proc:
                for name, typ in parse_decls(m.group(2)):
                    module_types[name.lower()] = typ
            if PROC_RE.match(code):
                in_proc = True
            if re.match(r'^End\s+(Sub|Function|Property)\b', code, re.I):
                in_proc = False

    known_base = set(VBA_WORDS) | consts | types | global_names
    # pass 2: check each procedure
    for path, lines in modules.items():
        proc, local_types, stack = None, {}, []
        for n, code, kept in lines:
            if not code or code.lower().startswith('attribute ') or code.lower().startswith('option '):
                continue
            pm = PROC_RE.match(code)
            if pm:
                proc = pm.group(3)
                local_types = {}
                stack = []
                seen = set()
                for name, typ in parse_params(pm.group(4)):
                    if name.lower() in seen:
                        problems.append(f'{path}:{n}: duplicate parameter {name}')
                    seen.add(name.lower())
                    local_types[name.lower()] = typ
                    check_type(path, n, typ, types, problems)
                if pm.group(5):
                    local_types[proc.lower()] = pm.group(5).lower()
                    check_type(path, n, pm.group(5).lower(), types, problems)
                elif pm.group(2).lower() == 'function':
                    local_types[proc.lower()] = 'variant'
                continue
            if re.match(r'^End\s+(Sub|Function|Property)\b', code, re.I):
                if stack:
                    problems.append(f'{path}:{n}: unclosed blocks at end of {proc}: {stack}')
                proc = None
                continue
            if proc is None:
                continue
            # labels
            lm = re.match(r'^(\w+):\s*(.*)$', code)
            if lm and not lm.group(2).startswith('='):
                code = lm.group(2)
                kept = kept[kept.index(':') + 1:].strip()
                if not code:
                    continue
            low = code.lower()
            first = low.split()[0] if low.split() else ''
            # declarations inside the procedure
            dm = re.match(r'^(Dim|Static|ReDim(?:\s+Preserve)?|Const)\s+(.*)$', code, re.I)
            if dm:
                is_const = dm.group(1).lower() == 'const'
                body = dm.group(2)
                for name, typ in parse_decls(body, is_const):
                    if dm.group(1).lower().startswith('redim'):
                        if name.lower() not in local_types and name.lower() not in module_types:
                            problems.append(f'{path}:{n}: ReDim of undeclared {name}')
                        continue
                    if name.lower() in local_types:
                        problems.append(f'{path}:{n}: duplicate declaration of {name} in {proc}')
                    local_types[name.lower()] = typ
                    check_type(path, n, typ, types, problems)
                if is_const:
                    rhs = '='.join(body.split('=')[1:])
                    check_idents(path, n, rhs, known_base, local_types, problems)
                elif dm.group(1).lower().startswith('redim'):
                    check_idents(path, n, re.sub(r'^\s*\w+', '', body), known_base, local_types, problems)
                continue
            # blocks
            if re.match(r'^If\b.*\bThen\s*$', code, re.I):
                stack.append('If')
            elif re.match(r'^End\s+If\b', code, re.I):
                pop(stack, 'If', path, n, problems)
            elif re.match(r'^(For|Do|While|With)\b', code, re.I) and not re.match(r'^With\w', code):
                stack.append({'for': 'For', 'do': 'Do', 'while': 'While', 'with': 'With'}[first])
            elif re.match(r'^Select\s+Case\b', code, re.I):
                stack.append('Select')
            elif re.match(r'^Next\b', code, re.I):
                pop(stack, 'For', path, n, problems)
            elif re.match(r'^Loop\b', code, re.I):
                pop(stack, 'Do', path, n, problems)
            elif re.match(r'^Wend\b', code, re.I):
                pop(stack, 'While', path, n, problems)
            elif re.match(r'^End\s+With\b', code, re.I):
                pop(stack, 'With', path, n, problems)
            elif re.match(r'^End\s+Select\b', code, re.I):
                pop(stack, 'Select', path, n, problems)
            # call syntax: name(a, b) as a statement is a compile error
            if first not in NO_CALL_START and not has_top_level_equals(code):
                check_call_syntax(path, n, code, problems)
            # Set misuse
            sm = re.match(r'^Set\s+(\w+)\s*=', code, re.I)
            if sm:
                typ = local_types.get(sm.group(1).lower(), module_types.get(sm.group(1).lower()))
                if typ in VALUE_TYPES - {'variant'}:
                    problems.append(f'{path}:{n}: Set on non-object variable {sm.group(1)} ({typ})')
            am = re.match(r'^(\w+)\s*=', code)
            if am and first not in NO_CALL_START:
                typ = local_types.get(am.group(1).lower(), module_types.get(am.group(1).lower()))
                if typ and typ not in VALUE_TYPES and typ in types | {'object', 'collection'}:
                    problems.append(f'{path}:{n}: object variable {am.group(1)} ({typ}) assigned without Set')
            check_idents(path, n, code, known_base, local_types, problems)
    return problems


def check_type(path, n, typ, types, problems):
    if typ in VALUE_TYPES or typ in ('object', 'collection') or typ in types:
        return
    problems.append(f'{path}:{n}: unknown type {typ}')


def pop(stack, want, path, n, problems):
    if not stack:
        problems.append(f'{path}:{n}: closing {want} without an opening')
        return
    got = stack.pop()
    if got != want:
        problems.append(f'{path}:{n}: expected end of {got}, found end of {want}')


def has_top_level_equals(code):
    depth = 0
    for i, ch in enumerate(code):
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
        elif ch == '=' and depth == 0:
            prev = code[i - 1] if i else ''
            if prev not in ':<>':
                return True
    return False


def check_call_syntax(path, n, code, problems):
    code = re.sub(r'"[^"]*"', '""', code)
    m = re.match(r'^([\w.]+(?:\([^()]*\))*(?:\.\w+)*)\((.*)\)$', code)
    if not m or ' ' in m.group(1):
        return
    inner = m.group(2)
    if len(split_top(inner)) > 1:
        problems.append(f'{path}:{n}: call with parentheses and several arguments as a statement (Expected: =): {code[:80]}')


IDENT = re.compile(r'(?<![\w.$#&!])([A-Za-z_]\w*\$?)')


def check_idents(path, n, code, known_base, local_types, problems):
    text = re.sub(r'"[^"]*"', '""', code)
    text = re.sub(r'&H[0-9A-Fa-f]+&?', '0', text)
    text = re.sub(r'\b\d+(\.\d+)?([eE][+-]?\d+)?\b', '0', text)
    for m in IDENT.finditer(text):
        name = m.group(1)
        start, end = m.start(1), m.end(1)
        before = text[:start].rstrip()
        after = text[end:].lstrip()
        if before.endswith('.') or after.startswith(':='):
            continue
        prev_word = re.findall(r'(\w+)\s*$', before)
        if prev_word and prev_word[0].lower() in ('as', 'new', 'goto', 'resume', 'typeof'):
            continue
        key = name.lower()
        if key in known_base or key in local_types or key.rstrip('$') in known_base:
            continue
        problems.append(f'{path}:{n}: unknown identifier {name}')


if __name__ == '__main__':
    consts, types = load_office(sys.argv[1])
    issues = analyze(sys.argv[2:], consts, types)
    for issue in issues:
        print(issue)
    print(f'{len(issues)} issue(s)')
