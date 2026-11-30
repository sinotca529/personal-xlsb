"""VBA の予約された名前を、変数・定数・引数の名前に使っていないか調べる。

VBA では予約された名前 (例: LenB) を引数名などに使うと、Excel では宣言の行が構文エラーに
なる。大文字・小文字は区別されないので lenB も同じ。LibreOffice の Basic はこれを受け付けて
しまうため、LibreOffice 上のテストでは見つからない。そこでソースを読んで静的に調べる。

名前の一覧は MS-VBAL 3.3.5.2 (Reserved Identifiers and IDENTIFIER) の reserved-name と
special-form から主なものを取った。仕様の一覧の全文とは突き合わせていない。
"""

import pathlib
import re

RESERVED_NAMES = {n.lower() for n in """
    Abs CBool CByte CCur CDate CDbl CDec CInt CLng CLngLng CLngPtr CSng CStr CVar CVErr
    Date Debug DoEvents Fix Int Len LenB Me PSet Scale Sgn String
    Array Circle Input InputB LBound UBound
""".split()}

_DECL_HEAD = re.compile(r"^\s*(?:(?:Public|Private|Friend|Global)\s+)?(?:Dim|Const|Static|ReDim(?:\s+Preserve)?)\s+(.*)$",
                        re.IGNORECASE)
_PROC = re.compile(r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+\w+\s*\((.*)\)",
                   re.IGNORECASE)
_PARAM_MODIFIERS = {"optional", "byval", "byref", "paramarray"}


def _strip_comment(line):
    """' から後ろのコメントを取り除く (文字列の中の ' は残す)。"""
    in_str = False
    for i, ch in enumerate(line):
        if ch == '"':
            in_str = not in_str
        elif ch == "'" and not in_str:
            return line[:i]
    return line


def _logical_lines(text):
    """行の継続 ( _) をつないだ論理行を (先頭の行番号, 中身) で返す。"""
    start, buf = None, ""
    for n, raw in enumerate(text.replace("\r\n", "\n").split("\n"), 1):
        line = _strip_comment(raw).rstrip()
        if start is None:
            start = n
        if line.endswith(" _"):
            buf += line[:-2] + " "
            continue
        yield start, buf + line
        start, buf = None, ""


def _split_top_level(s):
    """括弧の外の , で分ける (配列の次元 (1 To 3, 1 To 4) の中の , では分けない)。"""
    parts, depth, cur = [], 0, ""
    for ch in s:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch == "," and depth == 0:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    parts.append(cur)
    return parts


def _first_name(part, skip=()):
    for tok in re.findall(r"[A-Za-z_]\w*", part):
        if tok.lower() not in skip:
            return tok
    return None


def declared_names(text):
    """(行番号, 名前) を、変数・定数・引数の宣言から集める。"""
    for n, line in _logical_lines(text):
        for stmt in line.split(":"):  # 1 行に : で並べた文
            m = _DECL_HEAD.match(stmt)
            if m:
                for part in _split_top_level(m.group(1)):
                    name = _first_name(part, skip={"withevents", "new"})
                    if name:
                        yield n, name
            m = _PROC.match(stmt)
            if m:
                for part in _split_top_level(m.group(1)):
                    name = _first_name(part, skip=_PARAM_MODIFIERS)
                    if name:
                        yield n, name


def find_reserved(paths):
    """予約された名前を宣言に使っている箇所を (ファイル, 行番号, 名前) で返す。"""
    found = []
    for path in paths:
        path = pathlib.Path(path)
        raw = path.read_bytes()
        try:
            text = raw.decode("utf-8")
        except UnicodeDecodeError:
            text = raw.decode("cp932")
        for n, name in declared_names(text):
            if name.lower() in RESERVED_NAMES:
                found.append((path, n, name))
    return found
