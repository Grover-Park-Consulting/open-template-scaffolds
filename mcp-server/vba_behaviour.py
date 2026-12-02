"""Behaviour checks for VBA error handling: standards/error-handling.md, section 7.

The checks trace where an error goes, not what the code looks like. Each procedure is
compiled to a small list of operations and run abstractly: once with no fault, then once
per statement that can raise, with an unplanned error and with each planned error the
procedure names. Every path is followed through On Error, Resume, GoTo, Err.Raise,
branches and loops, and its outcome is judged:

  B1  no error disappears: an unplanned error ends in a raise to the caller, or (in code
      the error-handling step has written) in a handler
  B2  what leaves is the original: an error passed on keeps its number
  B3  a planned error is answered only at the statement its trap covers
  B4  a function a Data Macro calls never raises, and refuses the save on every fault
  B5  a transaction rolls back on every fault path, and no path ends with it open
  B6  no handler retries the failing statement unchanged (a bare Resume reachable after
      a fault)

Layout checks, for conventions that are not behaviour:

  L1  planned errors are named through DbErr members listed in known-errors.md
  L2  template code carries no error handling of its own (template mode only)
  L3  deliberate raises use named constants in the stated ranges
  L4  no GoSub, ever
  L5  rows are written by SQL, never by a DAO recordset's AddNew, Edit or Delete

Code the tracer cannot follow is reported (B0), never passed.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field, replace
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
KNOWN_ERRORS = ROOT / "standards" / "known-errors.md"

_PROC_START = re.compile(r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?"
                         r"(Function|Sub|Property\s+(?:Get|Let|Set))\s+(\w+)", re.I)
_PROC_END = re.compile(r"^\s*End\s+(Function|Sub|Property)\b", re.I)
_LABEL = re.compile(r"^([A-Za-z_]\w*):(?!=)\s*(.*)$")
_KEYWORDS = {"case", "else", "rem", "end", "if", "do", "loop", "for", "next", "with", "select"}
_MAX_STATES = 20000
UNPLANNED = "UNPLANNED"
OWN = "OWN"


def known_errors(path: Path = KNOWN_ERRORS) -> dict[str, int]:
    """Member name -> number, from the table in known-errors.md."""
    out = {}
    if path.is_file():
        for m in re.finditer(r"^\|\s*`(\w+)`\s*\|\s*(\d+)\s*\|", path.read_text(encoding="utf-8"), re.M):
            out[m.group(1)] = int(m.group(2))
    return out


# ---------------------------------------------------------------- reading the code

def _strip_comment(line: str) -> str:
    out, in_str = [], False
    for ch in line:
        if ch == '"':
            in_str = not in_str
        elif ch == "'" and not in_str:
            break
        out.append(ch)
    text = "".join(out).rstrip()
    return "" if re.match(r"^\s*Rem\b", text, re.I) else text


def _split_colons(text: str) -> list[str]:
    parts, cur, in_str, i = [], [], False, 0
    while i < len(text):
        ch = text[i]
        if ch == '"':
            in_str = not in_str
        if ch == ":" and not in_str and not text[i + 1:i + 2] == "=":
            parts.append("".join(cur).strip())
            cur = []
        else:
            cur.append(ch)
        i += 1
    parts.append("".join(cur).strip())
    return [p for p in parts if p]


def logical_lines(code: str) -> list[tuple[int, str]]:
    """(source line number, text): continuations joined, comments and line numbers removed."""
    out, buf, start = [], "", 0
    for n, raw in enumerate(code.splitlines(), 1):
        line = _strip_comment(raw)
        if not buf:
            start = n
        if line.endswith(" _"):
            buf += line[:-2] + " "
            continue
        buf += line
        text = re.sub(r"^\s*\d+\s+", "", buf).strip()
        buf = ""
        if text:
            out.append((start, text))
    return out


def procedures(code: str) -> list[tuple[str, str, list[tuple[int, str]]]]:
    """(kind, name, logical lines of the body) for every complete procedure in the code."""
    procs, cur = [], None
    for n, text in logical_lines(code):
        m = _PROC_START.match(text)
        if m:
            # a new declaration abandons any procedure a snippet left unfinished
            cur = (m.group(1).split()[0].lower(), m.group(2), [])
            continue
        if cur is not None and _PROC_END.match(text):
            procs.append(cur)
            cur = None
            continue
        if cur is not None:
            cur[2].append((n, text))
    return procs


# ---------------------------------------------------------------- compiling to operations

@dataclass
class Op:
    kind: str            # stmt label onerr resume goto raise branch jump case loop trans assign exit end gosub
    line: int
    text: str = ""
    a: object = None     # kind-specific
    b: object = None
    raises: bool = False


class Unsupported(Exception):
    pass


class Compiler:
    def __init__(self, fname: str):
        self.fname = fname
        self.ops: list[Op] = []
        self.labels: dict[str, int] = {}
        self.stack: list[dict] = []
        self.fixups: list[tuple[int, str]] = []   # (op index, label name) for goto-like ops

    def emit(self, op: Op) -> int:
        self.ops.append(op)
        return len(self.ops) - 1

    def new_mark(self) -> dict:
        return {"targets": []}

    def compile(self, lines):
        for n, text in lines:
            m = _LABEL.match(text)
            if m and m.group(1).lower() not in _KEYWORDS:
                self.labels[m.group(1).lower()] = len(self.ops)
                self.emit(Op("label", n, m.group(1)))
                text = m.group(2).strip()
                if not text:
                    continue
            if re.match(r"^If\b.*\bThen\s+\S", text, re.I) and not re.match(r"^If\b.*\bThen\s*$", text, re.I):
                self.single_if(n, text)
                continue
            for part in _split_colons(text):
                self.statement(n, part)
        if self.stack:
            raise Unsupported(f"unclosed block '{self.stack[-1]['kind']}'")
        self.emit(Op("end", 0))
        for idx, name in self.fixups:
            if name.lower() not in self.labels:
                raise Unsupported(f"jump to unknown label '{name}'")
            self.ops[idx].a = self.labels[name.lower()]
        return self.ops

    def single_if(self, n, text):
        m = re.match(r"^If\s+(.*?)\s+Then\s+(.*)$", text, re.I)
        cond, rest = m.group(1), m.group(2)
        parts = re.split(r"\s+Else\s+", rest, maxsplit=1, flags=re.I)
        br = self.emit(Op("branch", n, cond, a=cond, raises=_cond_can_raise(cond)))
        for p in _split_colons(parts[0]):
            self.statement(n, p)
        if len(parts) > 1:
            j = self.emit(Op("jump", n))
            self.ops[br].b = len(self.ops)
            for p in _split_colons(parts[1]):
                self.statement(n, p)
            self.ops[j].a = len(self.ops)
        else:
            self.ops[br].b = len(self.ops)

    def _close_branch(self, blk):
        if blk.get("pending") is not None:
            self.ops[blk["pending"]].b = len(self.ops)
            blk["pending"] = None

    def statement(self, n, t):
        low = t.lower()
        # blocks
        m = re.match(r"^if\s+(.*)\s+then$", t, re.I)
        if m:
            br = self.emit(Op("branch", n, t, a=m.group(1), raises=_cond_can_raise(m.group(1))))
            self.stack.append({"kind": "if", "pending": br, "ends": []})
            return
        m = re.match(r"^elseif\s+(.*)\s+then$", t, re.I)
        if m:
            blk = self._top("if")
            blk["ends"].append(self.emit(Op("jump", n)))
            self._close_branch(blk)
            blk["pending"] = self.emit(Op("branch", n, t, a=m.group(1),
                                          raises=_cond_can_raise(m.group(1))))
            return
        if low == "else":
            blk = self._top("if")
            blk["ends"].append(self.emit(Op("jump", n)))
            self._close_branch(blk)
            return
        if low in ("end if", "endif"):
            blk = self.stack.pop()
            if blk["kind"] != "if":
                raise Unsupported("End If without If")
            self._close_branch(blk)
            for j in blk["ends"]:
                self.ops[j].a = len(self.ops)
            return
        m = re.match(r"^select\s+case\s+(.*)$", t, re.I)
        if m:
            self.stack.append({"kind": "select", "sel": m.group(1).strip(), "pending": None, "ends": []})
            return
        m = re.match(r"^case\s+(.*)$", t, re.I)
        if m:
            blk = self._top("select")
            if blk["pending"] is not None or blk.get("started"):
                blk["ends"].append(self.emit(Op("jump", n)))
            self._close_branch(blk)
            blk["started"] = True
            items = [x.strip() for x in m.group(1).split(",")]
            blk["pending"] = self.emit(Op("case", n, t, a=blk["sel"], b=None))
            self.ops[blk["pending"]].text = "|".join(items)
            return
        if low == "end select":
            blk = self.stack.pop()
            if blk["kind"] != "select":
                raise Unsupported("End Select without Select Case")
            self._close_branch(blk)
            for j in blk["ends"]:
                self.ops[j].a = len(self.ops)
            return
        m = re.match(r"^(do|while|for)\b(.*)$", t, re.I)
        if m:
            head = self.emit(Op("loop", n, t, raises=m.group(1).lower() == "for"))
            self.stack.append({"kind": "loop", "head": head, "exits": []})
            return
        if re.match(r"^(loop|wend|next)\b", low):
            blk = self.stack.pop()
            if blk["kind"] != "loop":
                raise Unsupported(f"'{t}' closes no loop")
            self.emit(Op("jump", n, a=blk["head"]))
            self.ops[blk["head"]].a = len(self.ops)
            for e in blk["exits"]:
                self.ops[e].a = len(self.ops)
            return
        if re.match(r"^exit\s+(do|for)$", low):
            for blk in reversed(self.stack):
                if blk["kind"] == "loop":
                    blk["exits"].append(self.emit(Op("jump", n)))
                    return
            raise Unsupported("Exit Do/For outside a loop")
        if low.startswith("with "):
            self.emit(Op("stmt", n, t, raises=True))
            return
        if low == "end with":
            return
        # control
        if re.match(r"^gosub\b", low):
            self.emit(Op("gosub", n, t))
            return
        m = re.match(r"^on\s+error\s+(goto\s+0|resume\s+next|goto\s+(\w+))$", t, re.I)
        if m:
            if m.group(2) and m.group(2) != "0":
                i = self.emit(Op("onerr", n, t, b="goto"))
                self.fixups.append((i, m.group(2)))
                self.ops[i].text = m.group(2)
            else:
                self.emit(Op("onerr", n, t, b="resume_next" if "resume" in low else "goto0"))
            return
        m = re.match(r"^resume(?:\s+(next|\w+))?$", t, re.I)
        if m:
            arg = (m.group(1) or "").lower()
            if arg in ("", "0"):
                self.emit(Op("resume", n, t, b="bare"))
            elif arg == "next":
                self.emit(Op("resume", n, t, b="next"))
            else:
                i = self.emit(Op("resume", n, t, b="label"))
                self.fixups.append((i, m.group(1)))
            return
        m = re.match(r"^goto\s+(\w+)$", t, re.I)
        if m:
            i = self.emit(Op("goto", n, t))
            self.fixups.append((i, m.group(1)))
            return
        if re.match(r"^exit\s+(sub|function|property)$", low) or low == "end":
            self.emit(Op("exit", n, t))
            return
        m = re.match(r"^err\.raise\s+(.*)$", t, re.I)
        if m:
            self.emit(Op("raise", n, t, a=m.group(1)))
            return
        if low == "err.clear":
            self.emit(Op("errclear", n, t))
            return
        if re.search(r"\.begintrans\b", low):
            self.emit(Op("trans", n, t, a="begin", raises=True))
            return
        if re.search(r"\.committrans\b", low):
            self.emit(Op("trans", n, t, a="commit", raises=True))
            return
        if re.search(r"\.rollback\b", low):
            self.emit(Op("trans", n, t, a="rollback", raises=False))
            return
        if re.match(r"^(dim|const|static|private\s+const|public\s+const)\b", low):
            return
        m = re.match(r"^(?:let\s+)?(\w+)\s*=\s*(.*)$", t, re.I)
        if m:
            var, rhs = m.group(1), m.group(2).strip()
            self.emit(Op("assign", n, t, a=var, b=rhs, raises=_rhs_can_raise(rhs)))
            return
        if re.match(r"^set\s+\w+\s*=\s*nothing$", low):
            return
        self.emit(Op("stmt", n, t, raises=True))

    def _top(self, kind):
        if not self.stack or self.stack[-1]["kind"] != kind:
            raise Unsupported(f"'{kind}' block expected")
        return self.stack[-1]


def _cond_can_raise(cond: str) -> bool:
    """A condition that calls something or reads a property can raise."""
    return bool(re.search(r"[(!]|\.\w", re.sub(r"(?i)\berr\.number\b|\bDbErr\.\w+", "", cond)))


def _rhs_can_raise(rhs: str) -> bool:
    if re.match(r"^err\.(number|source|description)$|^err$", rhs, re.I):
        return False
    if re.match(r'^"[^"]*"$', rhs) or re.match(r"^-?\d+(\.\d+)?$", rhs):
        return False
    if re.match(r"^(true|false|\w+)$", rhs, re.I):
        return False
    return True


# ---------------------------------------------------------------- tracing

@dataclass(frozen=True)
class State:
    pc: int = 0
    mode: str = "goto0"
    target: int = -1
    in_handler: bool = False
    err: str | None = None
    fault_pc: int = -1
    faulted: bool = False
    handled: bool = False         # a handler label named errHandler was reached
    answered: bool = False        # a planned case matched the error
    in_trans: bool = False
    ret: str = "unset"            # unset | empty | nonempty | unknown
    vars: tuple = ()              # (name, value) pairs: captured errors and string kinds


def _get(state, name):
    for k, v in state.vars:
        if k == name.lower():
            return v
    return None


def _set(state, name, value):
    vs = tuple((k, v) for k, v in state.vars if k != name.lower()) + ((name.lower(), value),)
    return replace(state, vars=vs)


class Tracer:
    def __init__(self, fname, ops, kind, members, consts, is_dm, output_mode):
        self.fname, self.ops, self.kind = fname, ops, kind
        self.members, self.consts = members, consts
        self.is_dm, self.output_mode = is_dm, output_mode
        self.findings: set[tuple[str, str]] = set()
        self.cleanup = self._cleanup_region()
        self.prev_raising = {}
        last = -1
        for i, op in enumerate(ops):
            self.prev_raising[i] = last
            if op.raises:
                last = i

    def _cleanup_region(self):
        region, inside = set(), False
        for i, op in enumerate(self.ops):
            if op.kind == "label":
                inside = op.text.lower() == "cleanup"
            elif op.kind in ("exit", "end"):
                inside = False
            elif inside:
                region.add(i)
        return region

    def find(self, code, msg):
        self.findings.add((code, msg))

    def token_of(self, item: str):
        item = item.strip()
        if item == "0":
            return None
        m = re.match(r"^DbErr\.(\w+)$", item, re.I)
        if m:
            return "DbErr." + m.group(1)
        if re.match(r"^\d+$", item):
            for name, num in self.members.items():
                if num == int(item):
                    return "DbErr." + name
            return "#" + item
        if item.lower() in self.consts:
            num = self.consts[item.lower()]
            for name, n2 in self.members.items():
                if n2 == num:
                    return "DbErr." + name
            return "#" + str(num)
        return "?" + item

    def planned_tokens(self):
        toks = set()
        for op in self.ops:
            if op.kind == "case":
                for it in op.text.split("|"):
                    if it.lower() != "else":
                        t = self.token_of(it)
                        if t and not t.startswith("?"):
                            toks.add(t)
        return toks

    def value_of(self, state, expr):
        """The error token an expression holds, or '?' when it cannot be told."""
        e = expr.strip()
        if re.match(r"^err(\.number)?$", e, re.I):
            return state.err
        v = _get(state, e)
        if isinstance(v, tuple) and v[0] == "err":
            return v[1]
        return "?"

    def cond(self, state, c):
        c = c.strip()
        m = re.match(r"^(.+?)\s*(=|<>)\s*(.+)$", c)
        if m:
            left, opr, right = m.group(1), m.group(2), m.group(3)
            lv = self.value_of(state, left)
            if lv != "?":
                rv = self.token_of(right)
                if rv is not None and rv.startswith("?"):
                    return None
                eq = (lv == rv)
                return eq if opr == "=" else not eq
            sv = _get(state, left)
            if right.strip() == '""' and sv in ("empty", "nonempty"):
                eq = sv == "empty"
                return eq if opr == "=" else not eq
            if left.strip().lower() in ("booinTrans".lower(),) and right.strip().lower() in ("true", "false"):
                return state.in_trans == (right.strip().lower() == "true") if opr == "=" else \
                    state.in_trans != (right.strip().lower() == "true")
            return None
        if c.lower() == "booinTrans".lower():
            return state.in_trans
        m = re.match(r"^not\s+(\w+)$", c, re.I)
        if m and m.group(1).lower() == "booinTrans".lower():
            return not state.in_trans
        return None

    def dispatch(self, state, token, at):
        """An error at op `at`: where does VBA send it?"""
        if state.in_handler or state.mode == "goto0":
            return ("raise", token, state)
        if state.mode == "resume_next":
            return ("go", replace(state, pc=at + 1, err=token, fault_pc=at))
        lab = self.ops[state.target]
        st = replace(state, pc=state.target, in_handler=True, err=token, fault_pc=at,
                     handled=state.handled or lab.text.lower() == "errhandler")
        return ("go", st)

    def run(self, inject_at=None, token=None):
        outcomes, seen = [], set()
        todo = [State()]
        while todo:
            st = todo.pop()
            if st in seen:
                continue
            seen.add(st)
            if len(seen) > _MAX_STATES:
                self.find("B0", "too many paths to trace")
                return outcomes
            op = self.ops[st.pc]
            if inject_at is not None and st.pc == inject_at and not st.faulted:
                res = self.dispatch(replace(st, faulted=True), token, st.pc)
                if res[0] == "raise":
                    outcomes.append(res)
                else:
                    todo.append(res[1])
                continue
            nxt = replace(st, pc=st.pc + 1)
            k = op.kind
            if k in ("label", "stmt", "loop") and k != "loop":
                todo.append(nxt)
            elif k == "loop":
                todo.append(nxt)
                todo.append(replace(st, pc=op.a))
            elif k == "end" or k == "exit":
                outcomes.append(("return", None, st))
            elif k == "gosub":
                todo.append(nxt)
            elif k == "onerr":
                if op.b == "goto":
                    todo.append(replace(nxt, mode="goto", target=op.a, err=None))
                else:
                    todo.append(replace(nxt, mode=op.b, err=None))
            elif k == "errclear":
                todo.append(replace(nxt, err=None))
            elif k == "resume":
                if not st.in_handler:
                    self.find("B0", f"line {op.line}: Resume outside a handler")
                    continue
                if op.b == "label":
                    todo.append(replace(st, pc=op.a, in_handler=False, err=None))
                elif op.b == "next":
                    todo.append(replace(st, pc=st.fault_pc + 1, in_handler=False, err=None))
                else:
                    self.find("B6", f"line {op.line}: a bare Resume retries the failing statement "
                                    "unchanged; it loops if the statement fails again")
                    continue
            elif k in ("goto", "jump"):
                todo.append(replace(st, pc=op.a))
            elif k == "branch":
                v = self.cond(st, op.a)
                if v is None or v:
                    todo.append(nxt)
                if v is None or not v:
                    todo.append(replace(st, pc=op.b))
            elif k == "case":
                items = op.text.split("|")
                sel_val = self.value_of(st, op.a)
                if any(i.lower() == "else" for i in items):
                    todo.append(nxt)
                    continue
                if sel_val == "?":
                    todo.append(nxt)
                    todo.append(replace(st, pc=op.b))
                    continue
                toks = [self.token_of(i) for i in items]
                if sel_val in toks:
                    if sel_val is not None:
                        self.check_b3(st, op)
                        nxt = replace(nxt, answered=True)
                    todo.append(nxt)
                else:
                    todo.append(replace(st, pc=op.b))
            elif k == "trans":
                if op.a == "begin":
                    todo.append(replace(nxt, in_trans=True))
                else:
                    todo.append(replace(nxt, in_trans=False))
            elif k == "assign":
                todo.append(self.assign(nxt, op))
            elif k == "raise":
                first = op.a.split(",")[0].strip()
                tok = self.value_of(st, first)
                if tok == "?":
                    # a literal engine number is a different error; a vbObjectError constant is our own
                    tok = "#" + first if re.match(r"^\d+$", first) else OWN
                # a deliberate raise is this path's one fault: nothing after it is injected
                res = self.dispatch(replace(st, faulted=True), tok, st.pc)
                if res[0] == "raise":
                    outcomes.append(res)
                else:
                    todo.append(res[1])
            else:
                todo.append(nxt)
        return outcomes

    def assign(self, st, op):
        var, rhs = op.a, op.b
        if re.match(r"^err(\.number)?$", rhs, re.I):
            # a capture: remember the error, the statement that raised it, and where it was read
            return _set(st, var, ("err", st.err, st.fault_pc, st.pc - 1))
        kind = "unknown"
        if rhs == '""':
            kind = "empty"
        elif re.search(r'"[^"]+"', rhs):
            kind = "nonempty"
        elif re.match(r"^[A-Za-z_]\w*$", rhs):
            src = _get(st, rhs)
            # an unassigned String is "" in VBA
            kind = src if src in ("empty", "nonempty") else ("empty" if src is None else "unknown")
        if var.lower() == self.fname.lower():
            return replace(st, ret=kind)
        if not self.is_dm:
            return st          # string contents matter only to a function a Data Macro calls
        return _set(st, var, kind)

    def check_b3(self, st, case_op):
        sel = case_op.a.strip()
        v = _get(st, sel)
        if not (isinstance(v, tuple) and v[0] == "err"):
            self.find("B3", f"line {case_op.line}: a planned case answers an error raised anywhere in "
                            "the procedure, not at one statement")
            return
        fault_pc, idx = v[2], v[3]
        if fault_pc != self.prev_raising.get(idx, -2):
            line = self.ops[fault_pc].line if fault_pc >= 0 else "?"
            self.find("B3", f"line {case_op.line}: the planned case answers an error raised at line "
                            f"{line}, not at the statement its trap covers")

    def judge(self):
        tokens = [UNPLANNED] + sorted(self.planned_tokens())
        # the run with no fault
        for kind, tok, st in self.run():
            if kind == "raise" and self.is_dm:
                self.find("B4", "a path raises an error out of a function a Data Macro calls")
            if st.in_trans:
                self.find("B5", "a path ends with the transaction still open")
        for i, op in enumerate(self.ops):
            if not op.raises or i in self.cleanup:
                continue
            for tok in tokens:
                for kind, out_tok, st in self.run(i, tok):
                    if not st.faulted:
                        continue      # the statement was never reached on this path
                    where = f"line {op.line}"
                    if st.in_trans:
                        self.find("B5", f"{where}: an error leaves the transaction open "
                                        "(no rollback on that path)")
                    if self.is_dm:
                        if kind == "raise":
                            self.find("B4", f"{where}: an error raises out of a function a Data "
                                            "Macro calls; it must return a value instead, never raise")
                        elif st.ret != "nonempty":
                            self.find("B4", f"{where}: after an error the function returns an "
                                            "empty refusal, so the save would go through")
                        continue
                    if kind == "return":
                        if st.answered:
                            continue
                        if self.output_mode and st.handled:
                            continue
                        self.find("B1", f"{where}: an error nobody planned for there disappears; "
                                        "the procedure carries on as if nothing happened")
                    elif kind == "raise" and out_tok not in (tok, OWN):
                        self.find("B2", f"{where}: the error passed on is not the one raised")
        return self.findings

    def _answered(self, i, tok):
        """True when the statement at op i has a trap whose planned case names tok."""
        j = i + 1
        while j < len(self.ops) and self.ops[j].kind == "assign" and \
                re.match(r"^err(\.number|\.source|\.description)?$", str(self.ops[j].b), re.I):
            j += 1
        while j < len(self.ops) and self.ops[j].kind in ("onerr", "label"):
            j += 1
        if j < len(self.ops) and self.ops[j].kind == "case":
            k = j
            while k < len(self.ops):
                op = self.ops[k]
                if op.kind == "case" and tok in [self.token_of(x) for x in op.text.split("|")]:
                    return True
                if op.kind != "case" and op.kind not in ("jump", "assign", "stmt", "label", "raise"):
                    break
                k += 1
        return False


# ---------------------------------------------------------------- layout checks

def layout_findings(code: str, members: dict[str, int], template_mode: bool) -> list[tuple[str, str]]:
    out = []
    for n, text in logical_lines(code):
        low = text.lower()
        if re.search(r"\bgosub\b", low):
            out.append(("L4", f"line {n}: GoSub is never used"))
        # A recordset write: .AddNew / .Edit / .Delete called with no arguments. A collection's
        # Delete takes a name (TableDefs.Delete "x"), so it is not caught.
        m = re.search(r"\.(addnew|edit|delete)\s*(?:$|:|'|\(\s*\))", low)
        if m:
            out.append(("L5", f"line {n}: rows are written by SQL, never by a recordset's "
                              f".{m.group(1).capitalize()} (query-style.md section 1)"))
        if template_mode:
            if re.match(r"^errhandler:", low):
                out.append(("L2", f"line {n}: template code carries no error handler; the "
                                  "error-handling step adds it"))
            if re.search(r"\blogerror\s*\(", low):
                out.append(("L2", f"line {n}: template code calls no logger; the logging step adds it"))
            if re.search(r"\bmsgbox\b.*\berr\.", low):
                out.append(("L2", f"line {n}: template code shows no error message; the "
                                  "error-handling step adds it"))
        m = re.match(r"^case\s+(.*)$", text, re.I)
        if m:
            for item in [x.strip() for x in m.group(1).split(",")]:
                dm = re.match(r"^DbErr\.(\w+)$", item, re.I)
                if dm and dm.group(1) not in members:
                    out.append(("L1", f"line {n}: DbErr.{dm.group(1)} is not in known-errors.md"))
        m = re.search(r"err\.raise\s+vbobjecterror\s*\+\s*\d+", low)
        if m:
            out.append(("L3", f"line {n}: raise through a named constant, not a number"))
        m = re.match(r"^(?:private\s+|public\s+)?const\s+(\w+)\s+as\s+long\s*=\s*vbobjecterror\s*\+\s*(\d+)",
                     low)
        if m:
            k = int(m.group(2))
            if not (513 <= k <= 999 or 1000 <= k <= 1999):
                out.append(("L3", f"line {n}: {m.group(1)} is outside the stop (513-999) and "
                                  "refusal (1000-1999) ranges"))
    return out


def _engine_case_numbers(code: str, consts: dict[str, int]) -> list[tuple[str, str]]:
    """L1: a planned case names an engine error by bare number or by its own constant."""
    out, sel_err = [], False
    for n, text in logical_lines(code):
        m = re.match(r"^select\s+case\s+(\w+(?:\.number)?)$", text, re.I)
        if m:
            sel_err = bool(re.match(r"^(err(\.number)?|lngerr\w*)$", m.group(1), re.I))
            continue
        if re.match(r"^end\s+select$", text, re.I):
            sel_err = False
            continue
        m = re.match(r"^case\s+(.*)$", text, re.I)
        if m and sel_err:
            for item in [x.strip() for x in m.group(1).split(",")]:
                if item.lower() in ("else", "0") or re.match(r"^DbErr\.", item, re.I):
                    continue
                if re.match(r"^\d+$", item) or (item.lower() in consts and consts[item.lower()] < 65536):
                    out.append(("L1", f"line {n}: name the error through DbErr, not '{item}'"))
    return out


def _consts(code: str) -> dict[str, int]:
    out = {}
    for _, text in logical_lines(code):
        m = re.match(r"^(?:private\s+|public\s+)?const\s+(\w+)\s+as\s+long\s*=\s*(\d+)$", text, re.I)
        if m:
            out[m.group(1).lower()] = int(m.group(2))
    return out


# ---------------------------------------------------------------- entry points

def check_code(code: str, *, template_mode: bool, data_macro_functions=(),
               members: dict[str, int] | None = None) -> list[str]:
    """Every finding for one body of VBA, as 'CODE: Procedure: message' strings."""
    members = known_errors() if members is None else members
    consts = _consts(code)
    dm = {f.lower() for f in data_macro_functions}
    found = [f"{c}: {m}" for c, m in layout_findings(code, members, template_mode)]
    found += [f"{c}: {m}" for c, m in _engine_case_numbers(code, consts)]
    for kind, name, lines in procedures(code):
        try:
            ops = Compiler(name).compile(lines)
        except Unsupported as exc:
            found.append(f"B0: {name}: cannot trace ({exc})")
            continue
        tr = Tracer(name, ops, kind, members, consts, name.lower() in dm, not template_mode)
        for code_, msg in sorted(tr.judge()):
            found.append(f"{code_}: {name}: {msg}")
    return found


_XML_BLOCK = re.compile(r"^```xml[^\n]*\n(.*?)^```", re.M | re.S | re.I)
_VBA_BLOCK = re.compile(r"^```vba[^\n]*\n(.*?)^```", re.M | re.S | re.I)


def data_macro_functions(text: str, function_names) -> set[str]:
    """The VBA functions a template's Data Macro documents call: named in an xml block, or in a
    VBA string that builds a Data Macro document."""
    xml = "\n".join(_XML_BLOCK.findall(text))
    # only strings that are pieces of a macro document, not messages that mention a name
    strings = " ".join(s for s in re.findall(r'"([^"\n]*)"', "\n".join(_VBA_BLOCK.findall(text)))
                       if "<" in s or "Argument" in s)
    return {f for f in function_names
            if re.search(r"\b" + re.escape(f) + r"\s*\(", xml + "\n" + strings)}


def check_template_text(text: str, declared_dm=()) -> list[str]:
    """The EH checks over every vba block in a template's master and steps (template mode).
    `declared_dm`: functions the template's front matter says a Data Macro calls."""
    code = "\n".join(_VBA_BLOCK.findall(text))
    names = [p[1] for p in procedures(code) if p[0] == "function"]
    dm = data_macro_functions(text, names) | set(declared_dm)
    return check_code(code, template_mode=True, data_macro_functions=dm)
