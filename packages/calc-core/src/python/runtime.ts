/**
 * Python runtime embedded into every exported script. Standard library only,
 * Python 3.9 compatible. Excel semantics for the supported functions; anything
 * else raises Unsupported so it can never return a wrong number silently.
 * (Kept free of backticks and dollar-brace sequences: it lives in a String.raw.)
 */
export const PY_RUNTIME = String.raw`
import math
import json
import sys
import datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP, ROUND_DOWN, InvalidOperation


class XlErr(Exception):
    """An Excel error raised during evaluation (propagates like Excel errors)."""
    def __init__(self, code):
        Exception.__init__(self, code)
        self.code = code


class ErrVal(object):
    """An Excel error stored as a cell value."""
    __slots__ = ("code",)

    def __init__(self, code):
        self.code = code

    def __eq__(self, other):
        return isinstance(other, ErrVal) and other.code == self.code

    def __hash__(self):
        return hash(self.code)

    def __repr__(self):
        return self.code


class Unsupported(Exception):
    """Raised when a formula uses something this export cannot reproduce exactly."""
    pass


class _Missing(object):
    def __repr__(self):
        return "MISSING"


MISSING = _Missing()


class Range(object):
    """A rectangular block of values. Whole-column/row references are stored only
    up to the last used row/column; the remaining cells are empty (None) and are
    accounted for through nrows/ncols and extra_empty."""
    __slots__ = ("rows", "_nr", "_nc")

    def __init__(self, rows, nrows=None, ncols=None):
        self.rows = rows
        self._nr = len(rows) if nrows is None else nrows
        self._nc = (len(rows[0]) if rows else 0) if ncols is None else ncols

    @property
    def nrows(self):
        return self._nr

    @property
    def ncols(self):
        return self._nc

    @property
    def stored_rows(self):
        return len(self.rows)

    @property
    def extra_empty(self):
        stored = sum(len(r) for r in self.rows)
        return self._nr * self._nc - stored

    def get(self, i, j):
        if i < len(self.rows):
            row = self.rows[i]
            if j < len(row):
                return row[j]
        return None

    def flat(self):
        for row in self.rows:
            for v in row:
                yield v


def unsupported(what):
    raise Unsupported(what)


def errv(code):
    raise XlErr(code)


# ---------------------------------------------------------------- workbook state
INPUTS = {}
FORMULAS = {}
_MEMO = {}
_UNSUP = {}
_INPROGRESS = set()
_PROV = {}
_RNG = {}


_CUTVAL = {}


def ref(s, r, c):
    k = (s, r, c)
    if k in _CUTVAL:
        return _CUTVAL[k]
    if k in FORMULAS:
        return _compute(k)
    return INPUTS.get(k)


def rng(s, r1, c1, r2, c2, nr=None, nc=None):
    key = (s, r1, c1, r2, c2, nr, nc)
    hit = _RNG.get(key)
    if hit is not None:
        return hit
    rows = []
    for r in range(r1, r2 + 1):
        rows.append([ref(s, r, c) for c in range(c1, c2 + 1)])
    out = Range(rows, nr, nc)
    _RNG[key] = out
    return out


def _run_formula(k):
    """Evaluate a formula body, normalising the result like Excel stores it."""
    try:
        v = FORMULAS[k]()
        if isinstance(v, Range):
            if v.nrows == 1 and v.ncols == 1:
                v = v.rows[0][0]
            else:
                raise Unsupported("formula returns an array (dynamic/legacy array formula)")
        if v is None or v is MISSING:
            v = 0.0
        elif type(v) is int:
            v = float(v)
        elif type(v) is float and (math.isnan(v) or math.isinf(v)):
            v = ErrVal("#NUM!")
    except XlErr as e:
        v = ErrVal(e.code)
    except ZeroDivisionError:
        v = ErrVal("#DIV/0!")
    except OverflowError:
        v = ErrVal("#NUM!")
    except Unsupported:
        raise
    except (TypeError, ValueError, IndexError, KeyError, AttributeError, RecursionError) as e:
        # Never guess: anything unexpected is reported, not turned into a number.
        raise Unsupported("runtime could not evaluate this formula (" + type(e).__name__ + ": " + str(e) + ")")
    return v


def _compute(k):
    if k in _MEMO:
        return _MEMO[k]
    if k in _UNSUP:
        raise Unsupported(_UNSUP[k])
    if k in _INPROGRESS:
        # A circular reference the static graph did not break (no iterative calculation
        # cut): there is no defined value, so never guess one.
        raise Unsupported("circular reference without iterative calculation")
    _INPROGRESS.add(k)
    try:
        v = _run_formula(k)
    except Unsupported as e:
        _UNSUP[k] = str(e)
        raise
    finally:
        _INPROGRESS.discard(k)
    _MEMO[k] = v
    return v


# ---------------------------------------------------------------- coercion
def _parse_num(s):
    t = s.strip()
    if t == "":
        return None
    pct = t.endswith("%")
    if pct:
        t = t[:-1].strip()
    neg = False
    if t.startswith("(") and t.endswith(")"):
        neg = True
        t = t[1:-1]
    t = t.replace(",", "")
    if t.startswith("$"):
        t = t[1:]
    try:
        x = float(t)
    except ValueError:
        if any(ch in s for ch in "/-:") and any(ch.isdigit() for ch in s):
            raise Unsupported("text-to-date coercion of " + repr(s))
        return None
    if math.isnan(x) or math.isinf(x):
        return None
    if neg:
        x = -x
    if pct:
        x = x / 100.0
    return x


def _single(v):
    if isinstance(v, Range):
        if v.nrows == 1 and v.ncols == 1:
            return v.rows[0][0]
        raise Unsupported("multi-cell range used where a single value is needed (implicit intersection / array formula)")
    return v


def num(v):
    v = _single(v)
    t = type(v)
    if t is float:
        return v
    if v is None or v is MISSING:
        return 0.0
    if t is bool:
        return 1.0 if v else 0.0
    if t is int:
        return float(v)
    if t is str:
        x = _parse_num(v)
        if x is None:
            raise XlErr("#VALUE!")
        return x
    if t is ErrVal:
        raise XlErr(v.code)
    raise XlErr("#VALUE!")


def fmt_general(x):
    """Number to text as Excel does in "General" (15 significant digits).
    Outside the range where the decimal form is certain, refuse rather than guess."""
    if x == 0:
        return "0"
    if x == int(x) and abs(x) < 1e15:
        return str(int(x))
    if abs(x) < 1e-4 or abs(x) >= 1e15:
        raise Unsupported("number-to-text conversion of a very small/large number")
    return "%.15g" % x


def text(v):
    v = _single(v)
    if v is None or v is MISSING:
        return ""
    t = type(v)
    if t is str:
        return v
    if t is bool:
        return "TRUE" if v else "FALSE"
    if t is float or t is int:
        return fmt_general(float(v))
    if t is ErrVal:
        raise XlErr(v.code)
    raise XlErr("#VALUE!")


def boolean(v):
    v = _single(v)
    t = type(v)
    if v is None or v is MISSING:
        return False
    if t is bool:
        return v
    if t is float or t is int:
        return v != 0
    if t is str:
        u = v.strip().upper()
        if u == "TRUE":
            return True
        if u == "FALSE":
            return False
        raise XlErr("#VALUE!")
    if t is ErrVal:
        raise XlErr(v.code)
    raise XlErr("#VALUE!")


def ev(thunk):
    """Evaluate lazily, turning raised Excel errors into error values."""
    try:
        v = thunk()
    except XlErr as e:
        return ErrVal(e.code)
    except ZeroDivisionError:
        return ErrVal("#DIV/0!")
    except OverflowError:
        return ErrVal("#NUM!")
    return v


def _raise_if_err(v):
    if isinstance(v, ErrVal):
        raise XlErr(v.code)
    return v


# ---------------------------------------------------------------- operators
def neg(a):
    return -num(a)


def pct(a):
    return num(a) / 100.0


def add(a, b):
    return _fin(num(a) + num(b))


def sub(a, b):
    return _fin(num(a) - num(b))


def mul(a, b):
    return _fin(num(a) * num(b))


def div(a, b):
    x = num(a)
    y = num(b)
    if y == 0:
        raise XlErr("#DIV/0!")
    return _fin(x / y)


def power(a, b):
    x = num(a)
    y = num(b)
    if x == 0 and y == 0:
        raise XlErr("#NUM!")
    if x == 0 and y < 0:
        raise XlErr("#DIV/0!")
    if x < 0 and y != int(y):
        raise XlErr("#NUM!")
    try:
        return _fin(math.pow(x, y))
    except (OverflowError, ValueError):
        raise XlErr("#NUM!")


def _fin(x):
    if math.isnan(x) or math.isinf(x):
        raise XlErr("#NUM!")
    return x


def concat(a, b):
    return text(a) + text(b)


def _rank(v):
    t = type(v)
    if t is bool:
        return 2
    if t is str:
        return 1
    return 0


def _cmp(a, b):
    a = _raise_if_err(_single(a))
    b = _raise_if_err(_single(b))
    if a is None or a is MISSING:
        a = "" if isinstance(b, str) else (False if isinstance(b, bool) else 0.0)
    if b is None or b is MISSING:
        b = "" if isinstance(a, str) else (False if isinstance(a, bool) else 0.0)
    ra = _rank(a)
    rb = _rank(b)
    if ra != rb:
        return -1 if ra < rb else 1
    if ra == 1:
        a = a.lower()
        b = b.lower()
    elif ra == 0 and a != b:
        # Excel compares numbers at 15 significant digits (0.1+0.2=0.3 is TRUE)
        a = float(format(float(a), ".15g"))
        b = float(format(float(b), ".15g"))
    return (a > b) - (a < b)


def eq(a, b):
    return _cmp(a, b) == 0


def ne(a, b):
    return _cmp(a, b) != 0


def lt(a, b):
    return _cmp(a, b) < 0


def le(a, b):
    return _cmp(a, b) <= 0


def gt(a, b):
    return _cmp(a, b) > 0


def ge(a, b):
    return _cmp(a, b) >= 0


def isect(v):
    return _single(v)


# ---------------------------------------------------------------- argument helpers
def _nums(args, count_text=False):
    """Numbers for aggregate functions: ranges contribute numbers only, direct
    arguments are coerced (text that is not a number is an error)."""
    out = []
    for a in args:
        if a is MISSING:
            continue
        if isinstance(a, Range):
            for v in a.flat():
                t = type(v)
                if t is float or t is int:
                    out.append(float(v))
                elif t is ErrVal:
                    raise XlErr(v.code)
        else:
            if a is None:
                continue
            if isinstance(a, ErrVal):
                raise XlErr(a.code)
            out.append(num(a))
    return out


def _as_range(v):
    if isinstance(v, Range):
        return v
    if isinstance(v, ErrVal):
        raise XlErr(v.code)
    return Range([[v]])


def _opt(v, default):
    return default if v is MISSING else v


def _int(v):
    return int(math.trunc(num(v)))


# ---------------------------------------------------------------- math & aggregates
def SUM(*args):
    total = 0.0
    for x in _nums(args):
        total += x
    return _fin(total)


def PRODUCT(*args):
    xs = _nums(args)
    p = 1.0
    for x in xs:
        p *= x
    return _fin(p) if xs else 0.0


def AVERAGE(*args):
    xs = _nums(args)
    if not xs:
        raise XlErr("#DIV/0!")
    total = 0.0
    for x in xs:
        total += x
    return total / len(xs)


def MIN(*args):
    xs = _nums(args)
    return min(xs) if xs else 0.0


def MAX(*args):
    xs = _nums(args)
    return max(xs) if xs else 0.0


def COUNT(*args):
    n = 0
    for a in args:
        if a is MISSING:
            continue
        if isinstance(a, Range):
            for v in a.flat():
                if type(v) is float or type(v) is int:
                    n += 1
        else:
            t = type(a)
            if t is float or t is int or t is bool:
                n += 1
            elif t is str and _parse_num(a) is not None:
                n += 1
    return float(n)


def COUNTA(*args):
    n = 0
    for a in args:
        if a is MISSING:
            continue
        if isinstance(a, Range):
            for v in a.flat():
                if v is not None:
                    n += 1
        elif a is not None:
            n += 1
    return float(n)


def COUNTBLANK(r):
    t = _as_range(r)
    return float(sum(1 for v in t.flat() if v is None or v == "") + t.extra_empty)


def MEDIAN(*args):
    xs = sorted(_nums(args))
    if not xs:
        raise XlErr("#NUM!")
    n = len(xs)
    m = n // 2
    return xs[m] if n % 2 else (xs[m - 1] + xs[m]) / 2.0


def _var(xs, sample):
    n = len(xs)
    if n - (1 if sample else 0) <= 0:
        raise XlErr("#DIV/0!")
    m = sum(xs) / n
    return sum((x - m) ** 2 for x in xs) / (n - 1 if sample else n)


def VAR_S(*args):
    return _var(_nums(args), True)


def VAR_P(*args):
    return _var(_nums(args), False)


def STDEV_S(*args):
    return math.sqrt(_var(_nums(args), True))


def STDEV_P(*args):
    return math.sqrt(_var(_nums(args), False))


def DEVSQ(*args):
    xs = _nums(args)
    if not xs:
        raise XlErr("#NUM!")
    m = sum(xs) / len(xs)
    return sum((x - m) ** 2 for x in xs)


def AVEDEV(*args):
    xs = _nums(args)
    if not xs:
        raise XlErr("#NUM!")
    m = sum(xs) / len(xs)
    return sum(abs(x - m) for x in xs) / len(xs)


def SUMSQ(*args):
    return sum(x * x for x in _nums(args))


def LARGE(arr, k):
    xs = sorted(_nums([arr]), reverse=True)
    i = int(math.ceil(num(k)))
    if i < 1 or i > len(xs):
        raise XlErr("#NUM!")
    return xs[i - 1]


def SMALL(arr, k):
    xs = sorted(_nums([arr]))
    i = int(math.ceil(num(k)))
    if i < 1 or i > len(xs):
        raise XlErr("#NUM!")
    return xs[i - 1]


def _dec(x):
    return Decimal(format(x, ".15g"))


def _round(x, n, mode):
    x = num(x)
    n = _int(n)
    if abs(n) > 15:
        raise Unsupported("rounding to more than 15 digits")
    try:
        q = Decimal(1).scaleb(-n)
        return float(_dec(x).quantize(q, rounding=mode))
    except InvalidOperation:
        return x


def ROUND(x, n=0.0):
    return _round(x, n, ROUND_HALF_UP)


def ROUNDUP(x, n=0.0):
    return _round(x, n, ROUND_UP)


def ROUNDDOWN(x, n=0.0):
    return _round(x, n, ROUND_DOWN)


def INT(x):
    return float(math.floor(num(x)))


def TRUNC(x, n=0.0):
    return _round(x, _opt(n, 0.0), ROUND_DOWN)


def ABS(x):
    return abs(num(x))


def SIGN(x):
    v = num(x)
    return 1.0 if v > 0 else (-1.0 if v < 0 else 0.0)


def SQRT(x):
    v = num(x)
    if v < 0:
        raise XlErr("#NUM!")
    return math.sqrt(v)


def EXP(x):
    try:
        return _fin(math.exp(num(x)))
    except OverflowError:
        raise XlErr("#NUM!")


def LN(x):
    v = num(x)
    if v <= 0:
        raise XlErr("#NUM!")
    return math.log(v)


def LOG10(x):
    v = num(x)
    if v <= 0:
        raise XlErr("#NUM!")
    return math.log10(v)


def LOG(x, base=10.0):
    v = num(x)
    b = num(_opt(base, 10.0))
    if v <= 0 or b <= 0:
        raise XlErr("#NUM!")
    if b == 1:
        raise XlErr("#DIV/0!")
    return math.log(v) / math.log(b)


def POWER(a, b):
    return power(a, b)


def MOD(a, b):
    x = num(a)
    y = num(b)
    if y == 0:
        raise XlErr("#DIV/0!")
    return x - y * math.floor(x / y)


def PI():
    return math.pi


def FACT(x):
    v = num(x)
    if v < 0:
        raise XlErr("#NUM!")
    return float(math.factorial(int(math.floor(v))))


def CEILING(x, sig=MISSING):
    v = num(x)
    s = num(_opt(sig, 1.0))
    if s == 0:
        return 0.0
    if v > 0 and s < 0:
        raise XlErr("#NUM!")
    return math.ceil(v / s) * s


def FLOOR(x, sig=MISSING):
    v = num(x)
    s = num(_opt(sig, 1.0))
    if v == 0:
        return 0.0
    if s == 0:
        raise XlErr("#DIV/0!")
    if v > 0 and s < 0:
        raise XlErr("#NUM!")
    return math.floor(v / s) * s


# ---------------------------------------------------------------- statistics
def NORM_S_DIST(z, cumulative=True):
    x = num(z)
    if boolean(_opt(cumulative, True)):
        return 0.5 * math.erfc(-x / math.sqrt(2.0))
    return math.exp(-x * x / 2.0) / math.sqrt(2.0 * math.pi)


def NORMSDIST(z):
    return NORM_S_DIST(z, True)


def NORM_DIST(x, mean, sd, cumulative):
    s = num(sd)
    if s <= 0:
        raise XlErr("#NUM!")
    z = (num(x) - num(mean)) / s
    if boolean(cumulative):
        return 0.5 * math.erfc(-z / math.sqrt(2.0))
    return math.exp(-z * z / 2.0) / (s * math.sqrt(2.0 * math.pi))


# ---------------------------------------------------------------- logical & info
def IF(cond, a, b=None):
    c = _single(cond())
    if isinstance(c, ErrVal):
        raise XlErr(c.code)
    if boolean(c):
        v = a()
        return 0.0 if v is MISSING else v
    if b is None:
        return False
    v = b()
    return 0.0 if v is MISSING else v


def IFERROR(a, alt):
    v = ev(a)
    if isinstance(v, ErrVal):
        w = alt()
        return 0.0 if w is MISSING else w
    return v


def IFNA(a, alt):
    v = ev(a)
    if isinstance(v, ErrVal) and v.code == "#N/A":
        w = alt()
        return 0.0 if w is MISSING else w
    return v


def IFS(*pairs):
    for i in range(0, len(pairs) - 1, 2):
        if boolean(pairs[i]()):
            return pairs[i + 1]()
    raise XlErr("#N/A")


def CHOOSE(idx, *options):
    i = _int(idx)
    if i < 1 or i > len(options):
        raise XlErr("#VALUE!")
    v = options[i - 1]()
    return 0.0 if v is MISSING else v


def _bools(args):
    out = []
    for a in args:
        if a is MISSING:
            continue
        if isinstance(a, Range):
            for v in a.flat():
                if isinstance(v, ErrVal):
                    raise XlErr(v.code)
                if type(v) is bool:
                    out.append(v)
                elif type(v) is float or type(v) is int:
                    out.append(v != 0)
        elif isinstance(a, str) and a.strip().upper() not in ("TRUE", "FALSE"):
            continue
        elif a is None:
            continue
        else:
            out.append(boolean(a))
    if not out:
        raise XlErr("#VALUE!")
    return out


def AND(*args):
    return all(_bools(args))


def OR(*args):
    return any(_bools(args))


def XOR(*args):
    return sum(1 for b in _bools(args) if b) % 2 == 1


def NOT(a):
    return not boolean(a)


def TRUE():
    return True


def FALSE():
    return False


def NA():
    raise XlErr("#N/A")


def ISERROR(thunk):
    return isinstance(_single(ev(thunk)), ErrVal)


def ISERR(thunk):
    v = _single(ev(thunk))
    return isinstance(v, ErrVal) and v.code != "#N/A"


def ISNA(thunk):
    v = _single(ev(thunk))
    return isinstance(v, ErrVal) and v.code == "#N/A"


def ISNUMBER(thunk):
    v = _single(ev(thunk))
    return type(v) is float or type(v) is int


def ISTEXT(thunk):
    return isinstance(_single(ev(thunk)), str)


def ISNONTEXT(thunk):
    return not isinstance(_single(ev(thunk)), str)


def ISLOGICAL(thunk):
    return type(_single(ev(thunk))) is bool


def ISBLANK(thunk):
    return _single(ev(thunk)) is None


def N(v):
    v = _single(v)
    if type(v) is float or type(v) is int:
        return float(v)
    if type(v) is bool:
        return 1.0 if v else 0.0
    if isinstance(v, ErrVal):
        raise XlErr(v.code)
    return 0.0


def T(v):
    v = _single(v)
    if isinstance(v, ErrVal):
        raise XlErr(v.code)
    return v if isinstance(v, str) else ""


# ---------------------------------------------------------------- text
def CONCATENATE(*args):
    return "".join(text(a) for a in args if a is not MISSING)


def CONCAT(*args):
    out = []
    for a in args:
        if isinstance(a, Range):
            out.extend(text(v) for v in a.flat())
        elif a is not MISSING:
            out.append(text(a))
    return "".join(out)


def LEN(s):
    return float(len(text(s)))


def LEFT(s, n=MISSING):
    k = _int(_opt(n, 1.0))
    if k < 0:
        raise XlErr("#VALUE!")
    return text(s)[:k]


def RIGHT(s, n=MISSING):
    k = _int(_opt(n, 1.0))
    if k < 0:
        raise XlErr("#VALUE!")
    t = text(s)
    if k >= len(t):
        return t
    return t[len(t) - k:] if k else ""


def MID(s, start, n):
    a = _int(start)
    k = _int(n)
    if a < 1 or k < 0:
        raise XlErr("#VALUE!")
    return text(s)[a - 1:a - 1 + k]


def UPPER(s):
    return text(s).upper()


def LOWER(s):
    return text(s).lower()


def TRIM(s):
    return " ".join(p for p in text(s).split(" ") if p != "")


def SUBSTITUTE(s, old, new, instance=MISSING):
    t = text(s)
    o = text(old)
    n = text(new)
    if o == "":
        return t
    if instance is MISSING:
        return t.replace(o, n)
    k = _int(instance)
    if k < 1:
        raise XlErr("#VALUE!")
    idx = -1
    for _ in range(k):
        idx = t.find(o, idx + 1)
        if idx < 0:
            return t
    return t[:idx] + n + t[idx + len(o):]


def REPT(s, n):
    k = _int(n)
    if k < 0:
        raise XlErr("#VALUE!")
    return text(s) * k


def EXACT(a, b):
    return text(a) == text(b)


def FIND(needle, hay, start=MISSING):
    a = _int(_opt(start, 1.0))
    h = text(hay)
    if a < 1 or a > len(h) + 1:
        raise XlErr("#VALUE!")
    i = h.find(text(needle), a - 1)
    if i < 0:
        raise XlErr("#VALUE!")
    return float(i + 1)


def SEARCH(needle, hay, start=MISSING):
    nd = text(needle)
    if any(ch in nd for ch in "*?~"):
        raise Unsupported("SEARCH with wildcards")
    a = _int(_opt(start, 1.0))
    h = text(hay)
    if a < 1 or a > len(h) + 1:
        raise XlErr("#VALUE!")
    i = h.lower().find(nd.lower(), a - 1)
    if i < 0:
        raise XlErr("#VALUE!")
    return float(i + 1)


def VALUE(s):
    v = _single(s)
    if type(v) is float:
        return v
    x = _parse_num(text(v))
    if x is None:
        raise XlErr("#VALUE!")
    return x


# ---------------------------------------------------------------- dates
DATE1904 = False


def _ymd(serial):
    """(year, month, day) for an Excel serial, including Excel's day 0 and 1900-02-29."""
    n = int(math.floor(serial))
    if n < 0 or n > 2958465:
        raise XlErr("#NUM!")
    if DATE1904:
        d = datetime.date(1904, 1, 1) + datetime.timedelta(days=n)
        return d.year, d.month, d.day
    if n == 0:
        return 1900, 1, 0
    if n == 60:
        return 1900, 2, 29
    if n < 60:
        d = datetime.date(1899, 12, 31) + datetime.timedelta(days=n)
    else:
        d = datetime.date(1899, 12, 30) + datetime.timedelta(days=n)
    return d.year, d.month, d.day


def _serial_to_date(n):
    y, m, d = _ymd(n)
    if d == 0 or (y == 1900 and m == 2 and d == 29):
        raise Unsupported("date arithmetic on Excel's day 0 / fictitious 1900-02-29")
    return datetime.date(y, m, d)


def _date_to_serial(d):
    if DATE1904:
        return float((d - datetime.date(1904, 1, 1)).days)
    s = (d - datetime.date(1899, 12, 30)).days
    if s < 61:
        s -= 1
    return float(s)


def DATE(y, m, d):
    yy = _int(y)
    mm = _int(m)
    dd = _int(d)
    if 0 <= yy < 1900:
        yy += 1900
    yy += (mm - 1) // 12
    mm = (mm - 1) % 12 + 1
    if yy < 0 or yy > 9999:
        raise XlErr("#NUM!")
    try:
        base = datetime.date(yy, mm, 1)
    except ValueError:
        raise XlErr("#NUM!")
    out = _date_to_serial(base) + (dd - 1)
    if out < 0 or out > 2958465:
        raise XlErr("#NUM!")
    return out


def _date_num(v, strict_bool):
    v = _single(v)
    if type(v) is bool:
        if strict_bool:
            raise XlErr("#VALUE!")
        raise Unsupported("boolean passed to a date function")
    if isinstance(v, str):
        x = _parse_num_safe(v)
        if x is None:
            raise Unsupported("text-to-date coercion of " + repr(v))
        return x
    return num(v)


def YEAR(s):
    return float(_ymd(_date_num(s, False))[0])


def MONTH(s):
    return float(_ymd(_date_num(s, False))[1])


def DAY(s):
    return float(_ymd(_date_num(s, False))[2])


def _add_months(serial, months, end_of_month):
    try:
        return _add_months_inner(serial, months, end_of_month)
    except (ValueError, OverflowError):
        raise XlErr("#NUM!")


def _add_months_inner(serial, months, end_of_month):
    d = _serial_to_date(num(serial))
    total = d.year * 12 + (d.month - 1) + months
    y = total // 12
    m = total % 12 + 1
    if end_of_month:
        if m == 12:
            last = datetime.date(y, 12, 31)
        else:
            last = datetime.date(y, m + 1, 1) - datetime.timedelta(days=1)
        out = _date_to_serial(last)
        if out < 0 or out > 2958465:
            raise XlErr("#NUM!")
        return out
    import calendar
    day = min(d.day, calendar.monthrange(y, m)[1])
    out = _date_to_serial(datetime.date(y, m, day))
    if out < 0 or out > 2958465:
        raise XlErr("#NUM!")
    return out


def EOMONTH(start, months):
    return _add_months(_date_num(start, True), int(math.trunc(_date_num(months, True))), True)


def EDATE(start, months):
    return _add_months(_date_num(start, True), int(math.trunc(_date_num(months, True))), False)


# ---------------------------------------------------------------- lookup
def _wild_match(pattern, s):
    import re
    out = ""
    i = 0
    while i < len(pattern):
        ch = pattern[i]
        if ch == "~" and i + 1 < len(pattern):
            out += re.escape(pattern[i + 1])
            i += 2
            continue
        if ch == "*":
            out += ".*"
        elif ch == "?":
            out += "."
        else:
            out += re.escape(ch)
        i += 1
    return re.match("^" + out + "$", s, re.IGNORECASE | re.DOTALL) is not None


def _same_kind(a, b):
    return _rank(a) == _rank(b) and a is not None and b is not None


def _exact_index(v, keys):
    v = _raise_if_err(_single(v))
    if v is None or v is MISSING:
        raise Unsupported("lookup of an empty value")
    for i, k in enumerate(keys):
        if k is None:
            continue
        if isinstance(v, str) and isinstance(k, str):
            if any(ch in v for ch in "*?~"):
                if _wild_match(v, k):
                    return i
            elif k.lower() == v.lower():
                return i
        elif _rank(k) == _rank(v) and not isinstance(k, ErrVal) and k == v:
            return i
    raise XlErr("#N/A")


def _approx_index(v, keys, descending=False):
    """Excel approximate match on sorted data: last key <= v (ascending).
    Excel uses a binary search whose result on unsorted data is implementation
    specific, so unsorted data is reported as unsupported instead of guessed."""
    v = _raise_if_err(_single(v))
    if v is None or v is MISSING:
        raise Unsupported("lookup of an empty value")
    same = [k for k in keys if k is not None and not isinstance(k, ErrVal) and _rank(k) == _rank(v)]
    for a, b in zip(same, same[1:]):
        c = _cmp(a, b)
        if (c > 0 and not descending) or (c < 0 and descending):
            raise Unsupported("approximate-match lookup on unsorted data")
    if len(same) != len([k for k in keys if k is not None]):
        raise Unsupported("approximate-match lookup over mixed value types")
    found = -1
    for i, k in enumerate(keys):
        if k is None or isinstance(k, ErrVal) or _rank(k) != _rank(v):
            continue
        c = _cmp(k, v)
        if descending:
            if c >= 0:
                found = i
            else:
                break
        else:
            if c <= 0:
                found = i
            else:
                break
    if found < 0:
        raise XlErr("#N/A")
    return found


def _table(t):
    if isinstance(t, ErrVal):
        raise XlErr(t.code)
    if isinstance(t, str):
        raise XlErr("#VALUE!")
    if not isinstance(t, Range):
        return Range([[t]])
    return t


def VLOOKUP(v, table, col, approx=MISSING):
    t = _table(table)
    c = _int(col)
    if c < 1:
        raise XlErr("#VALUE!")
    if c > t.ncols:
        raise XlErr("#REF!")
    keys = [row[0] if row else None for row in t.rows]
    a = True if approx is MISSING else boolean(approx)
    i = _approx_index(v, keys) if a else _exact_index(v, keys)
    return t.get(i, c - 1)


def HLOOKUP(v, table, row, approx=MISSING):
    t = _table(table)
    r = _int(row)
    if r < 1:
        raise XlErr("#VALUE!")
    if r > t.nrows:
        raise XlErr("#REF!")
    keys = list(t.rows[0]) if t.rows else []
    a = True if approx is MISSING else boolean(approx)
    i = _approx_index(v, keys) if a else _exact_index(v, keys)
    return t.get(r - 1, i)


def MATCH(v, arr, mtype=MISSING):
    t = _as_range(arr)
    if t.nrows != 1 and t.ncols != 1:
        raise XlErr("#N/A")
    keys = list(t.flat())
    m = 1 if mtype is MISSING else _int(mtype)
    if m == 0:
        return float(_exact_index(v, keys) + 1)
    if m > 0:
        return float(_approx_index(v, keys) + 1)
    return float(_approx_index(v, keys, descending=True) + 1)


def INDEX(arr, r=MISSING, c=MISSING):
    t = _as_range(arr)
    ri = 0 if r is MISSING else _int(r)
    ci = 0 if c is MISSING else _int(c)
    if c is MISSING and (t.nrows == 1 or t.ncols == 1):
        if t.nrows == 1:
            ri, ci = 1, ri
        else:
            ci = 1
    if ri < 0 or ci < 0:
        raise XlErr("#VALUE!")
    if ri > t.nrows or ci > t.ncols:
        raise XlErr("#REF!")
    if ri == 0 and ci == 0:
        return t
    if ri == 0:
        return Range([[row[ci - 1] if ci - 1 < len(row) else None] for row in t.rows], t.nrows, 1)
    if ci == 0:
        return Range([[t.get(ri - 1, j) for j in range(min(t.ncols, max([len(r) for r in t.rows] or [0])))]], 1, t.ncols)
    return t.get(ri - 1, ci - 1)


def XLOOKUP(v, look, ret, if_not_found=MISSING, match_mode=MISSING, search_mode=MISSING):
    if match_mode is not MISSING and _int(match_mode) != 0:
        raise Unsupported("XLOOKUP match_mode other than exact")
    if search_mode is not MISSING and _int(search_mode) != 1:
        raise Unsupported("XLOOKUP search_mode other than first-to-last")
    lk = _as_range(look)
    rt = _as_range(ret)
    if lk.nrows != 1 and lk.ncols != 1:
        raise XlErr("#VALUE!")
    if (lk.ncols == 1 and rt.nrows != lk.nrows) or (lk.ncols != 1 and rt.ncols != lk.ncols):
        raise XlErr("#VALUE!")
    if lk.extra_empty or rt.extra_empty:
        raise Unsupported("XLOOKUP over whole-column/row references")
    keys = list(lk.flat())
    try:
        i = _exact_index(v, keys)
    except XlErr:
        if if_not_found is MISSING:
            raise
        return if_not_found
    if lk.ncols == 1:
        row = rt.rows[i]
        return row[0] if len(row) == 1 else Range([row])
    col = [row[i] for row in rt.rows]
    return col[0] if len(col) == 1 else Range([[x] for x in col])


# ---------------------------------------------------------------- conditional aggregation
def _criterion(c):
    c = _single(c)
    if isinstance(c, ErrVal):
        code = c.code
        return lambda v: isinstance(v, ErrVal) and v.code == code
    if c is None or c is MISSING:
        raise Unsupported("criterion taken from an empty cell")
    if type(c) is bool:
        return lambda v: type(v) is bool and v == c
    if type(c) is float or type(c) is int:
        x = float(c)
        return lambda v: (type(v) is float or type(v) is int) and float(v) == x or (isinstance(v, str) and _parse_num_safe(v) == x)
    s = c
    op = "="
    explicit = False
    for cand in ("<=", ">=", "<>", "<", ">", "="):
        if s.startswith(cand):
            op = cand
            s = s[len(cand):]
            explicit = True
            break
    if s.upper() in ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"):
        code = s.upper()
        if op == "=":
            return lambda v: isinstance(v, ErrVal) and v.code == code
        if op == "<>":
            return lambda v: not (isinstance(v, ErrVal) and v.code == code)
        raise Unsupported("ordering comparison against an error criterion")
    if s.upper() in ("TRUE", "FALSE"):
        bv = s.upper() == "TRUE"
        if op == "=":
            return lambda v: type(v) is bool and v == bv
        if op == "<>":
            return lambda v: not (type(v) is bool and v == bv)
        raise Unsupported("ordering comparison against a boolean criterion")
    x = _parse_num_safe(s)
    if x is not None:
        def numeric(v):
            if type(v) is float or type(v) is int:
                y = float(v)
            elif isinstance(v, str) and op == "=":
                y = _parse_num_safe(v)
                if y is None:
                    return False
            else:
                return op == "<>"
            return {"=": y == x, "<>": y != x, "<": y < x, ">": y > x, "<=": y <= x, ">=": y >= x}[op]
        return numeric
    sl = s.lower()
    if op in ("=", "<>"):
        if s == "":
            if op == "=" and not explicit:
                return lambda v: v is None or v == ""
            if op == "<>":
                return lambda v: v is not None
            raise Unsupported("criterion '=' with an empty operand")
        wild = any(ch in s for ch in "*?~")

        def textmatch(v):
            if not isinstance(v, str):
                m = False
            elif wild:
                m = _wild_match(s, v)
            else:
                m = v.lower() == sl
            return m if op == "=" else not m
        return textmatch

    if s == "":
        return lambda v: False

    def textcmp(v):
        if not isinstance(v, str):
            return False
        a = v.lower()
        return {"<": a < sl, ">": a > sl, "<=": a <= sl, ">=": a >= sl}[op]
    return textcmp


def _parse_num_safe(s):
    try:
        return _parse_num(s)
    except Unsupported:
        return None


def _aligned(ranges):
    """Ranges of identical shape, read cell by cell; returns (rows of tuples, extra_empty)."""
    rs = [_as_range(r) for r in ranges]
    nr = rs[0].nrows
    nc = rs[0].ncols
    for r in rs:
        if r.nrows != nr or r.ncols != nc:
            raise XlErr("#VALUE!")
    stored = max(r.stored_rows for r in rs)
    cells = []
    for i in range(min(stored, nr)):
        for j in range(nc):
            cells.append(tuple(r.get(i, j) for r in rs))
    return cells, nr * nc - len(cells)


def _sum_values(ws):
    total = 0.0
    n = 0
    for w in ws:
        if isinstance(w, ErrVal):
            raise XlErr(w.code)
        if type(w) is float or type(w) is int:
            total += w
            n += 1
    return total, n


def _ifs(value_range, pairs):
    """Values (from value_range, or None) of cells matching every criterion, plus
    how many all-empty cells beyond the stored area match."""
    if len(pairs) % 2:
        raise XlErr("#VALUE!")
    ranges = [pairs[i] for i in range(0, len(pairs), 2)]
    crits = [_criterion(pairs[i + 1]) for i in range(0, len(pairs), 2)]
    if value_range is not None:
        ranges = [value_range] + ranges
    cells, extra = _aligned(ranges)
    off = 1 if value_range is not None else 0
    out = []
    for tup in cells:
        if all(crits[k](tup[k + off]) for k in range(len(crits))):
            out.append(tup[0] if value_range is not None else None)
    extra_match = extra if extra and all(c(None) for c in crits) else 0
    return out, extra_match


def SUMIF(r, crit, sum_range=MISSING):
    t = _as_range(r)
    if sum_range is MISSING:
        vals, _ = _ifs(t, [t, crit])
    else:
        sr = _as_range(sum_range)
        # Excel resizes sum_range to the shape of range, anchored at its top-left cell
        if sr.nrows != t.nrows or sr.ncols != t.ncols:
            raise Unsupported("SUMIF with a sum_range of a different size")
        vals, _ = _ifs(sr, [t, crit])
    return _sum_values(vals)[0]


def SUMIFS(sum_range, *pairs):
    vals, _ = _ifs(sum_range, list(pairs))
    return _sum_values(vals)[0]


def COUNTIF(r, crit):
    vals, extra = _ifs(None, [r, crit])
    return float(len(vals) + extra)


def COUNTIFS(*pairs):
    vals, extra = _ifs(None, list(pairs))
    return float(len(vals) + extra)


def AVERAGEIF(r, crit, avg_range=MISSING):
    t = _as_range(r)
    ar = t if avg_range is MISSING else _as_range(avg_range)
    if ar.nrows != t.nrows or ar.ncols != t.ncols:
        raise Unsupported("AVERAGEIF with an average_range of a different size")
    vals, _ = _ifs(ar, [t, crit])
    total, n = _sum_values(vals)
    if n == 0:
        raise XlErr("#DIV/0!")
    return total / n


def AVERAGEIFS(avg_range, *pairs):
    vals, _ = _ifs(avg_range, list(pairs))
    total, n = _sum_values(vals)
    if n == 0:
        raise XlErr("#DIV/0!")
    return total / n


def SUMPRODUCT(*arrays):
    rs = [_as_range(a) for a in arrays]
    n = rs[0].nrows
    m = rs[0].ncols
    for r in rs:
        if r.nrows != n or r.ncols != m:
            raise XlErr("#VALUE!")
    total = 0.0
    for i in range(min(n, max(r.stored_rows for r in rs))):
        for j in range(m):
            p = 1.0
            for r in rs:
                v = r.get(i, j)
                if isinstance(v, ErrVal):
                    raise XlErr(v.code)
                p *= float(v) if (type(v) is float or type(v) is int) else 0.0
            total += p
    return total


# ---------------------------------------------------------------- finance
def _pow(a, b):
    if a == 0 and b < 0:
        raise XlErr("#DIV/0!")
    try:
        r = math.pow(a, b)
    except (ValueError, OverflowError):
        raise XlErr("#NUM!")
    return _fin(r)


def _finance(fn):
    def wrapped(*args):
        try:
            return _fin(fn(*args))
        except ZeroDivisionError:
            raise XlErr("#NUM!")
        except OverflowError:
            raise XlErr("#NUM!")
    wrapped.__name__ = fn.__name__
    return wrapped


@_finance
def NPV(rate, *values):
    xs = _nums(values)
    r = num(rate)
    if r == -1:
        raise XlErr("#DIV/0!")
    total = 0.0
    i = 1
    for x in xs:
        total += x / _pow(1.0 + r, i)
        i += 1
    return total


def _rate_checked(rate):
    r = num(rate)
    if r == -1:
        raise XlErr("#NUM!")
    return r


@_finance
def PV(rate, nper, pmt, fv=MISSING, typ=MISSING):
    r = _rate_checked(rate)
    n = num(nper)
    p = num(pmt)
    f = num(_opt(fv, 0.0))
    t = 1.0 if num(_opt(typ, 0.0)) != 0 else 0.0
    if r == 0:
        return -(f + p * n)
    g = _pow(1.0 + r, n)
    return -(f + p * (1.0 + r * t) * (g - 1.0) / r) / g


@_finance
def FV(rate, nper, pmt, pv=MISSING, typ=MISSING):
    r = num(rate)
    n = num(nper)
    p = num(pmt)
    v = num(_opt(pv, 0.0))
    t = 1.0 if num(_opt(typ, 0.0)) != 0 else 0.0
    if r == 0:
        return -(v + p * n)
    g = _pow(1.0 + r, n)
    return -(v * g + p * (1.0 + r * t) * (g - 1.0) / r)


@_finance
def PMT(rate, nper, pv, fv=MISSING, typ=MISSING):
    r = num(rate)
    if r <= -1:
        raise XlErr("#NUM!")
    n = num(nper)
    v = num(pv)
    f = num(_opt(fv, 0.0))
    t = 1.0 if num(_opt(typ, 0.0)) != 0 else 0.0
    if n == 0:
        raise XlErr("#NUM!")
    if r == 0:
        return -(v + f) / n
    g = _pow(1.0 + r, n)
    return -(r * (f + v * g)) / ((1.0 + r * t) * (g - 1.0))


@_finance
def NPER(rate, pmt, pv, fv=MISSING, typ=MISSING):
    r = _rate_checked(rate)
    if r < -1:
        raise Unsupported("NPER with a rate below -100%")
    p = num(pmt)
    v = num(pv)
    f = num(_opt(fv, 0.0))
    t = 1.0 if num(_opt(typ, 0.0)) != 0 else 0.0
    if r == 0:
        if p == 0:
            raise XlErr("#NUM!")
        return -(v + f) / p
    a = p * (1.0 + r * t) - f * r
    b = v * r + p * (1.0 + r * t)
    if b == 0 or a / b <= 0:
        raise XlErr("#NUM!")
    return math.log(a / b) / math.log(1.0 + r)


def IRR(values, guess=MISSING):
    """Newton iteration; only for conventional cash flows (one sign change), where
    the IRR is unique. Other cases depend on Excel's solver and are unsupported."""
    xs = _nums([_as_range(values)])
    if not any(x > 0 for x in xs) or not any(x < 0 for x in xs):
        raise XlErr("#NUM!")
    signs = [x > 0 for x in xs if x != 0]
    changes = sum(1 for a, b in zip(signs, signs[1:]) if a != b)
    if changes != 1:
        raise Unsupported("IRR with more than one sign change (multiple possible roots)")
    if guess is not MISSING and type(_single(guess)) is not float:
        raise Unsupported("IRR with a non-numeric guess")
    r = num(_opt(guess, 0.1))
    if r <= -1:
        raise Unsupported("IRR with a guess of -100% or less")
    for _ in range(200):
        f = 0.0
        d = 0.0
        for i, x in enumerate(xs):
            f += x / (1.0 + r) ** i
            d -= i * x / (1.0 + r) ** (i + 1)
        if d == 0:
            break
        nr = r - f / d
        if nr <= -1:
            nr = (r - 1.0) / 2.0
        if abs(nr - r) <= 1e-15 * max(1.0, abs(nr)):
            return nr
        r = nr
    raise Unsupported("IRR did not converge from the guess")
`;
