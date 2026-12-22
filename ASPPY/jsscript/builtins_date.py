"""JScript ``Date`` object.

Dates are stored as milliseconds since the epoch (a float, like ECMAScript) and
rendered in the server's local time zone, which is what IIS does - a page that
prints ``Now()`` in VBScript and ``new Date()`` in JScript must agree.
"""

from __future__ import annotations

import datetime
import math
import time

from .values import (
    DONT_ENUM, JSError, JSObject, NativeFunction, NULL, UNDEFINED,
    js_to_string, number_to_string, to_integer, to_number,
)

_MS_PER_DAY = 86400000.0

_WEEKDAYS = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]
_MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
           "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


class JSDate(JSObject):
    __slots__ = ("ms",)

    def __init__(self, ms, rt):
        super().__init__(rt.date_prototype, "Date")
        self.ms = ms

    def __repr__(self):
        return "<JSDate %r>" % self.ms


def _now_ms():
    return time.time() * 1000.0


def _clamp_js_ms(ms):
    if isinstance(ms, float) and (math.isnan(ms) or math.isinf(ms)):
        return float("nan")
    return ms


def _local_dt(ms):
    try:
        return datetime.datetime.fromtimestamp(ms / 1000.0)
    except (OSError, OverflowError, ValueError):
        # Windows refuses pre-epoch local times; rebuild from the zone offset.
        utc = datetime.datetime(1970, 1, 1) + datetime.timedelta(milliseconds=ms)
        return utc + datetime.timedelta(seconds=-time.timezone)


def _naive_ms(dt):
    """Milliseconds for a naive datetime read as local wall-clock time."""
    try:
        return dt.timestamp() * 1000.0
    except (OSError, OverflowError, ValueError):
        # The Windows CRT's mktime rejects times before 1970, so fall back to
        # treating the wall clock as UTC and subtracting the zone's offset.
        import calendar
        utc = calendar.timegm(dt.timetuple()) * 1000.0 + dt.microsecond / 1000.0
        return utc + time.timezone * 1000.0


def _make_time(year, month, day, hours, minutes, seconds, millis):
    """Local-time constructor semantics with ECMAScript month overflow."""
    if not all(isinstance(v, (int, float)) and not (isinstance(v, float) and math.isnan(v))
               for v in (year, month, day, hours, minutes, seconds, millis)):
        return float("nan")
    year = int(year)
    month = int(month)
    if 0 <= year <= 99:
        year += 1900
    year += month // 12
    month = month % 12
    base = datetime.datetime(year, month + 1, 1)
    base += datetime.timedelta(days=int(day) - 1, hours=int(hours), minutes=int(minutes),
                               seconds=int(seconds), milliseconds=int(millis))
    return _naive_ms(base)


def _parse_date(text):
    s = text.strip()
    if not s:
        return float("nan")
    iso = s
    if iso.endswith("Z"):
        iso = iso[:-1] + "+00:00"
    try:
        dt = datetime.datetime.fromisoformat(iso)
        if dt.tzinfo is None:
            return dt.timestamp() * 1000.0
        return dt.timestamp() * 1000.0
    except ValueError:
        pass
    formats = [
        "%Y/%m/%d %H:%M:%S", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d",
        "%m/%d/%Y %H:%M:%S", "%m/%d/%Y", "%d %b %Y %H:%M:%S", "%d %b %Y",
        "%b %d, %Y %H:%M:%S", "%b %d, %Y", "%a, %d %b %Y %H:%M:%S GMT",
        "%a %b %d %Y %H:%M:%S", "%Y%m%d",
    ]
    for fmt in formats:
        try:
            dt = datetime.datetime.strptime(s, fmt)
            return dt.timestamp() * 1000.0
        except ValueError:
            continue
    return float("nan")


def _to_utc_dt(ms):
    return datetime.datetime.fromtimestamp(ms / 1000.0, tz=datetime.timezone.utc)


def install_date(rt):
    proto = rt.date_prototype

    def conv(this):
        if not isinstance(this, JSDate):
            raise JSError(rt.type_error("Date.prototype method called on incompatible value"))
        return this

    def getter(fn):
        def wrapper(this, args):
            date = conv(this)
            if isinstance(date.ms, float) and math.isnan(date.ms):
                return float("nan")
            return fn(_local_dt(date.ms))
        return wrapper

    def utc_getter(fn):
        def wrapper(this, args):
            date = conv(this)
            if isinstance(date.ms, float) and math.isnan(date.ms):
                return float("nan")
            return fn(_to_utc_dt(date.ms))
        return wrapper

    def _get_time(this, args):
        return conv(this).ms

    def _value_of(this, args):
        return conv(this).ms

    def _to_string(this, args):
        date = conv(this)
        if isinstance(date.ms, float) and math.isnan(date.ms):
            return "NaN"
        dt = _local_dt(date.ms)
        offset = -time.timezone if not time.daylight else -time.altzone
        if dt.timetuple().tm_isdst <= 0:
            offset = -time.timezone
        sign = "+" if offset >= 0 else "-"
        hours, minutes = divmod(abs(offset) // 60, 60)
        return "%s %s %02d %04d %02d:%02d:%02d GMT%s%02d%02d" % (
            _WEEKDAYS[(dt.weekday() + 1) % 7], _MONTHS[dt.month - 1], dt.day,
            dt.year, dt.hour, dt.minute, dt.second, sign, hours, minutes)

    def _to_date_string(this, args):
        date = conv(this)
        dt = _local_dt(date.ms)
        return "%s %s %02d %04d" % (
            _WEEKDAYS[(dt.weekday() + 1) % 7], _MONTHS[dt.month - 1], dt.day, dt.year)

    def _to_time_string(this, args):
        date = conv(this)
        dt = _local_dt(date.ms)
        return "%02d:%02d:%02d" % (dt.hour, dt.minute, dt.second)

    def _to_locale_string(this, args):
        date = conv(this)
        if isinstance(date.ms, float) and math.isnan(date.ms):
            return "NaN"
        dt = _local_dt(date.ms)
        return "%04d-%02d-%02d %02d:%02d:%02d" % (
            dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second)

    def _to_locale_date_string(this, args):
        date = conv(this)
        dt = _local_dt(date.ms)
        return "%04d-%02d-%02d" % (dt.year, dt.month, dt.day)

    def _to_locale_time_string(this, args):
        date = conv(this)
        dt = _local_dt(date.ms)
        return "%02d:%02d:%02d" % (dt.hour, dt.minute, dt.second)

    def _to_utc_string(this, args):
        date = conv(this)
        if isinstance(date.ms, float) and math.isnan(date.ms):
            return "NaN"
        dt = _to_utc_dt(date.ms)
        return "%s, %02d %s %04d %02d:%02d:%02d GMT" % (
            _WEEKDAYS[(dt.weekday() + 1) % 7], dt.day, _MONTHS[dt.month - 1],
            dt.year, dt.hour, dt.minute, dt.second)

    def _to_json(this, args):
        # ES5: the string, NOT a quoted literal - JSON.stringify quotes it.
        # An invalid date serialises to null.
        date = conv(this)
        if isinstance(date.ms, float) and math.isnan(date.ms):
            return NULL
        return _to_iso_string(this, args)

    def _to_iso_string(this, args):
        date = conv(this)
        if isinstance(date.ms, float) and math.isnan(date.ms):
            raise JSError(rt.range_error("Date.prototype.toISOString: invalid time value"))
        dt = _to_utc_dt(date.ms)
        year = dt.year
        if year < 0 or year > 9999:
            raise JSError(rt.range_error("Date.prototype.toISOString: invalid time value"))
        return "%04d-%02d-%02dT%02d:%02d:%02d.%03dZ" % (
            year, dt.month, dt.day, dt.hour, dt.minute, dt.second,
            dt.microsecond // 1000)

    def _get_timezone_offset(this, args):
        date = conv(this)
        dt = _local_dt(date.ms)
        offset = -time.timezone if dt.timetuple().tm_isdst <= 0 else -time.altzone
        return -offset // 60

    def _make_setter(names, utc):
        """Build a ``setXxx`` method with ECMAScript overflow normalisation."""
        def setter(this, args):
            date = conv(this)
            is_nan = isinstance(date.ms, float) and math.isnan(date.ms)
            if utc:
                base = _to_utc_dt(0 if is_nan else date.ms)
                tz = datetime.timezone.utc
            else:
                base = _local_dt(0 if is_nan else date.ms)
                tz = None
            parts = {
                "year": base.year, "month": base.month - 1, "day": base.day,
                "hour": base.hour, "minute": base.minute, "second": base.second,
                "millisecond": base.microsecond // 1000,
            }
            for index, key in enumerate(names):
                if index < len(args) and args[index] is not UNDEFINED:
                    parts[key] = to_integer(args[index])
            year = parts["year"] + parts["month"] // 12
            month = parts["month"] % 12
            dt = datetime.datetime(year, month + 1, 1, tzinfo=tz)
            dt += datetime.timedelta(days=parts["day"] - 1, hours=parts["hour"],
                                     minutes=parts["minute"], seconds=parts["second"],
                                     milliseconds=parts["millisecond"])
            date.ms = _naive_ms(dt)
            return date.ms
        return setter

    def _set_time(this, args):
        date = conv(this)
        date.ms = to_number(args[0] if args else float("nan"))
        return date.ms

    methods = {
        "getTime": (_get_time, 0),
        "valueOf": (_value_of, 0),
        "toString": (_to_string, 0),
        "toDateString": (_to_date_string, 0),
        "toTimeString": (_to_time_string, 0),
        "toLocaleString": (_to_locale_string, 0),
        "toLocaleDateString": (_to_locale_date_string, 0),
        "toLocaleTimeString": (_to_locale_time_string, 0),
        "toUTCString": (_to_utc_string, 0),
        "toGMTString": (_to_utc_string, 0),
        "toISOString": (_to_iso_string, 0),
        "toJSON": (_to_json, 0),
        "getTimezoneOffset": (_get_timezone_offset, 0),
        "setTime": (_set_time, 1),
    }
    for name, (fn, length) in methods.items():
        proto.define(name, NativeFunction(fn, rt, name, length), DONT_ENUM)

    date_getters = {
        "getFullYear": (lambda d: d.year, 0),
        "getYear": (lambda d: d.year - 1900, 0),
        "getMonth": (lambda d: d.month - 1, 0),
        "getDate": (lambda d: d.day, 0),
        "getDay": (lambda d: (d.weekday() + 1) % 7, 0),
        "getHours": (lambda d: d.hour, 0),
        "getMinutes": (lambda d: d.minute, 0),
        "getSeconds": (lambda d: d.second, 0),
        "getMilliseconds": (lambda d: d.microsecond // 1000, 0),
    }
    for name, (fn, length) in date_getters.items():
        proto.define(name, NativeFunction(getter(fn), rt, name, length), DONT_ENUM)

    utc_getters = {
        "getUTCFullYear": (lambda d: d.year, 0),
        "getUTCMonth": (lambda d: d.month - 1, 0),
        "getUTCDate": (lambda d: d.day, 0),
        "getUTCDay": (lambda d: (d.weekday() + 1) % 7, 0),
        "getUTCHours": (lambda d: d.hour, 0),
        "getUTCMinutes": (lambda d: d.minute, 0),
        "getUTCSeconds": (lambda d: d.second, 0),
        "getUTCMilliseconds": (lambda d: d.microsecond // 1000, 0),
    }
    for name, (fn, length) in utc_getters.items():
        proto.define(name, NativeFunction(utc_getter(fn), rt, name, length), DONT_ENUM)

    proto.define("setFullYear", NativeFunction(_make_setter(("year", "month", "day"), False), rt, "setFullYear", 3), DONT_ENUM)
    proto.define("setYear", NativeFunction(_make_setter(("year",), False), rt, "setYear", 1), DONT_ENUM)
    proto.define("setMonth", NativeFunction(_make_setter(("month", "day"), False), rt, "setMonth", 2), DONT_ENUM)
    proto.define("setDate", NativeFunction(_make_setter(("day",), False), rt, "setDate", 1), DONT_ENUM)
    proto.define("setHours", NativeFunction(_make_setter(("hour", "minute", "second", "millisecond"), False), rt, "setHours", 4), DONT_ENUM)
    proto.define("setMinutes", NativeFunction(_make_setter(("minute", "second", "millisecond"), False), rt, "setMinutes", 3), DONT_ENUM)
    proto.define("setSeconds", NativeFunction(_make_setter(("second", "millisecond"), False), rt, "setSeconds", 2), DONT_ENUM)
    proto.define("setMilliseconds", NativeFunction(_make_setter(("millisecond",), False), rt, "setMilliseconds", 1), DONT_ENUM)
    proto.define("setUTCFullYear", NativeFunction(_make_setter(("year", "month", "day"), True), rt, "setUTCFullYear", 3), DONT_ENUM)
    proto.define("setUTCMonth", NativeFunction(_make_setter(("month", "day"), True), rt, "setUTCMonth", 2), DONT_ENUM)
    proto.define("setUTCDate", NativeFunction(_make_setter(("day",), True), rt, "setUTCDate", 1), DONT_ENUM)
    proto.define("setUTCHours", NativeFunction(_make_setter(("hour", "minute", "second", "millisecond"), True), rt, "setUTCHours", 4), DONT_ENUM)
    proto.define("setUTCMinutes", NativeFunction(_make_setter(("minute", "second", "millisecond"), True), rt, "setUTCMinutes", 3), DONT_ENUM)
    proto.define("setUTCSeconds", NativeFunction(_make_setter(("second", "millisecond"), True), rt, "setUTCSeconds", 2), DONT_ENUM)
    proto.define("setUTCMilliseconds", NativeFunction(_make_setter(("millisecond",), True), rt, "setUTCMilliseconds", 1), DONT_ENUM)

    def Date_ctor(this, args):
        return _to_string(_Date_from_args(args, rt), [])

    def Date_new(args):
        return _Date_from_args(args, rt)

    ctor = NativeFunction(Date_ctor, rt, "Date", 7, ctor=Date_new)
    ctor.define("prototype", proto, DONT_ENUM)
    proto.define("constructor", ctor, DONT_ENUM)

    def _date_parse(this, args):
        return _parse_date(js_to_string(args[0] if args else UNDEFINED))

    def _date_utc(this, args):
        values = [to_number(a) for a in args]
        while len(values) < 7:
            values.append(1 if len(values) == 2 else 0)
        ms = _make_time(values[0], values[1], values[2], values[3], values[4], values[5], values[6])
        # _make_time builds local time; re-interpret the same wall clock as UTC.
        if isinstance(ms, float) and math.isnan(ms):
            return ms
        dt = datetime.datetime(int(values[0]) if values[0] > 99 else int(values[0]) + 1900,
                               int(values[1]) % 12 + 1, 1)
        dt = dt.replace(hour=0, minute=0, second=0, microsecond=0)
        dt += datetime.timedelta(days=int(values[2]) - 1, hours=int(values[3]),
                                 minutes=int(values[4]), seconds=int(values[5]),
                                 milliseconds=int(values[6]))
        return dt.replace(tzinfo=datetime.timezone.utc).timestamp() * 1000.0

    ctor.define("parse", NativeFunction(_date_parse, rt, "parse", 1), DONT_ENUM)
    ctor.define("UTC", NativeFunction(_date_utc, rt, "UTC", 7), DONT_ENUM)
    ctor.define("now", NativeFunction(lambda this, args: _now_ms(), rt, "now", 0), DONT_ENUM)
    rt.set_global("Date", ctor)
    rt.date_constructor = ctor


def _Date_from_args(args, rt):
    if not args:
        return JSDate(_now_ms(), rt)
    if len(args) == 1:
        value = args[0]
        if isinstance(value, JSDate):
            return JSDate(value.ms, rt)
        if isinstance(value, str):
            return JSDate(_parse_date(value), rt)
        return JSDate(to_number(value), rt)
    values = [to_number(a) for a in args]
    while len(values) < 7:
        values.append(1 if len(values) == 2 else 0)
    return JSDate(_make_time(values[0], values[1], values[2], values[3],
                             values[4], values[5], values[6]), rt)
