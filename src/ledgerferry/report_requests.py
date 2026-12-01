#!/usr/bin/env python3
"""The report plan: which periods, which columns, which basis, which request.

`reports.py` says *what* to ask for -- the 93 types, the request that carries
each, its period scheme, its bases, its children -- and deliberately builds
nothing. This module is the other half: it turns that registry into the
concrete requests a run sends, and nothing here decides *whether* a type is
asked for.

Six things live here, in this order:

  1. **The fiscal calendar.** `Company.FirstMonthFiscalYear` decides where a
     fiscal year starts: with February, a fiscal year runs 1 February through
     31 January and is named by the calendar year it STARTS in. Every month,
     every fiscal-year boundary and every as-of date is derived from that one
     value; nothing is hard-coded, and a missing or unknown value raises
     instead of quietly meaning January.
  2. **The fiscal-year verification hook.** The naming convention above is a
     convention, not a measurement, and getting it wrong shifts hundreds of
     requests by a year in silence. So QuickBooks' own words are read back: a
     `ReportRet` carries `ReportTitle`, `ReportSubtitle` and per-column
     `ColDesc`/`ColTitle`, and QuickBooks writes the period into the subtitle
     in prose. `verify_fiscal_year()` compares what it says with what was
     planned; `plan()` refuses to plan without a passing verdict.
  3. **The column plan and the R5 probe.** `IncludeColumn` is one global
     element with 75 values shared by five request groups. Which of them a
     given report type accepts is QuickBooks' answer, not the schema's, so it
     is MEASURED: one request per type over a busy month of its own records
     carrying every candidate, the column QuickBooks names dropped on a
     refusal, and an accepted answer whose column map does not hold narrowed
     until it does. One request per slice carrying all accepted columns --
     never one request per column.
  4. **The request builders.** Child order comes from
     `reports.REQUEST_CHILD_ORDER`, which is read out of
     `qbxmlops180.xsd` + `qbxml180.xsd` and re-derived in the suite: QuickBooks
     rejects a request whose children are out of sequence, whole, and a
     rejected request loses that report.
  5. **The sub-slice ladder.** A slice QuickBooks answers with a parse error
     or a size/memory status is asked again in finer grains -- months, then
     weeks cut at the month boundary, then days, three levels at most and a
     day is the floor. It is period arithmetic, so it lives here; WHICH
     failures may trigger it is a QuickBooks fact and lives in `extract.py`
     next to the status codes.
  6. **The two single requests a run sends before the plan**: the fiscal-year
     verification (a budget request, the only group that takes a `FiscalYear`
     instead of a date range, so QuickBooks' own subtitle says what that
     fiscal year means) and the R5 probe's requests per type.

`DisplayReport` is never emitted, in any form: a QuickBooks window on screen
makes the next SDK call fail with 0x80040414 (a modal dialog is showing).
`report_element()` refuses the tag outright rather than relying on no caller
asking for it.

No QuickBooks, no COM, no network, no filesystem. Everything in here is
arithmetic over `reports.py` plus string building, which is what makes the
plan reviewable against Intuit's schema alone.
"""

import calendar as _calendar
import collections
import datetime
import re
from xml.sax.saxutils import escape

from ledgerferry import crosscheck
from ledgerferry import reports
from ledgerferry.qbxml import query_body

# ---------------------------------------------------------------------------
# 1. The fiscal calendar
# ---------------------------------------------------------------------------

# Month name -> number, from the standard library rather than a typed list:
# qbXML's FirstMonthFiscalYear is an enumeration of the English month names,
# which is exactly what `calendar.month_name` holds (index 0 is empty).
MONTH_NUMBERS = {name: number for number, name
                 in enumerate(_calendar.month_name) if name}

# The first month assumed when the Company record cannot be read: QuickBooks'
# own default fiscal year is the calendar year. It is only an assumption, and
# every place that uses it says so (the manifest's `first_month_source` is
# `assumed_default`, the plan line says "assumed"); a real run reads
# `Company.FirstMonthFiscalYear`, `calendar_from_company()` raises on a
# missing or unknown value, and the grid is verified against QuickBooks' own
# fiscal-year subtitle either way.
FIRST_MONTH_FISCAL_YEAR_ASSUMED = "January"
FIRST_MONTH_FIELD = "FirstMonthFiscalYear"

_DATE_RE = re.compile(r"\A\d{4}-\d{2}-\d{2}\Z")
_YEAR_RE = re.compile(r"\A\d{4}\Z")


class PlanError(Exception):
    """The plan is not buildable as asked. Never a QuickBooks problem."""


class FiscalYearUnverified(PlanError):
    """The fiscal-year convention was not confirmed, so nothing is planned.
    The run records `fiscal_year_unverified` in `unverified` and exits
    non-zero; it does NOT fall back to a guess."""


def _last_day(year, month):
    return _calendar.monthrange(year, month)[1]


def _iso(value):
    return value.isoformat()


class FiscalCalendar(collections.namedtuple(
        "FiscalCalendar", "first_month first_fy last_fy")):
    """The FY-aligned month grid, derived from one month number.

    `first_month` is the calendar month a fiscal year starts in (2 for
    February), and a fiscal year is named by the calendar year it STARTS in --
    the convention the fiscal-year verification checks against QuickBooks' own
    subtitle.

    `first_fy`/`last_fy` come from the extraction's own year labels, not from
    a constant: the records are read over a widened calendar-year range
    (`extract.overall_years()`, SLICE_WIDEN_YEARS), and the FY-aligned image
    of that range is the grid, 12 months per FY. The grid is a strict superset
    of the span the records really occupy, which is what `covers()` checks and
    what makes the one month the read range has and this grid lacks
    provably empty rather than merely unlikely.
    """

    @classmethod
    def from_month_name(cls, month_name, first_fy, last_fy):
        """A calendar from the month NAME qbXML uses, e.g. "February"."""
        number = MONTH_NUMBERS.get(str(month_name))
        if number is None:
            raise PlanError(
                "%s is not one of qbXML's twelve month names, so the fiscal "
                "year cannot be derived; it is never assumed to be January"
                % (str(month_name)[:20] or "an empty value"))
        return cls(first_month=number, first_fy=int(first_fy),
                   last_fy=int(last_fy))

    # -- fiscal years ---------------------------------------------------
    def fy_years(self):
        if self.last_fy < self.first_fy:
            raise PlanError("the last fiscal year is before the first")
        return tuple(range(self.first_fy, self.last_fy + 1))

    def fy_start(self, year):
        return datetime.date(int(year), self.first_month, 1)

    def fy_end(self, year):
        """The last day of the fiscal year that STARTS in `year`.

        One month before the next fiscal year starts, so a January first
        month gives the calendar year itself and February gives 31 January of
        the following year -- the convention the verification checks.
        """
        month = self.first_month - 1 or 12
        end_year = int(year) + (1 if self.first_month > 1 else 0)
        return datetime.date(end_year, month, _last_day(end_year, month))

    def fy_period(self, year):
        """(from, to) as ISO strings for the fiscal year named `year`."""
        return _iso(self.fy_start(year)), _iso(self.fy_end(year))

    def fy_of(self, date_value):
        """Which fiscal year a date falls in."""
        date_value = _as_date(date_value)
        return date_value.year - (1 if date_value.month < self.first_month
                                  else 0)

    # -- the grids ------------------------------------------------------
    def months(self):
        """((label, from, to), ...) for every month of the grid, in order.

        12 per fiscal year, so twelve of them sum into exactly one FY -- the
        reason the grid is FY-aligned rather than calendar-aligned.
        """
        out = []
        for year in self.fy_years():
            for offset in range(12):
                month = self.first_month + offset
                calendar_year = year + (month - 1) // 12
                month = (month - 1) % 12 + 1
                out.append((
                    "m%04d%02d" % (calendar_year, month),
                    _iso(datetime.date(calendar_year, month, 1)),
                    _iso(datetime.date(calendar_year, month,
                                       _last_day(calendar_year, month)))))
        return tuple(out)

    def quarters(self):
        """((label, from, to), ...) for every fiscal quarter of the grid.

        Three consecutive months of `months()`, starting with each fiscal
        year's first month, so four quarters sum into exactly one FY and the
        quarters partition the month grid. Labelled by the first month,
        `q<YYYY><MM>`.
        """
        months = self.months()
        return tuple(("q" + months[index][0][1:], months[index][1],
                      months[index + 2][2])
                     for index in range(0, len(months), 3))

    def fy_ends(self):
        return tuple(self.fy_end(year) for year in self.fy_years())

    def as_of_dates(self, today=None):
        """((label, date), ...): every fiscal-year end, plus today.

        The aging and inventory grids are asked "as of each FY end and
        today". `today` is a parameter and not a call to the clock, so a plan
        is reproducible from its own manifest.
        """
        out = [("asof%s" % end.strftime("%Y%m%d"), end)
               for end in self.fy_ends()]
        today = _as_date(today or datetime.date.today())
        label = "asof%s" % today.strftime("%Y%m%d")
        if label not in {name for name, _date in out}:
            out.append((label, today))
        return tuple(out)

    def span(self):
        """(from, to): the first day and the last day of the whole grid."""
        return (_iso(self.fy_start(self.first_fy)),
                _iso(self.fy_end(self.last_fy)))

    def covers(self, min_date, max_date):
        """True when the grid contains the whole measured record span.

        The safety property behind the month count: a record outside the grid
        is a record no monthly slice ever asks for.
        """
        first, last = self.span()
        return first <= str(min_date) and str(max_date) <= last


def _as_date(value):
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    if isinstance(value, str) and _DATE_RE.match(value):
        return datetime.date(int(value[:4]), int(value[5:7]), int(value[8:10]))
    raise PlanError("not a date: %s" % str(value)[:20])


def calendar_from_company(record, first_fy, last_fy):
    """A FiscalCalendar from an extracted Company record.

    The field is read, never assumed: a silent January would invalidate the
    per-FY plan without anything failing. A
    record without the field raises, and so does a value qbXML does not
    define.
    """
    value = None
    if isinstance(record, dict):
        value = record.get(FIRST_MONTH_FIELD)
        if value is None and isinstance(record.get("data"), dict):
            value = record["data"].get(FIRST_MONTH_FIELD)
    if not isinstance(value, str) or not value.strip():
        raise PlanError(
            "the Company record carries no %s, so the fiscal year is unknown; "
            "it is never assumed to be January" % FIRST_MONTH_FIELD)
    return FiscalCalendar.from_month_name(value.strip(), first_fy, last_fy)


# ---------------------------------------------------------------------------
# 2. QuickBooks' own words about the fiscal year
# ---------------------------------------------------------------------------

# The reason key a failed verification records in `manifest.json ->
# unverified`, which makes the run exit non-zero (extract.UNVERIFIED_REASONS).
UNVERIFIED_REASON = "fiscal_year_unverified"

_MONTHS = "|".join(sorted(MONTH_NUMBERS, key=len, reverse=True))
# The four subtitle shapes QuickBooks writes for a budget request:
#   "February 2020 through January 2021"      a whole fiscal year, by month
#   "As of January 31, 2021"                  a balance report's as-of date
#   "February 1 through June 15, 2026"        the fiscal year IN PROGRESS,
#                                             truncated at the run date
#   "As of June 15, 2026"                     the same, as an as-of date
# The fourth form matters: QuickBooks truncates only the FY containing the
# run date (later fiscal years come back whole), so a strict equality check
# would call the current fiscal year a convention mismatch and refuse the
# plan.
_AS_OF_RE = re.compile(
    r"\AAs of (?P<m>%s) (?P<d>\d{1,2}),\s+(?P<y>\d{4})\Z" % _MONTHS)
_MONTH_RANGE_RE = re.compile(
    r"\A(?P<m1>%s)\s+(?P<y1>\d{4}) through (?P<m2>%s)\s+(?P<y2>\d{4})\Z"
    % (_MONTHS, _MONTHS))
_DAY_RANGE_SHORT_RE = re.compile(
    r"\A(?P<m1>%s) (?P<d1>\d{1,2}) through (?P<m2>%s) (?P<d2>\d{1,2}),"
    r"\s+(?P<y>\d{4})\Z" % (_MONTHS, _MONTHS))
_DAY_RANGE_FULL_RE = re.compile(
    r"\A(?P<m1>%s) (?P<d1>\d{1,2}),\s+(?P<y1>\d{4}) through (?P<m2>%s) "
    r"(?P<d2>\d{1,2}),\s+(?P<y2>\d{4})\Z" % (_MONTHS, _MONTHS))

FiscalYearVerdict = collections.namedtuple(
    "FiscalYearVerdict", "ok reason planned reported")
"""The result of reading QuickBooks' own subtitle.

It carries dates and a reason KEY only, never QuickBooks' text: the verdict
goes into `manifest.json` and onto stdout, and nothing from a response may
reach either (no record content is ever written there).
"""


def subtitle_of(source):
    """The `ReportSubtitle` text of a response, or None.

    Takes what a caller has: the `to_json` payload of a `ReportRet` (or the
    `{"ret": ..., "data": ...}` wrapper the extractor stores), an
    ElementTree element, or the subtitle string itself. An element that is
    present but empty counts as absent -- `to_json` renders `<ReportSubtitle/>`
    as "" and an empty one as {} -- because an empty subtitle verifies
    nothing.
    """
    value = None
    if isinstance(source, str):
        value = source
    elif isinstance(source, dict):
        value = source.get("ReportSubtitle")
        if value is None and isinstance(source.get("data"), dict):
            value = source["data"].get("ReportSubtitle")
        if isinstance(value, dict):          # an element with no text
            value = value.get("#text")
    elif hasattr(source, "findtext"):        # an ElementTree element
        value = source.findtext("ReportSubtitle")
    if not isinstance(value, str) or not value.strip():
        return None
    return " ".join(value.split())


def subtitle_period(subtitle):
    """(from, to) as ISO strings for a subtitle, or None if unrecognised.

    `from` is None for an "As of ..." subtitle, which names only the end of
    the period -- that is not a mismatch, it is a balance report saying what
    a balance report says.
    """
    if not isinstance(subtitle, str):
        return None
    text = " ".join(subtitle.split())
    match = _AS_OF_RE.match(text)
    if match:
        return None, _iso(datetime.date(
            int(match.group("y")), MONTH_NUMBERS[match.group("m")],
            int(match.group("d"))))
    match = _MONTH_RANGE_RE.match(text)
    if match:
        start_year, start_month = (int(match.group("y1")),
                                   MONTH_NUMBERS[match.group("m1")])
        end_year, end_month = (int(match.group("y2")),
                               MONTH_NUMBERS[match.group("m2")])
        return (_iso(datetime.date(start_year, start_month, 1)),
                _iso(datetime.date(end_year, end_month,
                                   _last_day(end_year, end_month))))
    match = _DAY_RANGE_SHORT_RE.match(text)
    if match:
        year = int(match.group("y"))
        return (_iso(datetime.date(year, MONTH_NUMBERS[match.group("m1")],
                                   int(match.group("d1")))),
                _iso(datetime.date(year, MONTH_NUMBERS[match.group("m2")],
                                   int(match.group("d2")))))
    match = _DAY_RANGE_FULL_RE.match(text)
    if match:
        return (_iso(datetime.date(int(match.group("y1")),
                                   MONTH_NUMBERS[match.group("m1")],
                                   int(match.group("d1")))),
                _iso(datetime.date(int(match.group("y2")),
                                   MONTH_NUMBERS[match.group("m2")],
                                   int(match.group("d2")))))
    return None


def verify_fiscal_year(source, planned, today=None):
    """Did QuickBooks report the period we planned for this fiscal year?

    `source` is a report response (see `subtitle_of`), `planned` the
    (from, to) ISO pair this run computed for that fiscal year. The one
    accepted difference is the fiscal year IN PROGRESS, which QuickBooks
    truncates at the run date (later fiscal years come back whole).

    Returns a verdict; the caller decides. `plan()` refuses to plan on a
    verdict that is not ok, and the run records `UNVERIFIED_REASON` and exits
    non-zero -- never a silent fall back to January.
    """
    planned_from, planned_to = (str(planned[0]), str(planned[1]))
    for value in (planned_from, planned_to):
        if not _DATE_RE.match(value):
            raise PlanError("the planned period must be two YYYY-MM-DD dates")
    def verdict(ok, reason, reported=(None, None)):
        return FiscalYearVerdict(ok=ok, reason=reason,
                                 planned=(planned_from, planned_to),
                                 reported=reported)

    subtitle = subtitle_of(source)
    if subtitle is None:
        return verdict(False, "fy_subtitle_absent")
    period = subtitle_period(subtitle)
    if period is None:
        return verdict(False, "fy_subtitle_unparsed")
    reported_from, reported_to = period
    if reported_from is not None and reported_from != planned_from:
        return verdict(False, "fy_start_mismatch", period)
    if reported_to != planned_to:
        today = _iso(_as_date(today or datetime.date.today()))
        in_progress = planned_from <= today <= planned_to
        if not (in_progress and reported_to == today):
            return verdict(False, "fy_end_mismatch", period)
        return verdict(True, None, period)
    return verdict(True, None, period)


# Did QuickBooks honour the modified-date window?
#
# An event-dated report's subtitle names the window it really answered over:
# "Entered/Last Modified March 2020" for the month asked, "Entered/Last
# Modified April 27, 2020" for the day asked, and today's date for a
# `ReportPeriod` request it ignored. A response whose subtitle names another
# window than the request's is an answer to a question nobody asked, and rows
# in it would pass the emptiness gate.
MODIFIED_SUBTITLE_PREFIX = "Entered/Last Modified"
_MONTH_ONLY_RE = re.compile(r"\A(?P<m>%s)\s+(?P<y>\d{4})\Z" % _MONTHS)
_DAY_ONLY_RE = re.compile(
    r"\A(?P<m>%s) (?P<d>\d{1,2}),\s+(?P<y>\d{4})\Z" % _MONTHS)

# The verdicts a `window_check` carries (sidecar and manifest keys, never
# QuickBooks' text).
WINDOW_OK = "ok"
WINDOW_OTHER = "other_window"
WINDOW_UNREADABLE = "unreadable"


def modified_subtitle_window(subtitle):
    """(from, to) ISO dates an "Entered/Last Modified ..." subtitle names, or
    None when it is not that shape: a whole month ("January 2016"), one day
    ("April 27, 2018") or the two range spellings `subtitle_period` reads.
    Nothing is guessed: any other text is None."""
    if not isinstance(subtitle, str):
        return None
    text = " ".join(subtitle.split())
    if not text.startswith(MODIFIED_SUBTITLE_PREFIX):
        return None
    rest = text[len(MODIFIED_SUBTITLE_PREFIX):].strip()
    match = _MONTH_ONLY_RE.match(rest)
    if match:
        year, month = int(match.group("y")), MONTH_NUMBERS[match.group("m")]
        return (_iso(datetime.date(year, month, 1)),
                _iso(datetime.date(year, month, _last_day(year, month))))
    match = _DAY_ONLY_RE.match(rest)
    if match:
        day = _iso(datetime.date(int(match.group("y")),
                                 MONTH_NUMBERS[match.group("m")],
                                 int(match.group("d"))))
        return day, day
    period = subtitle_period(rest)
    if period is None or period[0] is None:
        return None
    return period


def modified_window_check(planned, source, today=None):
    """`WINDOW_OK`, `WINDOW_OTHER` or `WINDOW_UNREADABLE` for one response of
    an event-dated report, or None when the report is not one (or the answer
    carries no report at all). `source` is the response (see `subtitle_of`).

    The one accepted difference is the window that contains today, which
    QuickBooks may cut at the run date, like the fiscal year in progress.
    An absent or unparseable subtitle is `WINDOW_UNREADABLE`: it is named,
    never read as agreement and never guessed at."""
    if date_axis(planned) != reports.DATE_AXIS_MODIFIED or source is None:
        return None
    subtitle = subtitle_of(source)
    window = modified_subtitle_window(subtitle) if subtitle else None
    if window is None:
        return WINDOW_UNREADABLE
    planned_from, planned_to = str(planned.from_date), str(planned.to_date)
    if window == (planned_from, planned_to):
        return WINDOW_OK
    today = _iso(_as_date(today or datetime.date.today()))
    if (window == (planned_from, today)
            and planned_from <= today < planned_to):
        return WINDOW_OK
    return WINDOW_OTHER


# ---------------------------------------------------------------------------
# 3. The R5 probe: the column plan, measured rather than predicted
# ---------------------------------------------------------------------------

# How many requests one type's bisect may spend after the full-set request
# was refused. This is the STRUCTURAL maximum, not a number somebody chose:
# `accepted_columns` drops the column QuickBooks itself names and asks again,
# so every request after the first removes at least one candidate. The search
# cannot take more than `len(candidates)` requests, and a ceiling at that
# value can never cut a CONVERGING search short.
#
# That property is the whole point. A smaller ceiling against a halving search
# (worst case 2n-1 = 149 requests for 75 candidates) would end many types'
# searches with an EMPTY accepted column set, i.e. every slice of `Journal`,
# `AuditTrail`, `TxnListByDate`, `CheckDetail`, the aging reports, the time
# reports and the payroll detail reports would be read with no `IncludeColumn`
# child at all -- without the `TxnID` the whole GL cross-check keys on.
# Raising the budget is no answer either: the worst case adds up over every
# type that declares `IncludeColumn`. The shape of the search is what is
# bounded, not its budget.
#
# So `bounded` means exactly one thing: QuickBooks refused and named nothing
# this code could act on. It never means "ran out".
PROBE_REQUEST_BUDGET = 75

ProbeRefusal = collections.namedtuple(
    "ProbeRefusal", "code elements values message")
"""One refusal of a probe request, as `send` must answer it.

`code`      QuickBooks' status code.
`elements`  the element names its message quoted (3151's element, 3152's
            carrier), already through `QBStatus`' two gates.
`values`    the enumerated values its message quoted (3152's value).
`message`   the REDACTED message (`QBStatus.status_message`). Stored per
            refusal, because a code alone does not say what it MEANT: a 3262
            that names nothing is, per ProGuide page 114, a company file
            without a payroll subscription, which only the message makes
            visible.
"""

ProbeResult = collections.namedtuple(
    "ProbeResult",
    "accepted requests bounded independent dropped elements codes messages "
    "excluded excluded_reason feature_gap integrity broken "
    "periods value_checked confirmed required_broken trace not_offered "
    "empties_report", defaults=(None, (), 1, None, None, (), (), (), ()))
"""What one type's column probe measured.

`accepted`    the columns QuickBooks accepted, in candidate order. Every
              member was in the set QuickBooks accepted on the LAST request,
              so the set itself is measured and not a union of groups.
`requests`    how many requests it cost.
`bounded`     True when the search stopped without an acceptance, meaning
              QuickBooks refused and named no candidate column this code
              could drop (an unparseable message, or a refusal about a
              different child). `accepted` is then empty, and
              `extract.UNMEASURED_COLUMN_KEYS` makes it loud.
`independent` always True, kept for the manifest's readers: the accepted
              set is one set QuickBooks accepted, so there is no union to
              confirm and no per-column independence to assume.
`dropped`     the columns QuickBooks named as invalid, in the order it named
              them: a direct measurement of which columns a type does not
              accept.
`elements`    every element name a refusal named that is NOT a candidate
              column, e.g. a report child the type does not accept at all
              (`Journal`'s `ReportPostingStatusFilter`). This is the
              per-type child-validity oracle, at one request.
`codes`       the status codes the refusals carried, in order.
`messages`    the REDACTED message of every refusal, in the same order as
              `codes`, so a code is never recorded without its words.
`excluded`    the candidate columns that were never asked for, because
              Intuit documents them as needing a capability this run
              MEASURED as absent (`reports.RESTRICTED_COLUMNS`). Page 114's
              rule is that one such column fails the ENTIRE request, so
              leaving it out keeps the other columns askable.
`excluded_reason`
              why, as a reason key plus the capabilities it names, or None
              when nothing was excluded -- so an accepted set that is
              missing a column is never silent about the cause.
`feature_gap` the status code when QuickBooks refused the type WHOLE for a
              fact about the company file (`reports.REFUSAL_CODE_CLASSES`
              class `feature_gap`: 3250, 3262) and named nothing this code
              could drop, else None. That is a finished measurement, not an
              unfinished one: on a file with no payroll subscription the
              payroll detail types refuse 3262 with no `IncludeColumn` at
              all, so there is no column set to measure, and calling it
              `bounded` would mark every such file as permanently failing.
              `accepted` then holds the candidates the type was still asked
              with, so its slices go out in the same shape and QuickBooks'
              answer per slice is recorded. A file WITH payroll is measured
              normally, because the probe is never refused this way.
`integrity`   what the accepted set's COLUMN MAP measured. One of
              `PROBE_INTEGRITY` -- `integral` (the first accepted request
              mapped exactly: it declared every requested column plus
              `Blank`, and no value clashed), `converged` (it did not, and
              the set was narrowed to one that does) -- or None when the
              search ended on a refusal, or `send` answered a bare `None` (a
              sender that judges no response; the extractor's never does).
`broken`      the requested columns left out because the map broke with
              them (`column_map_broken`), in candidate order. A requested
              column QuickBooks accepts and declares no `ColDesc` for lands
              here too: an answer is integral only when it declares exactly
              the requested columns plus `Blank`, so such a column breaks
              the map by the declared-set rule.
`periods`     how many probe periods were asked before an answer had rows.
`value_checked` True when the answers the result rests on had rows, so the
              value guard had cells to check; False when no probe period had
              a row and the result rests on the declared-set rule alone
              (`no_rows` in the manifest -- provisional, NOT unmeasured:
              every slice's own check is the guard); None when no answer was
              judged (a refusal, a feature gap, nothing to ask).
`confirmed`   True when the converged set, asked once more over the
              busiest month (`confirm`), mapped there too; False when it did
              not and the set was converged again over that month (or the
              confirmation was refused: then `bounded`, nothing accepted);
              `CONFIRMATION_DIED` when its request died with the session
              (the converged set is kept, unconfirmed);
              None when no confirmation was asked (no other month, nothing
              accepted, no answer judged).
`required_broken`
              the columns the completeness proofs read
              (`crosscheck.READ_COLUMNS`) that QuickBooks accepted and that
              did not map even with the proof columns alone, or that the
              convergence labelled `not_offered` / `empties_report`. They
              are never dropped silently: such a type is unmeasured and
              loud (`extract.UNMEASURED_COLUMN_KEYS`), by name.
`not_offered`, `empties_report`
              columns the convergence left out because
              QuickBooks silently ignored them (the report does not offer
              them), and columns whose addition to a set already seen to map
              made QuickBooks refuse or answer no row (`Name=code` when it
              refused). Neither throws the measured set away.
`trace`       one dict per request the search sent, counts and schema
              names only (`probe_trace_entry`): what was asked, what came
              back declared, which requested columns were missing, which
              columns a value clashed under, or the refusal's code. It
              makes the convergence reconstructable from the manifest.
"""

# The integrity outcomes, as `ProbeResult.integrity` spells them. The third,
# `no_blank`: every answer the search received declared exactly the requested
# columns and no `Blank` -- consistently a layout without the `Blank` column,
# accepted as measured and named as such (the type's slices are then checked
# without `Blank`, `crosscheck.column_map`).
NO_BLANK = "no_blank"
# `ProbeResult.confirmed` when the confirmation died with the session -- the
# converged set is kept, unconfirmed.
CONFIRMATION_DIED = "died"
PROBE_INTEGRITY = ("integral", "converged", NO_BLANK)
# How many probe periods a type may be asked over before the probe settles
# for a zero-row answer (`value_checked` False, `probe_periods`): the three
# quietest months of the type's kind that hold a record.
# The confirmation month (`probe_confirmation_period`) is asked on top.
PROBE_PERIODS = 3

ProbeAnswer = collections.namedtuple(
    "ProbeAnswer", "rows declared integral undeclared contradicting "
    "blank_only missing clashing", defaults=(False, (), ()))
"""One ACCEPTED probe request, as `send` answers it.

`rows`          the response's `DataRow` count (`crosscheck.ColumnMap`).
`declared`      the `ColType`s its `ColDesc`s declared.
`integral`      whether its column map held (`crosscheck.column_map`).
`undeclared`, `contradicting`
                the map's two failure counts, kept for the record.
`blank_only`    True when the ONLY thing wrong is the missing `Blank`
                column: every requested column declared, nothing else
                declared, no undeclared cell, no contradicting value, the
                structure whole. A layout QuickBooks
                answers this way on every request is a layout with no
                `Blank` (`NO_BLANK`), not a broken map.
`missing`, `clashing`
                the map's requested-but-undeclared columns and its
                per-column clash counts (`crosscheck.ColumnMap`), for the
                trace.
"""


def probe_trace_entry(columns, answer):
    """One request of R5's probe as the manifest records it.

    Counts and schema names only: the requested and declared counts, the
    requested columns the answer did not declare, the columns a value
    clashed under (`<ColType>=<count>`), the rows, whether it mapped -- or
    the refusal's status code."""
    entry = {"requested": len(columns)}
    if isinstance(answer, ProbeAnswer):
        entry.update(declared=len(answer.declared), rows=answer.rows,
                     integral=bool(answer.integral),
                     missing=list(answer.missing or ()),
                     clashing=list(answer.clashing or ()))
    elif answer is not None:
        entry["refused"] = ProbeRefusal(*answer).code
    return entry

# Why a restricted column was excluded. Two keys, because the two cases carry
# different weight: `measured_before_probe` is a capability the run had
# already measured as absent when the probe started (no probe request was
# spent on it), and `measured_by_probe` is the fallback -- the probe itself
# was answered with a capability's own status code and nothing this code could
# drop, so it dropped that capability's columns and asked again.
EXCLUDED_BEFORE_PROBE = "measured_before_probe"
EXCLUDED_BY_PROBE = "measured_by_probe"
# A column QuickBooks was MEASURED to answer with a status code for this
# one type (`reports.MEASURED_COLUMN_REFUSALS`), left out before the probe's
# first request. Its line names status codes, not capabilities.
EXCLUDED_MEASURED_REFUSAL = "measured_column_refusal"
EXCLUDED_REASONS = (EXCLUDED_BEFORE_PROBE, EXCLUDED_BY_PROBE,
                    EXCLUDED_MEASURED_REFUSAL)


def _excluded_reason(key, capabilities):
    """One reason line for `excluded_reason`: the key and what it names.

    Schema and ProGuide vocabulary only (a reason key and capability names),
    so it can go into `manifest.json` beside the counts.
    """
    if key not in EXCLUDED_REASONS:
        raise PlanError("not an exclusion reason: " + str(key)[:40])
    unknown = [name for name in capabilities
               if name not in reports.COLUMN_CAPABILITIES]
    if unknown or not capabilities:
        raise PlanError("not a documented column capability: %s"
                        % ", ".join(sorted(unknown))[:60])
    return "%s: %s" % (key, ", ".join(capabilities))


def refusal_reason_line(refused):
    """The reason line for columns a type's measured refusals took out:
    `measured_column_refusal: 1000` -- the key and the distinct status codes
    QuickBooks answered, never a column name (those are in `excluded`)."""
    codes = sorted({int(code) for code in dict(refused).values()})
    if not codes:
        raise PlanError("no measured refusal to name")
    return "%s: %s" % (EXCLUDED_MEASURED_REFUSAL,
                       ", ".join(str(code) for code in codes))


def join_reasons(*lines):
    """One `excluded_reason` from the lines that apply (None when none)."""
    return "; ".join(line for line in lines if line) or None


def excluded_reason_line(absent, excluded):
    """The reason line for columns excluded BEFORE the probe's first request.

    The caller (`extract._probe_columns`) computes the same exclusion to
    record and print it, and a second spelling of the reason would be a
    second thing to keep in step, so the one spelling lives here.
    """
    return _excluded_reason(EXCLUDED_BEFORE_PROBE,
                            reports.absent_capabilities_of(excluded, absent))


def column_candidates():
    """The 75 `IncludeColumn` values, in the schema's own order.

    From the vendored list, so no list of 75 column names is typed by hand
    anywhere and a schema change arrives by regenerating the file.
    """
    return reports.column_values()["IncludeColumn"]


def column_probe_types(plan=None):
    """The report types this plan sends `IncludeColumn` on, in plan order.

    The types whose request declares `IncludeColumn` **and** whose effective
    plan entry still carries columns. The second half matters:
    `APAgingSummary` and `ARAgingSummary`
    declare the child through their group and Intuit documents it as invalid
    for them (`reports.DOCUMENTED_INVALID_CHILDREN`, ProGuide page 115,
    Table 9-11), so `effective_plan()` leaves them with `columns=()` and
    probing them could only buy a 3151.

    Both halves are derived -- the content models and the plan's own field --
    so a type cannot be left out of the probe by hand, and a type whose
    columns stop being sent cannot stay in it by hand either.
    """
    out = []
    for entry in (plan or reports.effective_plan()):
        declared = reports.REQUEST_CHILDREN.get(entry.request) or {}
        if "IncludeColumn" in declared and entry.columns:
            out.append(entry.report_type)
    return tuple(out)


def _month_period(month):
    """(first day, last day) of a `YYYY-MM` month."""
    year, number = int(month[:4]), int(month[5:7])
    last = _calendar.monthrange(year, number)[1]
    return ("%04d-%02d-01" % (year, number),
            "%04d-%02d-%02d" % (year, number, last))


_MONTH_RE = re.compile(r"\A\d{4}-(?:0[1-9]|1[0-2])\Z")


def _record_months(months):
    """`(month, count)` pairs of a {month: count} map that hold a record."""
    return [(month, count) for month, count in (months or {}).items()
            if isinstance(month, str) and _MONTH_RE.match(month)
            and isinstance(count, int) and not isinstance(count, bool)
            and count > 0]


def _busiest(months):
    """`YYYY-MM` keys of a {month: count} map, most records first."""
    return [month for month, _count in sorted(
        _record_months(months), key=lambda pair: (-pair[1], pair[0]))]


def _quietest(months):
    """`YYYY-MM` keys of a {month: count} map, FEWEST records first (a month
    with none is not one of them), ties by date."""
    return [month for month, _count in sorted(
        _record_months(months), key=lambda pair: (pair[1], pair[0]))]


def probe_periods(calendar_grid, months=None, record_end=None,
                  limit=PROBE_PERIODS):
    """The periods R5's probe CONVERGES over, first first: whole months.

    `months` is {`YYYY-MM`: records} of the type's KIND, from the run's own
    extracted records (`extract.record_months`): transactions by `TxnDate`
    for a report that renders transactions by their date, by
    `TimeModified` for one that filters on when a transaction was entered or
    changed (`AuditTrail`). **The months with the FEWEST records come
    first** (a month with none excluded): every request of the convergence is
    answered faster there, and its correctness does not need rows -- a
    zero-row answer still declares its columns, and the declared-set rule
    shows a broken column map on it. The busiest month is asked ONCE
    afterwards with the converged set (`probe_confirmation_period`), because
    the value guard needs rows and catches far fewer broken maps than the
    declared-set rule does. Starting with the busiest months would make every
    convergence request pay for their size.

    A root with no records to count (a `--reports-only` root whose records
    live elsewhere) falls back to the month holding the measured last record
    date, else the grid's last fiscal-year end -- one candidate, and a
    zero-row answer there is judged by the declared-set rule alone and
    recorded `no_rows` (provisional; every slice's own check is the guard).
    """
    order = _quietest(months)
    if not order:
        day = (_iso(_as_date(record_end)) if record_end is not None
               else _iso(calendar_grid.fy_end(calendar_grid.last_fy)))
        order = [day[:7]]
    return tuple(_month_period(month) for month in order[:max(1, int(limit))])


def probe_confirmation_period(months=None):
    """The month R5's converged set is confirmed over once: the one
    with the MOST records of the type's kind, or None when there is none."""
    busiest = _busiest(months)
    return _month_period(busiest[0]) if busiest else None


def accepted_columns(send, candidates=None, budget=PROBE_REQUEST_BUDGET,
                     absent=(), next_period=None, confirm=None,
                     required=crosscheck.READ_COLUMNS, refused=None):
    """Measure the accepted `IncludeColumn` set for one report type (R5).

    **QuickBooks' own words are the oracle, not a halving.** `send(columns)`
    asks one request carrying exactly those columns and answers `None` when
    it was accepted, or a `ProbeRefusal` -- `(code, elements, values,
    message)` -- when it was not. A 3151 is
    `Cannot use the element "X" in this request.` and a 3152 is
    `The enumerated value "V" may not be used in the element "E" ...`, so the
    refusal says which column is invalid and this function drops exactly that
    one and asks again.

    **A refusal that names nothing is the other case.** Four of the 75
    candidates are payroll columns Intuit documents as restricted, and page
    114 of the ProGuide (`QBSDK_ProGuide.pdf`) says that a restricted
    `IncludeColumn` value the application has no access to fails *the entire
    request*. The status code for it (3262) names no element, so there is
    nothing to drop: without a remedy the probe would stop on its first
    request with an empty accepted set, and every slice of the run would go
    out with no `IncludeColumn` child. Two answers to it here, in this order:

      * `absent` is the capabilities the run has already MEASURED as absent
        (`reports.COLUMN_CAPABILITIES`), so the columns that need one are
        never asked for at all -- no request is spent and the probe starts
        from a set the file can answer;
      * a refusal whose code IS a capability's documented code and which
        names nothing this code can drop makes the probe drop that
        capability's remaining columns and ask again -- one extra request,
        bounded like every other step (it removes at least one candidate),
        and it records which columns and why rather than stopping silently.

    The second is not made redundant by the first: "no 3262 was measured
    before the probe" is not evidence that the file has the capability (a
    `--reports-only` run on a root whose record phase never touched payroll
    is exactly that), and the document is clear that the cost of being wrong
    is the whole request.

    Convergence is therefore *(number of invalid columns) + 1* requests, and
    every request after the first removes at least one candidate -- so the
    search is bounded by `len(candidates)` **by construction**, with or
    without `budget`. A halving search would need up to 2n-1 = 149 requests
    per type for 75 candidates; this needs about as many requests as there
    are invalid columns, and at most 75.

    It never predicts: the returned set is the set QuickBooks accepted on the
    last request, not a union of separately accepted groups, so there is no
    per-column independence assumption to confirm.

    **An accepted request is not yet an answer.** QuickBooks can accept a
    many-column request with status 0 and describe its columns wrongly --
    declaring fewer `ColDesc`s than the cells carry, so every cell from the
    first phantom slot on sits under its neighbour's column. Hence `send`
    answers an accepted request with a `ProbeAnswer` that says whether its
    column map held and how many rows it had, and the search goes on until
    the set maps exactly:

      * the primary rule is the DECLARED SET: an answer is integral only
        when it declares exactly the requested columns plus `Blank`
        (`crosscheck.column_map`); the value guard is the second check, and
        it needs rows;
      * an answer with **no row** is asked again over the next probe period
        (`next_period()` moves the caller's period and answers False when
        there is none), because rows add the value guard. With none left the
        zero-row answer IS the measurement: QuickBooks declares its columns
        on an empty answer too, and the same columns go undeclared as with
        rows, so the search goes on over that period exactly as it would with
        rows, and the result says the value guard had nothing to check
        (`value_checked` False) -- provisional, not a failure: every slice's
        own check is the guard, and a slice WITH rows that breaks the map
        fails the run;
      * an **integral** answer is the result (`integral`);
      * otherwise `_converge`: `base` = the requested columns the response
        declared, asked alone and bisected while it breaks (a half is kept
        only when the set so far PLUS that half maps exactly), then every
        requested-but-undeclared column alone on top of what was kept, kept
        when the answer stays integral and declares it. A column such as
        `TxnType` is the reason the second step exists: undeclared in a
        many-column answer, yet declared and correct alone.

    **Converge small, confirm once on the busiest month.** The
    caller's periods put the quietest month with a record first
    (`probe_periods`), so the convergence's requests are cheap; once a set
    is accepted (`integral`, `converged` with a column, `no_blank`),
    `confirm()` moves the caller to the busiest month
    (`probe_confirmation_period`; False when there is none or it is the
    month just asked) and that set is asked ONCE more there. Integral there
    (or, for a `no_blank` set, the same `Blank`-less layout): `confirmed`
    True. Not integral: `_converge` runs again over the busy month on the
    accepted set -- once, so bounded by 2 x (accepted) - 1 more -- and the
    result is what it kept, `converged`, `confirmed` False. A refused
    confirmation stops `bounded` with nothing accepted, like a refused
    convergence request.

    Every set it keeps is a set it ASKED and saw map exactly, so the result
    is measured, not assembled. Bound: `_converge` asks at most
    2 x (requested) - 1 requests (the bisect is a binary tree over `base`,
    at most 2 x len(base) - 1 nodes, plus one per undeclared column), and
    the refusal search before it removes a candidate with every request but
    its acceptances, so a type costs at most 2 x len(candidates) +
    (periods - 1) requests before the confirmation, and 4 x len(candidates)
    + (periods - 1) with it and its one re-convergence --
    `probe_type_worst_case`.

    It stops, `bounded`, when a refusal names no candidate this code can
    drop -- an unparseable message, or a refusal about a different child
    (`Journal`'s `ReportPostingStatusFilter`, which a 3151 names and which is
    not a column). Those names come back in `elements`, which is the
    per-type child-validity oracle; `accepted` is then empty and
    `extract.UNMEASURED_COLUMN_KEYS` makes it loud rather than silent. There
    is deliberately **no fallback to the bisect**: it is the search whose
    cost does not fit under the run's request cap, and a search nobody can
    afford to finish is no search.
    """
    candidates = list(column_candidates() if candidates is None
                      else candidates)
    # Every accepted answer the search receives, for judging a convergence
    # that kept nothing.
    seen = []
    # Every request, as the manifest's probe trace records it.
    trace = []
    # `_converge`'s two labels beside `broken`.
    labels = {}
    ask = send

    def send(columns):
        answer = ask(columns)
        trace.append(probe_trace_entry(columns, answer))
        if isinstance(answer, ProbeAnswer):
            seen.append(answer)
        return answer

    # The documented exclusion, before the first request: every candidate
    # Intuit says needs a capability this run measured as absent.
    excluded = [column for column in reports.restricted_columns(absent)
                if column in candidates]
    capability_reason = None
    if excluded:
        candidates = [column for column in candidates
                      if column not in excluded]
        capability_reason = excluded_reason_line(absent, excluded)
    # The columns QuickBooks was measured to refuse for THIS type
    # (`reports.measured_column_refusals`, `refused` = {column: code}). They
    # never reach a request: status 1000 names no element, so the search
    # below could not learn them from a refusal, and a month with no row
    # answers the same request 0. They are recorded as excluded, with the
    # codes, never silently.
    measured_refused = {column: code
                        for column, code in dict(refused or {}).items()
                        if column in candidates}
    refusal_reason = None
    if measured_refused:
        candidates = [column for column in candidates
                      if column not in measured_refused]
        excluded.extend(measured_refused)
        refusal_reason = refusal_reason_line(measured_refused)
    reason = join_reasons(capability_reason, refusal_reason)

    periods = [1]

    def required_left_out(broken):
        """Every proof column the convergence left out,
        whatever its label -- `broken`, `not_offered` (QuickBooks ignored
        it) or `empties_report` (`Name=code` when refused). A proof column
        missing from the set fails the type loudly by name,
        so no label may carry one out silently."""
        names = list(broken) + list(labels.get("not_offered", ())) + [
            str(item).split("=", 1)[0]
            for item in labels.get("empties_report", ())]
        out = []
        for name in names:
            if name in required and name not in out:
                out.append(name)
        return tuple(out)

    def result(accepted, used, bounded, dropped, elements, codes, messages,
               feature_gap=None, integrity=None, broken=(),
               value_checked=None, confirmed=None):
        return ProbeResult(tuple(accepted), used, bounded, True,
                           tuple(dropped), tuple(elements), tuple(codes),
                           tuple(messages), tuple(excluded), reason,
                           feature_gap, integrity, tuple(broken),
                           periods[0], value_checked, confirmed,
                           required_left_out(broken),
                           tuple(trace), labels.get("not_offered", ()),
                           labels.get("empties_report", ()))

    def confirmed(found):
        """`found` (an accepted set) asked once over the busiest month;
        re-converged there when it does not map. A confirmation (or its
        re-convergence) whose request died with the session keeps `found`,
        `confirmed` `CONFIRMATION_DIED`."""
        if (confirm is None or not found.accepted or found.bounded
                or not confirm()):
            return found
        try:
            return confirm_over_busy(found)
        except ConfirmationDied:
            return found._replace(confirmed=CONFIRMATION_DIED)

    def confirm_over_busy(found):
        accepted = list(found.accepted)
        answer = send(tuple(accepted))
        used = found.requests + 1
        if answer is None:
            # A sender that judges no response: nothing to confirm against.
            return found
        if not isinstance(answer, ProbeAnswer):
            refusal = ProbeRefusal(*answer)
            return result((), used, True, found.dropped, found.elements,
                          found.codes + (refusal.code,),
                          found.messages + (refusal.message,),
                          broken=found.broken, confirmed=False)
        rows = bool(answer.rows) or bool(found.value_checked)
        if answer.integral or (found.integrity == NO_BLANK
                               and answer.blank_only):
            return found._replace(requests=used, value_checked=rows,
                                  confirmed=True, trace=tuple(trace))
        kept, cost, stopped, broken = _converge(
            send, accepted, answer, allow_empty=not answer.rows,
            required=required, labels=labels)
        return result(kept, used + cost, stopped, found.dropped,
                      found.elements, found.codes, found.messages,
                      integrity=None if stopped else "converged",
                      broken=tuple(found.broken) + tuple(broken),
                      value_checked=None if stopped else rows,
                      confirmed=False)

    if not candidates:
        return result((), 0, False, (), (), (), ())
    if int(budget) < 1:
        raise PlanError("the probe budget must allow at least one request")
    used, dropped, elements, codes, messages = 0, [], [], [], []
    # The refusal bisection runs at most once per type.
    bisected = [False]
    # Requests that re-asked an accepted set over another period. They are
    # not refusal-search steps, so the structural ceiling does not count
    # them (each is bounded by the number of probe periods instead).
    retries = 0
    while candidates:
        if used - retries >= int(budget):
            # Unreachable while `budget >= len(candidates)`, which
            # PROBE_REQUEST_BUDGET is by construction. Kept because the
            # parameter is one, and a caller that narrows it must still get a
            # recorded stop rather than an unbounded loop.
            return result((), used, True, dropped, elements, codes, messages)
        used += 1
        answer = send(tuple(candidates))
        if answer is None:
            return result(candidates, used, False, dropped, elements, codes,
                          messages)
        if isinstance(answer, ProbeAnswer):
            if not answer.rows and next_period is not None and next_period():
                periods[0] += 1
                retries += 1
                continue
            # No period left with a row: the zero-row answer is judged by
            # the declared-set rule alone, and so is every answer the
            # convergence asks over the same period.
            with_rows = bool(answer.rows)
            if answer.integral:
                return confirmed(result(
                    candidates, used, False, dropped, elements, codes,
                    messages, integrity="integral", value_checked=with_rows))
            requested = tuple(candidates)
            kept, cost, stopped, broken = _converge(
                send, candidates, answer, allow_empty=not with_rows,
                required=required, labels=labels)
            if (not stopped and not kept and requested and seen
                    and all(item.blank_only for item in seen)):
                # The set "converged" to nothing only because every answer
                # lacked `Blank` -- each declared exactly what it was asked
                # and mapped otherwise. That is QuickBooks' layout for this
                # type, measured on every request the search sent, so the
                # first requested set is accepted as measured and named
                # `no_blank`. Anything else that keeps nothing is `integrity`
                # "converged" with an EMPTY set, which `extract` counts as
                # unmeasured.
                return confirmed(result(
                    requested, used + cost, False, dropped, elements, codes,
                    messages, integrity=NO_BLANK, value_checked=with_rows))
            return confirmed(result(
                kept, used + cost, stopped, dropped, elements, codes,
                messages, integrity=None if stopped else "converged",
                broken=broken,
                value_checked=None if stopped else with_rows))
        refusal = ProbeRefusal(*answer)
        code = refusal.code
        named_elements, named_values = refusal.elements, refusal.values
        codes.append(code)
        messages.append(refusal.message)
        # A 3152 names the VALUE (the column) in `named_values` and the
        # element that carries it in `named_elements`; a 3151 names only the
        # element, which for a column request means the element IS the
        # column's own tag and the type refuses the whole child. Either way
        # the only thing dropped is a name that is one of this request's own
        # candidates -- never a guess.
        usable = [name for name in tuple(named_values) + tuple(named_elements)
                  if name in candidates]
        if not usable:
            # Nothing this request carries as a candidate column, so the
            # refusal is about something else. Before stopping, the one case
            # Intuit's documentation can act on: the code itself names a
            # capability (ProGuide pages 113-114 -- 3262 the payroll
            # subscription, 3261 the personal-data permission), and a
            # restricted column needing it is still in the request. Page 114
            # says such a column fails the entire request, so dropping that
            # capability's columns is the one move that can turn this
            # refusal into an answer. It costs one request, it always
            # removes at least one candidate (so the loop stays bounded by
            # `len(candidates)`), and it says what it did.
            capability = reports.capability_of_code(code)
            lost = [name for name in reports.restricted_columns([capability])
                    if name in candidates] if capability else []
            if lost:
                for name in lost:
                    candidates.remove(name)
                    excluded.append(name)
                capability_reason = _excluded_reason(EXCLUDED_BY_PROBE,
                                                     (capability,))
                reason = join_reasons(capability_reason, refusal_reason)
                continue
            if (not named_elements and not named_values
                    and reports.refusal_code_class(code) == "feature_gap"
                    and used < int(budget)):
                # Maybe the company file's own state, refusing the type
                # WHOLE: the payroll detail types on a file with no payroll
                # subscription answer 3262 with no `IncludeColumn` at all.
                # But a nameless 3250/3262 can also be ONE column that needs
                # a feature this file lacks and that is not on Intuit's
                # restricted list (another edition, another version) -- and
                # calling that "refused whole" would send every slice with
                # the offending column, have every slice refused as the
                # file's state, and exit 0 with the type never read. So the
                # fact is MEASURED on the shape it rests on: the same request
                # once with NO `IncludeColumn`. Refused again with a
                # file-state code: the type is refused whole -- a fact, NOT
                # `bounded`. Anything else: a column is at fault and nothing
                # here names it, so the probe stops `bounded` (loud,
                # `columns_unmeasured`) with an EMPTY accepted set -- never
                # one holding a column whose request was just refused.
                used += 1
                bare = send(())
                # Accepted (`None`, or a `ProbeAnswer`) means a
                # column is at fault: `bounded` below, whatever its map.
                if bare is not None and not isinstance(bare, ProbeAnswer):
                    bare = ProbeRefusal(*bare)
                    codes.append(bare.code)
                    messages.append(bare.message)
                    if (not bare.elements and not bare.values
                            and reports.refusal_code_class(bare.code)
                            == "feature_gap"):
                        return result(candidates, used, False, dropped,
                                      elements, codes, messages,
                                      feature_gap=bare.code)
                    elements.extend(bare.elements)
                return result((), used, True, dropped, elements, codes,
                              messages)
            if (not named_elements and not named_values
                    and not bisected[0]
                    and reports.refusal_code_class(code)
                    not in REFUSAL_BISECT_EXCLUDED_CLASSES):
                # A refusal that names NOTHING and is not the file's state.
                # Left alone it would end the probe after ONE request with an
                # empty set, and every slice would go out in the default
                # layout: some report types answer a many-column request
                # 1000 ("internal error") although the bare request is
                # accepted and only some columns are at fault. So: the bare
                # request first (a refused bare request is the type's, not a
                # column's: `bounded`, loud), then a refusal BISECTION over
                # the candidates -- an accepted half is kept, a refused half
                # is split down to the single column, and each refused single
                # is recorded with QuickBooks' own code and message. Only
                # QuickBooks' code leaves a column out. Bound: 1 + (2n - 2)
                # requests for n candidates (a binary tree's nodes below its
                # root), once per type (`bisected`); then the search goes on
                # with what is left, like after any named refusal.
                bisected[0] = True
                bare_asked = False
                try:
                    bare = send(())
                    used += 1
                    bare_asked = True
                except PlanError:
                    # A request that REQUIRES `IncludeColumn` (the custom
                    # detail report) has no bare shape to ask: straight to
                    # the bisection, whose halves all carry a column.
                    bare = None
                if bare is not None and not isinstance(bare, ProbeAnswer):
                    bare = ProbeRefusal(*bare)
                    codes.append(bare.code)
                    messages.append(bare.message)
                    elements.extend(bare.elements)
                    return result((), used, True, dropped, elements, codes,
                                  messages)
                refused_singles, cost = _refusal_bisect(send, candidates,
                                                         refusal)
                used += cost
                # The bisection is bounded on its own
                # (`probe_type_worst_case`), so like the re-asks over
                # another period it is not charged to the refusal search's
                # budget -- many single refusals would otherwise spend it all
                # and return `bounded` with nothing accepted.
                retries += cost + (1 if bare_asked else 0)
                for name, single in refused_singles:
                    candidates.remove(name)
                    dropped.append(name)
                    codes.append(single.code)
                    messages.append(single.message)
                if refused_singles:
                    continue
                # Every single column is accepted and the whole set is not:
                # a combination nothing here can name. Loud, `bounded`.
                return result((), used, True, dropped, elements, codes,
                              messages)
            # An unreadable message, or a different child of the request
            # (`Journal`'s `ReportPostingStatusFilter`). Those names are the
            # per-type child-validity measurement and are recorded ONLY here
            # -- a refusal that did name a column also names `IncludeColumn`
            # as the element carrying it, and that is the carrier rather than
            # a child this type refuses.
            elements.extend(named_elements)
            return result((), used, True, dropped, elements, codes, messages)
        for name in usable:
            candidates.remove(name)
            dropped.append(name)
    # Every candidate was named invalid. The empty set is a measured result,
    # not a stop: `accepted` is empty and `bounded` is False, because the
    # search finished.
    return result((), used, False, dropped, elements, codes, messages)


# The refusal classes a nameless refusal is NOT bisected for: the
# company file's own state has its own bare-request test above, and a
# statement about our request names what it is about.
REFUSAL_BISECT_EXCLUDED_CLASSES = ("feature_gap", "our_request")


def _refusal_bisect(send, candidates, whole):
    """([(column, ProbeRefusal)], requests) -- the refusal bisection.

    The whole `candidates` set was just refused naming nothing, so its two
    halves are asked: an accepted half (`None` or a `ProbeAnswer`, whatever
    its column map) is kept whole, a refused one is split again, and a
    refused SINGLE column is returned with QuickBooks' own refusal (`whole`,
    the refusal of the full set, when that set was one column). At most
    2n - 2 requests for n candidates."""
    refused, used = [], [0]

    def walk(chunk):
        used[0] += 1
        answer = send(tuple(chunk))
        if answer is None or isinstance(answer, ProbeAnswer):
            return
        refusal = ProbeRefusal(*answer)
        if len(chunk) == 1:
            refused.append((chunk[0], refusal))
            return
        middle = len(chunk) // 2
        walk(chunk[:middle])
        walk(chunk[middle:])

    names = list(candidates)
    if len(names) == 1:
        # The refused whole WAS the single column.
        return [(names[0], whole)], 0
    if len(names) > 1:
        middle = len(names) // 2
        walk(names[:middle])
        walk(names[middle:])
    return refused, used[0]


class ConfirmationDied(Exception):
    """Raised by a probe `send` when the CONFIRMATION request over the
    busiest month (or its re-convergence) died with the session, or a
    previous invocation had it in flight at a crash. The set that converged
    over the quiet months is kept, recorded `CONFIRMATION_DIED`: every
    slice's own column-map check is still the guard, and falling back to the
    default layout would throw away a measured set -- on every invocation,
    since the busiest month stays the busiest."""


class _ConvergeStop(Exception):
    """A convergence request was refused or had no row: stop, `bounded`."""


def _converge(send, requested, answer, allow_empty=False, required=(),
              labels=None):
    """(kept, requests, stopped, broken) for a broken map.

    **The proof columns first.** `required` is the
    columns the completeness proofs read (`crosscheck.READ_COLUMNS`). When
    the request carried some of them beside others, those are asked ALONE
    first: integral, they are kept and locked -- every later request carries
    them, so a half that breaks bisects down to a column that is NOT one of
    them, and a proof column can never be the one blamed; not integral, they
    are bisected among themselves, and whatever does not map even with the
    proof columns alone is `broken` (the caller names it
    `required_broken`, loud). Without this a convergence could drop TxnID
    from the Journal and every proof after it would have nothing to key on.
    The bound is unchanged: the required bisection is at most
    2r - 1 requests and the rest's tree is over n - r columns.

    `requested` is the set QuickBooks accepted and mis-described, `answer`
    its `ProbeAnswer`. See `accepted_columns` for the algorithm and its
    bound; this is the part after the first response broke. `stopped` is
    True when a request was refused, or answered with no row over a period
    whose first answer HAD rows -- the rows did not change between two
    requests over the same period, so either is something nobody has
    measured, and the type is left `bounded` with an EMPTY set rather than
    with a set that was never seen to map. `allow_empty` is the period with
    no row at all (`accepted_columns`): there every answer is empty and the
    declared-set rule alone judges it.
    """
    order = {name: index for index, name in enumerate(requested)}

    def ordered(names):
        return sorted(names, key=order.__getitem__)

    declared = set(answer.declared)
    base = [name for name in requested if name in declared]
    undeclared = [name for name in requested if name not in declared]
    kept, broken = [], []
    # The two labels beside `broken`.
    #   `not_offered`    QuickBooks silently ignored the column: the answer
    #                    mapped exactly except that it declared nothing for
    #                    it -- the report does not offer it.
    #   `empties_report` adding the column (to a set already seen to map)
    #                    made QuickBooks refuse the request or answer with no
    #                    row over the same period -- the column is at fault,
    #                    with the refusal's code where there is one.
    not_offered, empties = [], []
    used = [0]
    ceiling = 2 * len(requested) - 1

    class _Fault(Exception):
        """One added column's request was refused or had no row."""

        def __init__(self, code=None):
            super().__init__()
            self.code = code

    def ask(names, soft=False):
        if used[0] >= ceiling:          # unreachable: the tree is smaller
            raise _ConvergeStop()
        used[0] += 1
        reply = send(tuple(ordered(names)))
        if not isinstance(reply, ProbeAnswer) or (not reply.rows
                                                  and not allow_empty):
            # While nothing is kept the whole search stops;
            # once a set has been asked and seen to map, the column just
            # added is the only change between two requests over the same
            # period, so it -- not the measured set -- is at fault.
            if soft:
                raise _Fault(None if reply is None
                             or isinstance(reply, ProbeAnswer)
                             else ProbeRefusal(*reply).code)
            raise _ConvergeStop()
        return reply

    def ignored(reply, name):
        return (tuple(reply.missing or ()) == (name,)
                and not reply.contradicting and not reply.undeclared)

    def mark_empty(name, fault):
        empties.append(name if fault.code is None
                       else "%s=%d" % (name, fault.code))

    def grow(chunk, known=None):
        if known is not None:
            reply = known
        else:
            try:
                reply = ask(kept + chunk, soft=bool(kept))
            except _Fault as fault:
                if len(chunk) == 1:
                    mark_empty(chunk[0], fault)
                    return
                middle = len(chunk) // 2
                grow(chunk[:middle])
                grow(chunk[middle:])
                return
        if reply.integral:
            kept.extend(chunk)
            return
        if len(chunk) == 1:
            (not_offered if ignored(reply, chunk[0]) else broken).append(
                chunk[0])
            return
        middle = len(chunk) // 2
        grow(chunk[:middle])
        grow(chunk[middle:])

    proof = [name for name in requested if name in set(required or ())]
    try:
        if proof and len(proof) < len(requested):
            # The proof columns alone first, locked when they map.
            grow(proof, ask(proof))
            base = [name for name in base if name not in proof]
            undeclared = [name for name in undeclared if name not in proof]
            if base:
                grow(base)
        elif base:
            # When QuickBooks declared every requested column and the map
            # still broke (values under the wrong declared column), `base`
            # IS the request just answered: its answer is known, so the
            # bisect starts from its halves without asking it again.
            grow(base, answer if len(base) == len(requested) else None)
        for name in undeclared:
            # An integral answer declares exactly what it was asked plus
            # `Blank` (the declared-set rule), so a column QuickBooks still
            # declares no `ColDesc` for is not kept: `not_offered` when that
            # is the answer's only fault (QuickBooks ignored it), `broken`
            # otherwise; a refusal or a zero-row answer marks the column
            # `empties_report` and the loop goes on.
            try:
                reply = ask(kept + [name], soft=bool(kept))
            except _Fault as fault:
                mark_empty(name, fault)
                continue
            if reply.integral:
                kept.append(name)
            elif ignored(reply, name):
                not_offered.append(name)
            else:
                broken.append(name)
    except _ConvergeStop:
        if labels is not None:
            labels["not_offered"] = labels.get("not_offered", ()) + tuple(
                ordered(not_offered))
            labels["empties_report"] = labels.get(
                "empties_report", ()) + tuple(empties)
        return (), used[0], True, ordered(broken)
    if labels is not None:
        labels["not_offered"] = labels.get("not_offered", ()) + tuple(
            ordered(not_offered))
        labels["empties_report"] = labels.get("empties_report", ()) + tuple(
            empties)
    return tuple(ordered(kept)), used[0], False, ordered(broken)


def probe_type_worst_case(candidates=None, periods=PROBE_PERIODS):
    """The most requests one type's probe can cost.

    The refusal search removes a candidate with every request but its
    acceptances (one per period asked), and `_converge` asks at most
    2 x (what is left) - 1, so the total is at most
    (n - r) dropped + p accepted + 2 x r - 1 for r columns left, which is
    largest at r = n: 2n + p - 1. The confirmation over the busiest month
    adds (1) and, when it does not map, one more `_converge` over the
    accepted set (at most 2 x n - 1): 4n + p - 1. The bare
    no-`IncludeColumn` request of a nameless file-state refusal ends the
    search instead, at most n + 1. The refusal bisection of a nameless
    refusal that is not the file's state runs once per type: the bare
    request (1) plus a binary tree's nodes below its root (2n - 2), i.e.
    2n - 1 on top: 6n + p - 2. (The proof-columns-first step stays inside
    `_converge`'s 2n - 1.)
    """
    count = len(column_candidates() if candidates is None else candidates)
    return 6 * count + max(1, int(periods)) - 2


def probe_worst_case(types=None, budget=PROBE_REQUEST_BUDGET):
    """The most requests the whole column probe can cost.

    One request per invalid column plus the accepting one, and every request
    after the first drops a candidate -- the capability fallback included,
    which removes a restricted column exactly as a named refusal does -- so
    per type the ceiling is `min(budget, candidates)` and never `budget + 1`:
    there is no union confirmation, because the accepted set is one set
    QuickBooks accepted. An accepted set must also MAP exactly, and the
    convergence that narrows a mis-described one, the re-asks over further
    probe periods, and the confirmation over the busiest month with its one
    re-convergence bring the per-type ceiling to `probe_type_worst_case()`.
    The realistic cost is far lower: an integral first answer is one request,
    and a typical column-map fault converges in about 2 + the number of
    undeclared columns (the declared set, then each undeclared column alone).
    """
    count = len(column_probe_types() if types is None else types)
    candidates = len(column_candidates())
    # The column-map convergence and the probe periods on top of the
    # refusal search, per type (`probe_type_worst_case`). `budget` still caps
    # the refusal search alone, so a narrowed budget narrows that part.
    per_type = (probe_type_worst_case() - candidates
                + min(int(budget), candidates))
    return count * per_type


# ---------------------------------------------------------------------------
# 4. The request builders
# ---------------------------------------------------------------------------

# Every element name a report request may carry, derived from the measured
# content models plus the two window children (`ReportPeriod`'s and
# `ReportModifiedDateRangeFilter`'s own). A tag outside this vocabulary cannot
# be emitted, the same rule `extract.filter_element` applies to the record
# queries -- so no call site can format report XML by hand.
REPORT_ELEMENTS = frozenset(
    {child for table in reports.REQUEST_CHILDREN.values() for child in table}
    | {"FromReportDate", "ToReportDate",
       "FromReportModifiedDate", "ToReportModifiedDate"})

# Never emitted, in any form. A displayed report opens a QuickBooks window,
# and a window on screen makes the next SDK call fail with 0x80040414 (a
# modal dialog is showing); the extraction is unattended. The refusal is in
# the emitter rather than in a convention, so it holds for every caller.
NEVER_SENT = frozenset({"DisplayReport"})

# A child's value is one of these, and nothing else can be emitted:
#   a value from the child's own enumeration (checked against the schema by
#   the suite), a four-digit FiscalYear, or a YYYY-MM-DD date.
_VALUE_RE = re.compile(r"\A[A-Za-z0-9]{1,40}\Z")


def report_element(tag, text=None, children=()):
    """One report child: <tag>escaped text</tag> or <tag>children</tag>.

    `tag` must be a child one of the ten report requests declares, `text` is
    escaped and never interpolated, and `DisplayReport` is refused outright.
    """
    if tag in NEVER_SENT:
        raise PlanError(
            "%s is never sent: it opens a QuickBooks window and the next SDK "
            "call then fails with 0x80040414" % tag)
    if tag not in REPORT_ELEMENTS:
        raise PlanError("not a report element: " + str(tag)[:40])
    if text is not None and children:
        raise PlanError("a report element takes text or children, not both")
    if text is not None:
        return "<%s>%s</%s>" % (tag, escape(str(text)), tag)
    if children:
        return "<%s>%s</%s>" % (tag, "".join(children), tag)
    raise PlanError("a report element with neither text nor children")


def report_period_element(from_date, to_date):
    """<ReportPeriod> for one slice, both dates checked here and escaped."""
    for value in (from_date, to_date):
        if not _DATE_RE.match(str(value)):
            raise PlanError("a report period needs two YYYY-MM-DD dates")
    if str(to_date) < str(from_date):
        raise PlanError("a report period ends before it starts")
    return report_element("ReportPeriod", children=(
        report_element("FromReportDate", from_date),
        report_element("ToReportDate", to_date)))


def report_modified_filter_element(from_date, to_date):
    """<ReportModifiedDateRangeFilter> for one slice of an event-dated report,
    both dates checked here and escaped. The window of a type in
    `reports.MODIFIED_DATE_TYPES` is the time a transaction was entered or last
    modified; QuickBooks ignores `ReportPeriod` for those."""
    for value in (from_date, to_date):
        if not _DATE_RE.match(str(value)):
            raise PlanError("a modified-date window needs two YYYY-MM-DD "
                            "dates")
    if str(to_date) < str(from_date):
        raise PlanError("a modified-date window ends before it starts")
    return report_element("ReportModifiedDateRangeFilter", children=(
        report_element("FromReportModifiedDate", from_date),
        report_element("ToReportModifiedDate", to_date)))


def date_axis(planned):
    """`reports.DATE_AXIS_MODIFIED` when this planned report's window is the
    entered/last-modified time (`request_body` sends the filter and no
    `ReportPeriod`), else None. A function of the report TYPE alone, so
    `body_identity` (which holds the type) already tells two bodies apart."""
    return reports.date_axis(planned.report_type)


PlannedReport = collections.namedtuple(
    "PlannedReport",
    "key report_type enumeration request scheme label from_date to_date "
    "fiscal_year basis columns children")
"""One report request a run sends.

`key`       what the report is stored and reported under. [A-Za-z0-9_] only,
            because `manifest.json`'s map keys are (spike._MAP_KEY_RE).
`children`  ((child, value), ...) for the children besides the type element,
            the period, the basis and the columns. Order is irrelevant here:
            `request_body` emits in the schema's own order.
"""


def body_identity(planned):
    """Exactly what `request_body` is a function of, as a comparable tuple.

    Two planned reports with the same identity build the same bytes, and two
    with different identities cannot: this is the argument list of
    `request_body` and nothing else -- deliberately NOT `key`, `scheme` or
    `label` (names, which is what the key check already compares) and not
    `fiscal_year`, which reaches the body only as the `FiscalYear` child and
    is therefore already in `children`.

    It exists so `plan()` can compare request bodies without building every
    string on every call: `plan()` is on the hot path of the dry run, the
    probe and the suite.
    """
    return (planned.request, planned.enumeration, planned.report_type,
            planned.from_date, planned.to_date, planned.basis,
            tuple(planned.columns), tuple(sorted(planned.children)))


def request_body(planned):
    """The qbXML body of one planned report.

    Children go out in `reports.REQUEST_CHILD_ORDER`'s order, which is read
    out of Intuit's schema and re-derived in the suite: QuickBooks validates
    the sequence and rejects a request whose children are out of order whole.

    Everything the entry asks for is checked against the measured content
    model first, both ways -- a child the group does not declare, and a
    required child that is missing -- so a plan that would be rejected fails
    here, in process, instead of against a live company file.
    """
    declared = reports.REQUEST_CHILDREN.get(planned.request)
    order = reports.REQUEST_CHILD_ORDER.get(planned.request)
    if not declared or not order:
        raise PlanError("no measured content model for " + planned.request)
    pieces = {planned.enumeration: report_element(planned.enumeration,
                                                  planned.report_type)}
    # A request that takes a FiscalYear takes it INSTEAD of a date range (the
    # budget group, the only one that declares it, where it is also the one
    # required child besides the type): the year already names the span, and a
    # second window next to it could only contradict it.
    asks_fiscal_year = any(child == "FiscalYear"
                           for child, _value in planned.children)
    if not asks_fiscal_year and planned.from_date is not None:
        if date_axis(planned) == reports.DATE_AXIS_MODIFIED:
            # The window of an event-dated report is its own
            # filter, and `ReportPeriod` is NOT sent next to it -- QuickBooks
            # ignores it for the AuditTrail and answers over today instead.
            if "ReportModifiedDateRangeFilter" not in declared:
                raise PlanError("%s declares no ReportModifiedDateRangeFilter"
                                % planned.request)
            pieces["ReportModifiedDateRangeFilter"] = (
                report_modified_filter_element(planned.from_date,
                                               planned.to_date))
        else:
            pieces["ReportPeriod"] = report_period_element(planned.from_date,
                                                           planned.to_date)
    if planned.basis:
        if "ReportBasis" not in declared:
            raise PlanError("%s declares no ReportBasis" % planned.request)
        pieces["ReportBasis"] = report_element("ReportBasis", planned.basis)
    if planned.columns:
        if "IncludeColumn" not in declared:
            raise PlanError("%s declares no IncludeColumn" % planned.request)
        known = set(column_candidates())
        unknown = [value for value in planned.columns if value not in known]
        if unknown:
            raise PlanError("not IncludeColumn values: %s"
                            % ", ".join(sorted(unknown)[:3]))
        pieces["IncludeColumn"] = "".join(
            report_element("IncludeColumn", value)
            for value in planned.columns)
    for child, value in planned.children:
        if child in pieces:
            raise PlanError("%s is asked for twice" % child)
        if child not in declared:
            raise PlanError("%s does not declare %s"
                            % (planned.request, child))
        if child == "FiscalYear" and not _YEAR_RE.match(str(value)):
            raise PlanError("a fiscal year must be four digits")
        if not _VALUE_RE.match(str(value)):
            raise PlanError("not a report child value: %s" % str(value)[:20])
        pieces[child] = report_element(child, value)
    for child, required in declared.items():
        if required and child not in pieces:
            raise PlanError("%s requires %s" % (planned.request, child))
    return query_body(planned.request[:-len("QueryRq")],
                      filters="".join(pieces[child] for child in order
                                      if child in pieces))


# ---------------------------------------------------------------------------
# The plan itself
# ---------------------------------------------------------------------------

# One slice label per scheme, for the whole-range schemes that have one slice.
_WHOLE_RANGE_LABELS = {"once": "all", "cumulative": "cum"}
# The one slice of the `undated` scheme.
UNDATED_LABEL = "nodate"
# The fiscal-year verification gate is deliberately uniform over all
# schemes, not only over the per-FY and as-of ones whose boundaries a wrong
# convention moves by a whole year: `monthly`, `once` and `cumulative` are
# derived from the same FiscalCalendar, so a wrong first month moves the
# month grid by a month and both whole-range windows with it. `plan()`
# therefore refuses every scheme without a passing verdict, and there is no
# set of "FY-dependent" schemes to consult.


# BUDGETS BEYOND THE GRID. A budget is asked by `FiscalYear`, and a budget
# exists for whichever fiscal year someone set one up for in QuickBooks'
# "Set Up Budgets" -- typically the current or the next one, so a budget for
# a year past the last record would be lost silently if the budget years were
# only the grid's. The schema bounds nothing (`FiscalYear` is INTTYPE) and
# the ProGuide (pages 105-106) says only "the fiscal year identifies the
# budget", so the window is a stated rule:
#
#   every fiscal year of the grid, then on to (the later of the grid's last
#   FY and the FY containing today) + BUDGET_FORWARD_YEARS.
#
# Forward only: a budget is a plan, so a year after the data is where one can
# exist without a record, while a budget for a fiscal year before the first
# record would be a plan nobody executed and never kept. Ten years: a
# multi-year plan entered one fiscal year at a time does not run further
# ahead. The price is small: a budget request answers in a fraction of a
# second, so the ten extra years are 2 types x 3 criteria x 10 = 60
# requests. A year with no budget answers with an empty report, recorded like
# any other.
BUDGET_FORWARD_YEARS = 10


def budget_years(calendar_grid, today=None):
    """The fiscal years a budget request is planned for (rule above)."""
    today = _as_date(today or datetime.date.today())
    last = max(calendar_grid.last_fy,
               calendar_grid.fy_of(today)) + BUDGET_FORWARD_YEARS
    return tuple(range(calendar_grid.first_fy, last + 1))


def event_window(span=None, today=None):
    """(earliest, latest) ISO dates an event-dated report must cover.

    `span` is the run's own (earliest, latest) record change time
    (`extract.record_event_span`: `TimeCreated`/`TimeModified` of the
    extracted transactions), or None when the root holds no records; the
    end is never before `today`, because an edit or a deletion after the
    last record change is still in QuickBooks' audit trail. Derived from the
    records and the clock only -- no date is hand-picked.
    """
    today = _iso(_as_date(today or datetime.date.today()))
    earliest, latest = span if span else (None, None)
    end = max(latest, today) if latest else today
    return (earliest, end)


def _event_months(calendar_grid, window):
    """`calendar_grid.months()` widened to every calendar month `window`
    reaches before the grid's start or after its end. Labelled like
    the grid's own months, in date order."""
    months = list(calendar_grid.months())
    if not window:
        return tuple(months)
    first, last = calendar_grid.span()
    earliest, latest = window

    def month_of(year, number):
        return ("m%04d%02d" % (year, number),
                _iso(datetime.date(year, number, 1)),
                _iso(datetime.date(year, number, _last_day(year, number))))

    head = []
    if earliest is not None and str(earliest)[:10] < first:
        start = _as_date(str(earliest)[:10])
        year, number = start.year, start.month
        while "%04d-%02d-01" % (year, number) < first:
            head.append(month_of(year, number))
            year, number = (year, number + 1) if number < 12 else (year + 1, 1)
    tail = []
    if latest is not None and str(latest)[:10] > last:
        end = _as_date(str(latest)[:10])
        after = _as_date(last) + datetime.timedelta(days=1)
        year, number = after.year, after.month
        while (year, number) <= (end.year, end.month):
            tail.append(month_of(year, number))
            year, number = (year, number + 1) if number < 12 else (year + 1, 1)
    return tuple(head + months + tail)


# ROW-SIZED SLICES: the Cash GeneralLedger's slices, sized by rows.
#
# A Cash GeneralLedger request costs a fixed cash-basis recomputation (tens of
# seconds) whatever it holds, even for an EMPTY month, plus a few
# milliseconds a row with every column. So consecutive months of ONE fiscal
# year merge until their forecast reaches the cap, and a slice never crosses
# a fiscal-year end -- R2-Cash's per-FY sums stay exact and a FY's empty
# months collapse into one request.
#
# The cap is a generic default: 20,000 rows keeps one answer well under the
# size at which a whole-FY Cash answer was seen to crash QuickBooks, while
# still merging quiet months, and the crash/size ladder still splits any
# slice (months -> weeks -> days).
CASH_LEDGER_ROW_CAP = 20000
# A month's forecast is this factor times its posting lines in the run's own
# extracted transactions (`extract.cash_ledger_month_rows`). Cash rows per
# posting line are typically about 1 and rarely above 2, so x2 is a generic
# default that keeps a slice's real size near or under the cap.
CASH_FORECAST_FACTOR = 2


def _slice_label(months):
    """`r<first YYYYMM><last YYYYMM>` for a run of grid months."""
    return "r%s%s" % (months[0][0][1:], months[-1][0][1:])


def row_sized_slices(calendar_grid, month_rows=None,
                     cap=CASH_LEDGER_ROW_CAP, factor=CASH_FORECAST_FACTOR):
    """((label, from, to), ...): the grid's months, merged per fiscal year.

    `month_rows` is {`YYYY-MM`: rows of the forecast source} -- derived from
    the root's own records, so the same root plans the same slices on every
    invocation (a resume, `cash_ledger_planned_keys`); a month it does not
    name forecasts 0. Within one FY a month joins the open slice while the
    slice's forecast (`factor` x rows) stays within `cap`; a month that
    alone exceeds it is a slice of its own. None -- no forecast source --
    is the fiscal quarters (`FiscalCalendar.quarters`).
    """
    if month_rows is None:
        return calendar_grid.quarters()
    months = calendar_grid.months()
    out = []
    for start in range(0, len(months), 12):        # one FY: 12 grid months
        current, total = [], 0
        for month in months[start:start + 12]:
            rows = factor * max(0, int(month_rows.get(month[1][:7], 0)))
            # A month that forecasts nothing joins whatever slice is open,
            # even one a busy month already took over the cap: it adds no
            # rows, and a request of its own would pay the fixed cost.
            if current and rows and total + rows > cap:
                out.append(current)
                current, total = [], 0
            current.append(month)
            total += rows
        out.append(current)
    return tuple((_slice_label(group), group[0][1], group[-1][2])
                 for group in out)


def every_month_apart(calendar_grid):
    """A `month_rows` that puts every month in a slice of its own: the most
    requests `row_sized_slices` can plan (one per month), which is what the
    pre-flight weighs against the cap before any record is read."""
    over = CASH_LEDGER_ROW_CAP // CASH_FORECAST_FACTOR + 1
    return {start[:7]: over for _label, start, _end in calendar_grid.months()}


def entry_slices(entry, scheme, calendar_grid, today=None,
                 event_window=None, month_rows=None):
    """`scheme_slices()` for one registry entry.

    The same slices for every entry except a budget one (the only request
    that takes a `FiscalYear` instead of a date range), whose per-FY slices
    run over `budget_years()`: the year is the request, so a year past the
    record grid is still a well-formed request with its own window.
    """
    if scheme == "per_fy" and "FiscalYear" in entry.extra:
        return tuple(("fy%04d" % year,) + calendar_grid.fy_period(year)
                     + (year,) for year in budget_years(calendar_grid, today))
    return scheme_slices(scheme, calendar_grid, today, event_window,
                         month_rows)


def scheme_slices(scheme, calendar_grid, today=None, event_window=None,
                  month_rows=None):
    """((label, from, to, fiscal_year), ...) for one period scheme.

    The only place period arithmetic happens. `fiscal_year` is set for the
    per-FY scheme and used only by the budget request, which takes a fiscal
    year instead of a date range.
    """
    if scheme not in reports.PERIOD_SCHEMES:
        raise PlanError("not a period scheme: " + str(scheme)[:20])
    first, last = calendar_grid.span()
    if scheme == "monthly":
        return tuple((label, start, end, None)
                     for label, start, end in calendar_grid.months())
    if scheme == reports.EVENT_MONTHLY:
        # The grid's months, widened to the event window; without
        # one, exactly the grid's months.
        return tuple((label, start, end, None) for label, start, end
                     in _event_months(calendar_grid, event_window))
    if scheme == "quarterly":
        return tuple((label, start, end, None)
                     for label, start, end in calendar_grid.quarters())
    if scheme == reports.ROW_SIZED:
        return tuple((label, start, end, None) for label, start, end
                     in row_sized_slices(calendar_grid, month_rows))
    if scheme == "per_fy":
        return tuple(("fy%04d" % year,) + calendar_grid.fy_period(year)
                     + (year,) for year in calendar_grid.fy_years())
    if scheme == "as_of_fy_end":
        # A balance "as of" a date: the window ends there and starts at the
        # beginning of the grid, so nothing before it is excluded. The date
        # is in the request, so the figure is reproducible -- which is also
        # why `ReportAgingAsOf` goes out as `ReportEndDate` rather than
        # `Today`.
        return tuple((label, first, _iso(date), None)
                     for label, date in calendar_grid.as_of_dates(today))
    if scheme == reports.UNDATED:
        # A type Intuit documents as taking no report period (ProGuide
        # Table 9-14, Table 9-15's footnote): one request, no dates, so
        # `request_body` sends no `ReportPeriod` and `can_sub_slice` has no
        # window to divide.
        return ((UNDATED_LABEL, None, None, None),)
    return ((_WHOLE_RANGE_LABELS[scheme], first, last, None),)


# The one combination of a registry entry's fan-out that is never sent:
# `IncludeSubcolumns` stacked on a request that also carries
# `SummarizeColumnsBy`.
#
# Why this pair and no other: a subcolumn fan-out across a twelve-month
# column set is the one combination likely to make a response large enough to
# matter, and the point of the subcolumn variant is to measure WHAT the
# subcolumns contain -- which one period per request already does. It bites on
# exactly the three summary types that fan `SummarizeColumnsBy` out
# (TrialBalance, BalanceSheetStandard, ProfitAndLossStandard: 4 combinations
# become 3) and on nothing else, because `CustomSummary` -- whose
# `SummarizeColumnsBy` is required and fixed at `Month` -- deliberately does
# not carry the subcolumn child at all (see reports._GROUP_PLAN).
#
# It is a pair of child names and not a predicate over values on purpose: a
# `None` value means the child is omitted, so only combinations where BOTH
# children really go out are dropped.
EXCLUDED_COMBINATION = ("IncludeSubcolumns", "SummarizeColumnsBy")


def _is_excluded(combination):
    """True when this fan-out combination is the one never sent."""
    asked = {child for child, value in combination if value is not None}
    return set(EXCLUDED_COMBINATION) <= asked


def _variants(entry):
    """The (child, value) combinations one registry entry fans out into.

    A child with several values is one request per value (the Journal's
    Posting / NonPosting, the three BudgetCriterion kinds); a `None` among
    them is the variant that omits the child, which is how a plain variant
    is kept beside the others. The product is taken in sorted child order, so a
    plan is byte-stable across runs.

    One combination of the product is excluded (`EXCLUDED_COMBINATION`
    below): `IncludeSubcolumns` is never stacked on a
    request that also carries `SummarizeColumnsBy`.
    """
    out = [()]
    for child, values in sorted(entry.extra.items()):
        if not values:
            raise PlanError("%s: %s carries no value"
                            % (entry.report_type, child))
        out = [combination + ((child, value),)
               for combination in out for value in values]
    return [combination for combination in out if not _is_excluded(combination)]


# A report key must be a key `manifest.json` accepts, which is
# `spike._MAP_KEY_RE`: letters, digits and underscores, **at most 60
# characters**. The limit is copied here rather than imported so this module
# stays free of the extractor's imports, and the suite asserts the two agree
# -- a limit that drifts apart would mean a plan whose keys the manifest
# refuses, i.e. a run that reads every report and then cannot write its own
# manifest.
_KEY_RE = re.compile(r"\A[A-Za-z0-9_]{1,60}\Z")
# A boolean child contributes its own NAME to the key (its value `1` would be
# a key nobody can read) with a leading `Include` dropped -- a mechanical cut
# of a prefix that carries no information in a key, and the four characters
# that keep the longest key inside the 60 the manifest allows:
# `InventoryStockStatusByItem_asof20010131_Accrual_IncludeSubcolumns` is 66.
_KEY_PREFIX_DROPPED = "Include"


def _key(report_type, label, basis, children, varying):
    """What one planned report is stored and reported under.

    `[A-Za-z0-9_]{1,60}`, because that is what `manifest.json`'s map keys are
    (`spike._MAP_KEY_RE`) -- which is also why a slice label carries no
    hyphen, and why an overflowing key raises here instead of being written
    and refused later.

    Only what VARIES between the requests of one report type goes in: the
    slice label, the basis, and the children the registry fans out over. The
    children every slice of that type carries identically (`ReturnRows All`,
    `ReportCalendar FiscalYear`, ...) are left out, because a key reading
    `TrialBalance_fy2000_Accrual_FiscalYear_All_All_All` says nothing a
    reader can use and its `FiscalYear` token -- the value of
    `ReportCalendar` -- reads like a year. `FiscalYear` itself is left out
    too: the per-FY label already names the year.
    """
    parts = [report_type, label]
    if basis:
        parts.append(basis)
    for child, value in children:
        if value is None or child == "FiscalYear" or child not in varying:
            continue
        if str(value) != "1":
            parts.append(str(value))
        elif child.startswith(_KEY_PREFIX_DROPPED):
            parts.append(child[len(_KEY_PREFIX_DROPPED):])
        else:
            parts.append(child)
    key = "_".join(parts)
    if not _KEY_RE.match(key):
        raise PlanError("not a manifest key: " + key[:40])
    return key


def _slice_value(entry, child, value, fiscal_year):
    """One registry value, with the planner's per-slice value filled in.

    `reports.PER_SLICE` says the registry leaves the value to the planner,
    and today exactly one child does: `FiscalYear`, which the budget request
    takes instead of a date range. Anything else marked per-slice is a
    registry entry this planner does not know how to fill, and it raises
    rather than sending the sentinel to QuickBooks.
    """
    if child == "FiscalYear":
        if fiscal_year is None:
            raise PlanError(
                "%s asks for FiscalYear on a %s slice, which has no fiscal "
                "year" % (entry.report_type, entry.periods))
        return fiscal_year
    if value == reports.PER_SLICE:
        raise PlanError(
            "%s: the registry leaves %s to the planner and the planner has "
            "no value for it" % (entry.report_type, child))
    return value


def plan(calendar_grid, verification=None, *, require_verification=True,
         accepted=None, today=None, entries=None, record_span=None,
         deduplicate=True, varying=None, event_window=None,
         month_rows=None):
    """Every report request of a run, in the order it is sent.

    `month_rows` is the row forecast a `reports.ROW_SIZED` type (the Cash
    GeneralLedger) is sliced by, {`YYYY-MM`: rows} (`row_sized_slices`);
    None plans it per fiscal quarter, which is the run's fallback when it
    has no records to forecast from.

    `event_window` is `event_window()`'s (earliest, latest): the months an
    event-dated report (`reports.EVENT_MONTHLY`, AuditTrail) must cover
    beyond the grid. None plans it over the grid's
    months only -- a run narrowed to a year window, which asks no edit
    outside it either.

    `verification` is the fiscal-year verdict. Without a passing one this
    REFUSES to plan: the per-FY and as-of grids are the requests whose
    boundaries a wrong fiscal-year convention would shift by a year, and a
    wrong boundary is invisible in the response. `require_verification=False`
    is for the dry
    run and for tests, which send nothing and have no response to read.

    `accepted` is the measured accepted column set per report type (the R5
    probe's output). A type with no entry there gets every candidate, which
    is what the probe itself starts from and what the dry run prints.

    `record_span`, when given, is the measured (earliest, latest) record date
    and is CHECKED against the grid: a grid that does not contain it would
    leave records in months no slice ever asks for, which is the one way the
    month count can be wrong in a way nothing else notices.

    `varying` is {report type: the children whose value goes into the key},
    for the types it names; any other type's are computed from its entry, as
    always. The run's in-run self-correction passes the set of the plan
    BEFORE it learned anything (`extract.LearnedRefusals`): a learned 3152
    can leave a fanned-out child with one value, and recomputing the set
    would then drop that value from the key of every remaining slice -- so a
    slice already answered under `..._Posting` would be planned again as a
    new key and asked twice. Frozen, a key only changes where a learned child
    really left the request, and only slices that carried it change.
    """
    if require_verification and not (
            verification is not None and verification.ok):
        raise FiscalYearUnverified(
            "the fiscal-year convention was not verified against QuickBooks' "
            "own report subtitle (%s), so no per-fiscal-year or as-of request "
            "is planned"
            % (verification.reason if verification is not None
               else "no verdict"))
    if record_span is not None:
        earliest, latest = record_span
        if not calendar_grid.covers(earliest, latest):
            raise PlanError(
                "the fiscal-year grid is %s..%s and the records span "
                "%s..%s, so records would fall outside every slice"
                % (calendar_grid.span() + (earliest, latest)))
    accepted = accepted or {}
    out = []
    # The EFFECTIVE plan, not the registry: a child QuickBooks measured as
    # refused for a report type is not sent again for that type (it answered
    # 3151/3152, which is a statement about the request we built). The
    # registry stays the intent -- see `reports.effective_plan()`.
    for entry in (entries or reports.effective_plan()):
        columns = ()
        if entry.columns == reports.ALL_ACCEPTED:
            columns = tuple(accepted.get(entry.report_type,
                                         column_candidates()))
        keyed = (varying or {}).get(entry.report_type)
        if keyed is None:
            keyed = {child for child, values in entry.extra.items()
                     if len(values) > 1}
        for scheme in entry.periods:
            for label, start, end, fiscal_year in entry_slices(
                    entry, scheme, calendar_grid, today, event_window,
                    month_rows):
                for basis in (entry.bases or (None,)):
                    for variant in _variants(entry):
                        children = tuple(
                            (child, _slice_value(entry, child, value,
                                                 fiscal_year))
                            for child, value in variant if value is not None)
                        out.append(PlannedReport(
                            key=_key(entry.report_type, label, basis,
                                     children, keyed),
                            report_type=entry.report_type,
                            enumeration=entry.enumeration,
                            request=entry.request, scheme=scheme, label=label,
                            from_date=start, to_date=end,
                            fiscal_year=fiscal_year, basis=basis,
                            columns=columns, children=children))
    keys = {}
    for planned in out:
        if planned.key in keys:
            raise PlanError("two planned reports share the key " + planned.key)
        keys[planned.key] = planned
    if not deduplicate:
        # `redundant_slices` needs the list BEFORE the drop, to report it.
        return tuple(out)
    return tuple(_deduplicate_bodies(out)[0])


def _deduplicate_bodies(out):
    """(the plan without redundant requests, the keys dropped).

    A distinct KEY is not a distinct REQUEST, and `keys` above is blind to
    the difference because it compares names. Two planned slices with one
    byte-identical body are the same report asked for twice: one wasted
    request and one redundant stored copy.

    The Journal is why this is checked at all. QuickBooks refuses
    `ReportBasis` for that report type -- 3151, named in its own message --
    so if the basis had left the BODY and not the KEY,
    `Journal_m202001_Accrual` and `Journal_m202001_Cash` would be two keys
    carrying one request. `effective_plan()` empties `bases` instead, so the
    two collapse into one key and one request; this is what holds that
    property rather than a comment that asserts it.

    Genuine collisions also arise in the types whose registry entry carries
    `per_fy`, `cumulative` AND `as_of_fy_end` (`InventoryStockStatusByItem`,
    `InventoryValuationSummary`). Both causes are grid arithmetic, not data:
    the grid starts on the first FY's first day, so that FY's window equals
    the `as of` window of its own end; and `cumulative` spans the whole grid,
    so it equals `as of the LAST FY end`. The later slice is dropped -- later
    in `entry.periods`' own order, so the choice is the registry's and
    deterministic -- which keeps the per-FY and cumulative labels the
    reconciliation reads and drops only the as-of copy, whose scheme exists
    to add windows the others do not have. The dropped keys are reported
    (`redundant_slices`), never silently absent.
    """
    bodies, kept, dropped = {}, [], []
    for planned in out:
        identity = body_identity(planned)
        if identity in bodies:
            dropped.append((planned.key, bodies[identity]))
            continue
        bodies[identity] = planned.key
        kept.append(planned)
    return kept, dropped


def redundant_slices(calendar_grid, today=None, entries=None, accepted=None):
    """[(dropped key, the key whose request is identical), ...].

    The visible half of `_deduplicate_bodies`: what the plan does NOT send
    because another slice sends the identical request. Reported in
    `manifest.json` and on the dry run, because a request that silently
    disappears from a plan is the same class of defect as one that silently
    duplicates.
    """
    return _deduplicate_bodies(
        plan(calendar_grid, require_verification=False, today=today,
             entries=entries, accepted=accepted, deduplicate=False))[1]


def plan_counts(planned):
    """{enumeration: count, "total": count} over a plan, for the report."""
    counts = collections.Counter(entry.enumeration for entry in planned)
    counts["total"] = len(planned)
    return dict(counts)


# THE RUN-TIME ESTIMATE, seconds per request. It is a ROUGH estimate: every
# figure below is a default taken from measured QuickBooks Desktop 2024
# runs, and a company file of another size, another machine or another
# QuickBooks build can be several times faster or slower. The printed line
# says "rough estimate" and nothing waits on it. Three kinds of figure:
#
#   MEASURED_SECONDS  per type and basis, the mean seconds of one answered
#                request (our own parse and write included).
#   ROW_RATES    a type whose cost follows its ROWS: a fixed cost per request
#                plus a cost per row, fitted through two measured requests,
#                times a default number of data rows per month.
#                  Journal: a small fixed cost per request plus a few
#                  milliseconds per row.
#                  GeneralLedger at Cash: a fixed cost of tens of seconds
#                  per request (the cash-basis recomputation) plus a few
#                  milliseconds per row, plus `CASH_LEDGER_STRUCTURAL_ROWS`
#                  once per request.
#   ASSUMED_SECONDS every other type: a stand-in from a comparable measured
#                type, named next to it, and the printed line counts them.
#
#   AuditTrail   GeneralLedger's Accrual rate per month: an audit trail is
#                transactions as entered and changed, with no basis
#                computation.
#   InventoryValuationDetail  the slowest whole-range detail request
#                (IncomeTaxDetail), used as a per-FY ceiling.
#   the as-of inventory summaries, the four aging reports, 1099Detail
#                the slowest per-FY summary request (BalanceSheetStandard at
#                Cash).
#   payroll      the cost of a refusal (a file with no payroll subscription
#                refuses every payroll report).
#   verification a budget request's cost per request.
#   probe        the probe CONVERGES on the smallest month of the type's kind
#                that holds a record and CONFIRMS once on the busiest
#                (`accepted_columns`), so its requests are charged two rates:
#                convergence at `PROBE_SMALL_SECONDS` (a near-empty Journal
#                answer), the confirmation at `PROBE_SECONDS` (a busy Journal
#                month). Charged for the EXPECTED count, not the worst case:
#                per type `PROBE_EXPECTED_PER_TYPE` + `PROBE_CONFIRMATIONS`; a
#                type whose first answer maps exactly costs 2. The worst case
#                (`probe_worst_case`) is the cap's, not the clock's. The Cash
#                GeneralLedger is charged its own rates (`PROBE_TYPE_SECONDS`):
#                it is probed at Cash, where even an empty month pays the fixed
#                recomputation. A payroll detail type on a file with no payroll
#                subscription stops on QuickBooks' file-state refusal
#                (`PROBE_FEATURE_GAP_REQUESTS`) at the refusal's rate.
MEASURED_SECONDS = {
    ("TrialBalance", "Accrual"): 0.275,
    ("TrialBalance", "Cash"): 5.326,
    ("BalanceSheetStandard", "Accrual"): 0.178,
    ("BalanceSheetStandard", "Cash"): 5.370,
    ("ProfitAndLossStandard", "Accrual"): 0.138,
    ("ProfitAndLossStandard", "Cash"): 3.203,
    ("SalesTaxLiability", "Accrual"): 0.735,
    ("ProfitAndLossBudgetOverview", None): 0.079,
}
# The Cash GeneralLedger's STRUCTURAL rows (an account's header and total)
# come once per REQUEST, not once per month, so the estimate charges them per
# request and the per-month default below counts data rows only.
CASH_LEDGER_STRUCTURAL_ROWS = 211
# (type, basis) -> ((rows, seconds), (rows, seconds), DATA rows per month,
# why). The basis is the PLANNED one: the Journal's is None (it refuses
# ReportBasis, so the effective plan sends none).
ROW_RATES = {
    ("Journal", None): (
        (487, 3.3), (3103, 20.0), 1082.431,
        "rough default: a fixed cost per request and a cost per row, "
        "through two measured requests; a default of data rows per month"),
    ("GeneralLedger", "Cash"): (
        (3579, 52.8), (9859, 97.7), 1231.043,
        "rough default: a fixed cost per request and a cost per row, "
        "through two measured requests; a default of data rows per month, "
        "+ the structural rows once per request"),
}
# Rows a request carries whatever its period (`CASH_LEDGER_STRUCTURAL_ROWS`).
ROW_STRUCTURE = {("GeneralLedger", "Cash"): CASH_LEDGER_STRUCTURAL_ROWS}
# Months one request of a scheme covers, for a ROW_RATES type; a
# `reports.ROW_SIZED` slice covers the months between its own dates.
_SCHEME_MONTHS = {"monthly": 1, "quarterly": 3, reports.EVENT_MONTHLY: 1}
_SUMMARY_STAND_IN = (5.37, "BalanceSheetStandard at Cash")
ASSUMED_SECONDS = {
    "AuditTrail": (0.666, "GeneralLedger's Accrual mean per month"),
    "InventoryValuationDetail": (16.84, "IncomeTaxDetail's whole-range "
                                        "request, as a per-FY ceiling"),
    "InventoryStockStatusByItem": _SUMMARY_STAND_IN,
    "InventoryValuationSummary": _SUMMARY_STAND_IN,
    "InventoryValuationSummaryBySite": _SUMMARY_STAND_IN,
    "APAgingDetail": _SUMMARY_STAND_IN,
    "APAgingSummary": _SUMMARY_STAND_IN,
    "ARAgingDetail": _SUMMARY_STAND_IN,
    "ARAgingSummary": _SUMMARY_STAND_IN,
    "1099Detail": _SUMMARY_STAND_IN,
    "BalanceSheetBudgetOverview": (0.079, "ProfitAndLossBudgetOverview"),
}
# A type no table knows (a plan that asks for a rendering again): the most
# expensive per-request figure above, the Cash GeneralLedger's fixed cost.
UNKNOWN_SECONDS = 27.2
PAYROLL_REFUSAL_SECONDS = 0.06
_PAYROLL_ENUMERATIONS = ("PayrollSummaryReportType", "PayrollDetailReportType")
PROBE_SECONDS = 20.0
PROBE_SMALL_SECONDS = 0.4
PROBE_EXPECTED_PER_TYPE = 14
PROBE_CONFIRMATIONS = 1
PROBE_FEATURE_GAP_REQUESTS = 2
VERIFICATION_SECONDS = 0.08
LEGACY_SECONDS = 1.0
# The record phase, as a rough default rate per record the spike counted
# (lists and transactions together, line and posting passes included): about
# 0.039 s a record, i.e. roughly an hour for 100,000 records. A company file
# with many lines per transaction is slower, a list-heavy one faster.
RECORD_SECONDS_PER_RECORD = 0.039


def record_phase_seconds(records):
    """The rough record-phase estimate for `records` counted records (None
    or a negative count is 0: nothing measured, nothing charged)."""
    if isinstance(records, bool) or not isinstance(records, (int, float)):
        return 0.0
    return max(0.0, float(records)) * RECORD_SECONDS_PER_RECORD


def _row_rate(key):
    """(fixed seconds per request, seconds per row) through two points."""
    (rows_a, seconds_a), (rows_b, seconds_b) = ROW_RATES[key][:2]
    per_row = (seconds_b - seconds_a) / float(rows_b - rows_a)
    return seconds_a - rows_a * per_row, per_row


def _months_spanned(from_date, to_date):
    """How many calendar months a period's two dates reach."""
    start, end = _as_date(from_date), _as_date(to_date)
    return (end.year - start.year) * 12 + end.month - start.month + 1


def _request_rows(key, planned):
    """The rows the estimate expects one ROW_RATES request to carry, or
    None when its scheme has no month count."""
    if planned.scheme in _SCHEME_MONTHS:
        months = _SCHEME_MONTHS[planned.scheme]
    elif (planned.scheme == reports.ROW_SIZED and planned.from_date
          and planned.to_date):
        months = _months_spanned(planned.from_date, planned.to_date)
    else:
        return None
    return ROW_STRUCTURE.get(key, 0) + ROW_RATES[key][2] * months


def request_seconds(planned):
    """(seconds, measured?) the estimate charges one planned request."""
    measured = MEASURED_SECONDS.get((planned.report_type, planned.basis))
    if measured is not None:
        return measured, True
    key = (planned.report_type, planned.basis)
    rows = _request_rows(key, planned) if key in ROW_RATES else None
    if rows is not None:
        fixed, per_row = _row_rate(key)
        return fixed + per_row * rows, True
    if planned.report_type in ASSUMED_SECONDS:
        return ASSUMED_SECONDS[planned.report_type][0], False
    if planned.enumeration in _PAYROLL_ENUMERATIONS:
        return PAYROLL_REFUSAL_SECONDS, False
    # An estimate never stops a run.
    return UNKNOWN_SECONDS, False


def stand_in_month_rows(calendar_grid):
    """A `month_rows` for a plan laid out before any record is read (the dry
    run, the pre-flight's estimate): every month at the estimate's own
    default of Cash data rows (`ROW_RATES`) -- the uniform assumption the
    estimate already rests on, so the printed minutes describe row-sized
    slices and not quarters. The run itself forecasts from its records
    (`extract.cash_ledger_month_rows`)."""
    rows = int(round(ROW_RATES[("GeneralLedger", "Cash")][2]))
    return {start[:7]: rows for _label, start, _end in calendar_grid.months()}


def _cash_ledger_empty_seconds():
    """A Cash GeneralLedger request over an empty month: the fit's fixed
    cost plus its structural rows."""
    fixed, per_row = _row_rate(("GeneralLedger", "Cash"))
    return fixed + per_row * CASH_LEDGER_STRUCTURAL_ROWS


# The probed types whose probe requests have their own
# measured rates, as (convergence over the smallest month, confirmation over
# the busiest). GeneralLedger is probed at Cash (its first basis).
PROBE_TYPE_SECONDS = {
    "GeneralLedger": (_cash_ledger_empty_seconds(),
                      ROW_RATES[("GeneralLedger", "Cash")][0][1]),
}


def _probe_feature_gap(report_type):
    entry = reports.PLAN_BY_TYPE.get(report_type)
    return entry is not None and entry.enumeration in _PAYROLL_ENUMERATIONS


def probe_type_seconds(report_type, count):
    """What the estimate charges `count` probe requests of one type: the
    last `PROBE_CONFIRMATIONS` at the busy-month rate, the rest at the
    small-month rate; a payroll type (refused for the file's state) at the
    refusal's rate."""
    count = int(count)
    if _probe_feature_gap(report_type):
        return count * PAYROLL_REFUSAL_SECONDS
    small, busy = PROBE_TYPE_SECONDS.get(
        report_type, (PROBE_SMALL_SECONDS, PROBE_SECONDS))
    confirmations = min(count, PROBE_CONFIRMATIONS)
    return (count - confirmations) * small + confirmations * busy


def probe_request_seconds(report_type):
    """What the estimate charges one probe request of `report_type` that is
    a confirmation over the busiest month (a lone request)."""
    return probe_type_seconds(report_type, 1)


def estimate(planned, probe=0, legacy=0, verification=0, records=None):
    """What the report phase is expected to take, from the tables above.

    {"seconds": the report phase, "measured": the part charged at a measured
    rate (MEASURED_SECONDS and ROW_RATES), "assumed": the rest,
    "assumed_types": the planned types charged an assumption, "by_type":
    seconds per planned type, "record_seconds": the record phase for
    `records` counted records (`record_phase_seconds`), "with_records": the
    report phase + the record phase}. `probe` is a
    request COUNT charged `PROBE_SECONDS` each, or a {type: count} map with
    each type charged `probe_type_seconds(type, count)`; the caller passes
    `probe_expected_by_type()` (see `PROBE_SECONDS`).
    """
    measured = assumed = 0.0
    assumed_types = set()
    by_type = collections.Counter()
    for item in planned:
        seconds, is_measured = request_seconds(item)
        by_type[item.report_type] += seconds
        if is_measured:
            measured += seconds
        else:
            assumed += seconds
            assumed_types.add(item.report_type)
    if isinstance(probe, dict):
        probe_seconds = sum(probe_type_seconds(name, count)
                            for name, count in probe.items())
    else:
        probe_seconds = int(probe) * PROBE_SECONDS
    overhead = (probe_seconds
                + int(verification) * VERIFICATION_SECONDS
                + int(legacy) * LEGACY_SECONDS)
    total = measured + assumed + overhead
    return {"seconds": total, "measured": measured,
            "assumed": assumed + overhead,
            "assumed_types": sorted(assumed_types),
            "by_type": dict(by_type),
            "record_seconds": record_phase_seconds(records),
            "with_records": total + record_phase_seconds(records)}


def probe_expected(types=None):
    """The probe requests the estimate charges, summed over the probed
    types (`probe_expected_by_type`)."""
    return sum(probe_expected_by_type(types).values())


def probe_expected_by_type(types=None):
    """{probed type: expected probe requests}: the convergence
    (`PROBE_EXPECTED_PER_TYPE`) plus the confirmation, or the file-state
    refusal's `PROBE_FEATURE_GAP_REQUESTS` for a payroll type -- an upper
    estimate (see `PROBE_SECONDS`)."""
    return {name: (PROBE_FEATURE_GAP_REQUESTS if _probe_feature_gap(name)
                   else PROBE_EXPECTED_PER_TYPE + PROBE_CONFIRMATIONS)
            for name in (column_probe_types() if types is None else types)}


def dry_run_shapes(calendar_grid, today=None, entries=None):
    """One planned report per distinct request SHAPE, for the dry run.

    The dry run exists to be read and to be validated against the XSD, and
    thousands of requests that differ only in two dates are neither:
    the period
    values are data, the shape is the contract. So the first slice of each
    (type, scheme, basis, variant) stands for all of them -- the same rule
    the record queries follow, where a sliced family prints both shapes it
    can be planned as rather than one request per year.

    The planned COUNT is reported next to it (`plan_counts`), so the size of
    the run is known before it starts rather than discovered at hour nine.
    """
    seen, out = set(), []
    for planned in plan(calendar_grid, require_verification=False,
                        today=today, entries=entries):
        # `FiscalYear` is period data like the two dates, not shape: without
        # this the budget types would print hundreds of shapes that differ only
        # in a year, and the dry run would be as unreadable as the slice list
        # it stands in for.
        shape = (planned.report_type, planned.scheme, planned.basis,
                 tuple((child, value) for child, value in planned.children
                       if child != "FiscalYear"))
        if shape in seen:
            continue
        seen.add(shape)
        out.append(planned)
    return tuple(out)


# ---------------------------------------------------------------------------
# The sub-slice ladder
# ---------------------------------------------------------------------------

# The grains a failing slice is re-asked in, coarsest first, and the depth
# limit on them. "Depth" counts SPLITS, not grains: a slice that is
# already a month splits into weeks (depth 1) and then into days (depth 2),
# while a whole-range slice splits into months (1), weeks (2) and days (3) --
# which is the deepest ladder there is, because `sub_slices` has no grain
# finer than a day and a day cannot be split at all.
SUB_SLICE_GRAINS = ("month", "week", "day")
MAX_SUB_SLICE_DEPTH = 3

# A sub-slice key is the planned key plus the sub-period's own label. It is
# NOT a `manifest.json` map key -- the manifest carries one aggregate per
# report type and the per-slice evidence lives in the append-only sidecar --
# so the 60-character limit `_KEY_RE` enforces does not apply to it. What does
# apply is that the key is a path component (`raw/reports/<key>-page-0001.xml.gz`
# and `reports/<key>.json`), i.e. `extract._SAFE_PART_RE`'s 80 characters. The
# suite asserts the two limits agree, the same way it does for the 60.
_SUB_KEY_RE = re.compile(r"\A[A-Za-z0-9_]{1,80}\Z")


def _month_parts(start, end):
    """The calendar months of a period, clipped to it."""
    out = []
    year, month = start.year, start.month
    while datetime.date(year, month, 1) <= end:
        first = max(datetime.date(year, month, 1), start)
        last = min(datetime.date(year, month, _last_day(year, month)), end)
        out.append(("m%04d%02d" % (year, month), first, last))
        year, month = (year + 1, 1) if month == 12 else (year, month + 1)
    return out


def _week_parts(start, end):
    """Calendar weeks of a period, cut at the period's own ends.

    A week starts on Monday (`date.weekday() == 0`), so the cuts are
    QuickBooks-independent calendar weeks; the first and last part are the
    partial weeks the period begins and ends in. Applied only to a period
    inside one month (see `sub_slices`), which is what "weeks cut at the month
    boundary with no overlap" means: no part spans two months, and the parts
    are contiguous.
    """
    out = []
    first = start
    while first <= end:
        last = min(first + datetime.timedelta(days=6 - first.weekday()), end)
        out.append(("w%s" % first.strftime("%Y%m%d"), first, last))
        first = last + datetime.timedelta(days=1)
    return out


def _day_parts(start, end):
    out, day = [], start
    while day <= end:
        out.append(("d%s" % day.strftime("%Y%m%d"), day, day))
        day = day + datetime.timedelta(days=1)
    return out


_SUB_SLICE_PARTS = {"month": _month_parts, "week": _week_parts,
                    "day": _day_parts}


def sub_slices(from_date, to_date):
    """(grain, ((label, from, to), ...)) for the next finer grain of a period.

    The ladder is month -> week -> day, and the grain chosen is the
    coarsest one that really divides the period: a long window splits into
    months, a month into weeks, a week into days. A period a grain does not
    divide (a month's month split is the month itself) falls through to the
    next grain, so the function cannot return the period it was given and a
    caller cannot loop on it. A single day has no finer grain: `(None, ())`.

    Pure arithmetic, like every other period function here. WHICH failure may
    trigger a split is a QuickBooks fact and lives in `extract.py`.
    """
    start, end = _as_date(from_date), _as_date(to_date)
    if end < start:
        raise PlanError("a period ends before it starts")
    for grain in SUB_SLICE_GRAINS:
        parts = _SUB_SLICE_PARTS[grain](start, end)
        if len(parts) > 1:
            return grain, tuple((label, _iso(first), _iso(last))
                                for label, first, last in parts)
    return None, ()


def sub_slice_key(base_key, label):
    """The key one sub-slice is stored and recorded under.

    The PLANNED key plus the sub-period's own label, never nested. Every
    label names an absolute period (`m201503`, `w20150302`, `d20150305`), so
    one suffix is unique on its own -- and nesting them would overflow: the
    longest planned key is 58 characters, a range slice can take three levels
    (months, weeks, days) and 58 + 3 x 10 is 88 against the 80 a path
    component may have, so a deep split of a long-keyed slice would fail on
    its key instead of being read.
    """
    key = "%s_%s" % (base_key, label)
    if not _SUB_KEY_RE.match(key):
        raise PlanError("not a sub-slice key: " + key[:40])
    return key


def can_sub_slice(planned):
    """Whether this planned report has a date range to split at all.

    A budget request carries a `FiscalYear` instead of a `ReportPeriod` (it is
    the one group that declares it, and `request_body` sends no period next to
    it), so there is no window to divide: a failing budget slice is a refusal
    or an error entry with its code, never a split.

    The test is the SAME one `request_body` applies -- does this entry ask for
    a `FiscalYear`? -- and not "does it have two dates". A budget slice does
    have two dates: `plan()` fills them from the fiscal-year scheme and
    `request_body` then drops them, so a `from_date` test would split a
    request whose window QuickBooks never saw, into twelve identical copies
    of itself, and again, and again.

    A POSITION (`reports.slice_class`: an as-of slice, a balance, an aging, a
    quantity on hand) is never divided either. Its answer is a state as of
    the window's end, so a month's answer is another date's state and no set
    of them is the parent's figure -- an A/P aging as of a fiscal-year end
    split into one-month aging reports would answer every one of them while
    its own figure was asked by none. Only a FLOW, whose rows the months
    partition, takes the ladder.
    """
    if any(child == "FiscalYear" for child, _value in planned.children):
        return False
    if reports.is_position(planned.report_type, planned.scheme):
        return False
    return planned.from_date is not None and planned.to_date is not None


def fan_out_identity(key, report_type, label, basis, child, entries=None):
    """(value of `child` under `key`, whether this plan spells `key` at all).

    A sidecar line records the type, the label and the basis but not the
    children, so which fan-out variant a stored slice is must be recovered by
    REBUILDING the key with the plan's own `_key()` for every variant the
    entry has, and seeing which one matches. No key is parsed and no suffix
    is matched by hand: if `_key()` ever spells a key differently, this
    answers "no match" instead of answering wrongly.

    The second element is what the single-value form cannot say, and the
    distinction is load-bearing because the Journal's
    `ReportPostingStatusFilter` is measured refused (3151) and left the plan.
    Three answers, not two:

      `(value, True)`   the slice carried that value of the child;
      `(None, True)`    this plan does spell this key, and the shape it
                        spells carries no `child` at all -- the UNFILTERED
                        request, which is what the Journal is;
      `(None, False)`   no variant of this entry spells this key, so the key
                        was written by another plan (or is corrupt) and
                        nothing about it may be assumed.

    A sub-slice key (`<planned key>_<label>`) is resolved by its caller
    through the sidecar's own `split_of`, which is the planned key.
    """
    entry = None
    for candidate in (entries if entries is not None
                      else reports.effective_plan()):
        if candidate.report_type == report_type:
            entry = candidate
            break
    if entry is None:
        return (None, False)
    varying = {name for name, items in entry.extra.items() if len(items) > 1}
    for variant in _variants(entry):
        children = tuple((name, value) for name, value in variant
                         if value is not None)
        try:
            rebuilt = _key(report_type, label, basis, children, varying)
        except PlanError:
            continue
        if rebuilt == key:
            return (dict(children).get(child), True)
    return (None, False)


def fan_out_value(key, report_type, label, basis, child, entries=None):
    """Which value of `child` the report stored under `key` carried, or None.

    The value-only form of `fan_out_identity`, kept for callers that cannot
    act on the difference between "the shape carries no such child" and "no
    shape of this entry spells that key". A caller that CAN act on it must
    use `fan_out_identity`, because reading the two as one answer is how an
    unfiltered Journal slice would be mistaken for a slice nobody could
    classify.
    """
    return fan_out_identity(key, report_type, label, basis, child,
                            entries)[0]


def sub_slice_reports(planned, depth=0, root_key=None):
    """((PlannedReport, grain), ...): one planned report per sub-period.

    Each one is the parent with its own key, label and period -- the same
    request in every other respect, because a sub-slice asks the same question
    over a shorter window. The parent is NOT one of them: it failed, and the
    run records it as `split` rather than as read.

    `root_key` is the PLANNED slice's key, which the caller carries down the
    ladder so a key never nests two sub-labels (see `sub_slice_key`).
    """
    if int(depth) >= MAX_SUB_SLICE_DEPTH or not can_sub_slice(planned):
        return ()
    grain, parts = sub_slices(planned.from_date, planned.to_date)
    if not parts:
        return ()
    base = root_key or planned.key
    return tuple(
        (planned._replace(key=sub_slice_key(base, label), label=label,
                          from_date=start, to_date=end), grain)
        for label, start, end in parts)


# ---------------------------------------------------------------------------
# The two single requests a run sends before the plan
# ---------------------------------------------------------------------------

# The fiscal-year verification reads QuickBooks' own subtitle for a FISCAL
# YEAR, so the request has to be one that takes a fiscal year rather than a
# date range -- and `BudgetSummaryReportQuery` is the only group that
# declares `FiscalYear` (`reports.REQUEST_CHILDREN`). The order is measured
# too: the P&L forms answer with a month range ("February 2020 through
# January 2021"), which states the START of the fiscal year as well as its
# end, while the balance forms answer "As of January 31, 2021" and so can
# only confirm the end. An off-by-one-year grid is caught by either, but only
# the P&L form catches a wrong first month in one request, so the P&L forms
# come first.
FY_VERIFICATION_TYPES = ("ProfitAndLossBudgetOverview",
                         "ProfitAndLossBudgetVsActual",
                         "ProfitAndLossBudgetPerformance",
                         "BalanceSheetBudgetOverview",
                         "BalanceSheetBudgetVsActual")
# At most this many requests are spent looking for a subtitle to read. More
# than one candidate exists because a company file may hold no budget for a
# given fiscal year at all, and a response with no subtitle verifies nothing.
FY_VERIFICATION_BUDGET = 10
_FY_VERIFY_PREFIX = "fyv"


def _fy_verification_report(entry, year):
    """One budget request for one fiscal year, with its own key.

    Its key is deliberately NOT the planned key of the same request: the plan
    sends that one too, under its own key, and two responses stored under one
    key would lose one of them. The handful of requests this costs is the
    whole price of verifying the convention.
    """
    children = []
    for child, values in sorted(entry.extra.items()):
        value = values[0]
        if value is None:
            continue
        children.append((child, _slice_value(entry, child, value, year)))
    return PlannedReport(
        key="%s_%s_fy%04d" % (_FY_VERIFY_PREFIX, entry.report_type,
                              int(year)),
        report_type=entry.report_type, enumeration=entry.enumeration,
        request=entry.request, scheme="per_fy", label="fy%04d" % int(year),
        from_date=None, to_date=None, fiscal_year=int(year), basis=None,
        columns=(), children=tuple(children))


def fiscal_year_verification(calendar_grid, today=None, entries=None):
    """((PlannedReport, (planned from, planned to)), ...) to try in order.

    One per (fiscal year, budget report kind): the caller sends them until one
    answers with a subtitle `subtitle_period()` can read, and compares that
    with the planned period next to it. The years are the grid's first fiscal
    year (over long ago, so its subtitle is the unambiguous case), the fiscal
    year containing `today` (the one QuickBooks truncates at the run date,
    which `verify_fiscal_year` accepts) and the grid's last one -- so a file
    that budgets only recent years still verifies.
    """
    # The REGISTRY, not the plan: the verification is a precondition of the
    # phase rather than one of its reports, so it must not depend on which
    # types a given run happens to plan.
    plan_by_type = dict(reports.REGISTRY_BY_TYPE)
    plan_by_type.update({entry.report_type: entry for entry in (entries or ())})
    today = _as_date(today or datetime.date.today())
    years, out = [], []
    for year in (calendar_grid.first_fy, calendar_grid.fy_of(today),
                 calendar_grid.last_fy):
        if year in years or not (calendar_grid.first_fy <= year
                                 <= calendar_grid.last_fy):
            continue
        years.append(year)
    for year in years:
        for report_type in FY_VERIFICATION_TYPES:
            entry = plan_by_type.get(report_type)
            if entry is None or "FiscalYear" not in (
                    reports.REQUEST_CHILDREN.get(entry.request) or {}):
                continue
            if len(out) >= FY_VERIFICATION_BUDGET:
                return tuple(out)
            out.append((_fy_verification_report(entry, year),
                        calendar_grid.fy_period(year)))
    return tuple(out)


def probe_report(entry, columns, period):
    """The one request R5's probe sends for one report type.

    It is the type's own request shape -- the first combination of its
    fan-out, i.e. the plain variant, and its first basis -- over one probe
    period (`probe_periods`: a month that holds records),
    carrying `columns`. The shape matters: an accepted column set
    measured on one shape says nothing about another, which is why the probe
    builds the request from the registry entry rather than from a bare type
    element.
    """
    if "IncludeColumn" not in (reports.REQUEST_CHILDREN.get(entry.request)
                               or {}):
        raise PlanError("%s declares no IncludeColumn, so there is nothing to "
                        "probe" % entry.request)
    from_date, to_date = period
    if reports.UNDATED in entry.periods:
        # Intuit documents the type as taking no report period, so the probe
        # asks it with none, exactly like its own slice: a one-day period
        # would be refused for the period and measure no column at all.
        from_date = to_date = None
    children = tuple(
        (child, _slice_value(entry, child, value, None))
        for child, value in _variants(entry)[0] if value is not None)
    return PlannedReport(
        key="probe_%s" % entry.report_type, report_type=entry.report_type,
        enumeration=entry.enumeration, request=entry.request, scheme="probe",
        label="probe", from_date=from_date, to_date=to_date, fiscal_year=None,
        basis=(entry.bases or (None,))[0], columns=tuple(columns),
        children=children)


def grid_for_years(first_year, last_year, month_name=None):
    """The calendar a run uses, from the extraction's own year range.

    `month_name` is the Company record's `FirstMonthFiscalYear`. It defaults
    to the assumed first month (January) so the dry run and the suite can
    build a grid without a company record; a real run passes the field it
    read, and `calendar_from_company` refuses a record that does not carry
    it.
    """
    return FiscalCalendar.from_month_name(
        month_name or FIRST_MONTH_FISCAL_YEAR_ASSUMED, first_year, last_year)


if __name__ == "__main__":
    grid = grid_for_years(2000, 2028)
    whole = plan(grid, require_verification=False)
    counts = plan_counts(whole)
    print("fiscal years %d-%d, first month %s: %d months, %d fiscal years, "
          "%d as-of dates"
          % (grid.first_fy, grid.last_fy,
             _calendar.month_name[grid.first_month], len(grid.months()),
             len(grid.fy_years()), len(grid.as_of_dates())))
    print("planned report requests: %d" % counts["total"])
    for name, count in sorted(counts.items()):
        if name != "total":
            print("    %-28s %5d" % (name, count))
    print("column probe: %d types declare IncludeColumn, %d candidates, "
          "worst case %d requests"
          % (len(column_probe_types()), len(column_candidates()),
             probe_worst_case()))
    print("distinct request shapes: %d" % len(dry_run_shapes(grid)))
