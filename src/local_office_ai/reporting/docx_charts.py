"""Native OOXML charts embedded in a Word report.

python-docx has no chart API, so this module writes the chart part and the
inline drawing itself.  The chart cache contains the exact ``Decimal`` values
already approved in :class:`ReportChart`; Word therefore displays real data even
before any recalculation.  No chart is created without at least one real value.
"""

from __future__ import annotations

from decimal import Decimal
from typing import Any
from xml.sax.saxutils import escape

from local_office_ai.reporting.charts import ChartSeries, ReportChart

CHART_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
CHART_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
)
_CHART_URI = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_COLORS = ("1F3A5F", "2E7D6B", "B45F06", "7B3F9E", "C0504D", "4F6228", "8064A2", "2F75B5")


def _num(value: Decimal | None) -> str:
    if value is None:
        return ""
    return format(value, "f")


def _rich_text(text: str, *, size: int = 1200, bold: bool = True) -> str:
    return (
        "<a:pPr algn=\"r\" rtl=\"1\"/>"
        f"<a:r><a:rPr lang=\"fa-IR\" sz=\"{size}\" b=\"{1 if bold else 0}\"/>"
        f"<a:t>{escape(text)}</a:t></a:r>"
    )


def _title(text: str) -> str:
    return (
        "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>"
        f"<a:p>{_rich_text(text, size=1400)}</a:p></c:rich></c:tx>"
        "<c:overlay val=\"0\"/></c:title>"
    )


def _axis_title(text: str) -> str:
    if not text:
        return ""
    return (
        "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>"
        f"<a:p>{_rich_text(text, size=1000, bold=False)}</a:p></c:rich></c:tx>"
        "<c:overlay val=\"0\"/></c:title>"
    )


def _series_xml(
    index: int,
    series: ChartSeries,
    categories: list[str],
    *,
    line: bool,
) -> str:
    color = _COLORS[index % len(_COLORS)]
    points = "".join(
        f'<c:pt idx="{position}"><c:v>{_num(value)}</c:v></c:pt>'
        for position, value in enumerate(series.values)
        if value is not None
    )
    category_points = "".join(
        f'<c:pt idx="{position}"><c:v>{escape(str(category))}</c:v></c:pt>'
        for position, category in enumerate(categories)
    )
    if line:
        shape = (
            f'<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:ln></c:spPr>'
            '<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>'
        )
    else:
        shape = f'<c:spPr><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></c:spPr>'
    return (
        f'<c:ser><c:idx val="{index}"/><c:order val="{index}"/>'
        f'<c:tx><c:strRef><c:f>Report!$B$1</c:f><c:strCache><c:ptCount val="1"/>'
        f'<c:pt idx="0"><c:v>{escape(series.name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
        f"{shape}"
        f'<c:cat><c:strRef><c:f>Report!$A$2:$A${len(categories) + 1}</c:f>'
        f'<c:strCache><c:ptCount val="{len(categories)}"/>{category_points}</c:strCache></c:strRef></c:cat>'
        f'<c:val><c:numRef><c:f>Report!$B$2:$B${len(categories) + 1}</c:f>'
        f'<c:numCache><c:formatCode>General</c:formatCode>'
        f'<c:ptCount val="{len(series.values)}"/>{points}</c:numCache></c:numRef></c:val>'
        + ('<c:smooth val="0"/>' if line else "")
        + "</c:ser>"
    )


def _axes_xml(unit: str) -> str:
    category_axis = (
        '<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
        '<c:delete val="0"/><c:axPos val="b"/>'
        '<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/>'
        '<c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
        '<c:crossAx val="222222222"/><c:crosses val="autoZero"/><c:auto val="1"/>'
        '<c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>'
    )
    value_axis = (
        '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
        '<c:delete val="0"/><c:axPos val="l"/>'
        + _axis_title(unit or "مقدار")
        + '<c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="0"/>'
        '<c:majorTickMark val="out"/><c:minorTickMark val="none"/>'
        '<c:tickLblPos val="nextTo"/><c:crossAx val="111111111"/>'
        '<c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>'
    )
    return category_axis + value_axis


def chart_xml(chart: ReportChart) -> str:
    chart.ensure_valid()
    line = chart.kind == "line"
    if line:
        plot = (
            '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>'
            + "".join(
                _series_xml(index, series, chart.categories, line=True)
                for index, series in enumerate(chart.series)
            )
            + '<c:marker val="1"/><c:axId val="111111111"/><c:axId val="222222222"/></c:lineChart>'
        )
    else:
        direction = "bar" if chart.kind == "bar" else "col"
        plot = (
            f'<c:barChart><c:barDir val="{direction}"/><c:grouping val="clustered"/>'
            '<c:varyColors val="0"/>'
            + "".join(
                _series_xml(index, series, chart.categories, line=False)
                for index, series in enumerate(chart.series)
            )
            + '<c:axId val="111111111"/><c:axId val="222222222"/></c:barChart>'
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<c:date1904 val="0"/><c:lang val="fa-IR"/><c:roundedCorners val="0"/>'
        "<c:chart>"
        + _title(chart.title)
        + '<c:autoTitleDeleted val="0"/>'
        + '<c:plotArea><c:layout/>'
        + plot
        + _axes_xml(chart.unit)
        + "</c:plotArea>"
        '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'
        '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/>'
        "</c:chart></c:chartSpace>"
    )


def add_chart_to_paragraph(
    document: Any,
    paragraph: Any,
    chart: ReportChart,
    *,
    index: int,
    width_cm: float = 16.0,
    height_cm: float = 8.0,
) -> None:
    """Embed one native chart in an existing paragraph."""

    from docx.opc.packuri import PackURI
    from docx.opc.part import Part
    from docx.oxml import parse_xml

    part = Part(
        PackURI(f"/word/charts/chart{index}.xml"),
        CHART_CONTENT_TYPE,
        chart_xml(chart).encode("utf-8"),
        document.part.package,
    )
    relationship_id = document.part.relate_to(part, CHART_REL_TYPE)
    width = int(width_cm * 360000)
    height = int(height_cm * 360000)
    drawing = (
        '<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{width}" cy="{height}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:docPr id="{1000 + index}" name="Chart {index}"/>'
        "<wp:cNvGraphicFramePr/>"
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
        f'<c:chart r:id="{relationship_id}"/>'
        "</a:graphicData></a:graphic></wp:inline></w:drawing>"
    )
    run = paragraph.add_run()
    run._r.append(parse_xml(drawing))
