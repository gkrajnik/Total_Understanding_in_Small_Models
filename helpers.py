import torch as th
import matplotlib.pyplot as plt
import matplotlib.patches as patches
import seaborn as sns
from alg_zoo.tasks import *


class _ExcelFormula:
    """An Excel formula plus its computed result, for readers without Excel."""

    def __init__(self, expression, result):
        self.expression = expression
        self.result = result


def _excel_column(index):
    name = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        name = chr(65 + remainder) + name
    return name


def _heatmap_table_header_row(image_height):
    """Reserve the image height plus six blank rows before the table."""
    import math

    return 4 + math.ceil(image_height * 72 / 96 / 20) + 6


def _write_calculation_xlsx(path, sheets, decimals):
    """Write a formatted, formula-bearing XLSX using only the standard library.

    Formulas are assembled with logical header row 5 / data row 6. When a
    heatmap is placed above a table, both the table and its references move.
    Numeric cells retain full values; the number format controls rounding.
    Formula results are cached so previews work before Excel recalculates.
    """
    import math
    import re
    import xml.etree.ElementTree as ET
    from zipfile import ZIP_DEFLATED, ZipFile

    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    package_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    ET.register_namespace("", ns)
    ET.register_namespace("r", rel_ns)
    xdr_ns = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    art_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ET.register_namespace("xdr", xdr_ns)
    ET.register_namespace("a", art_ns)
    offsets = {sheet["name"]: sheet.get("header_row", 5) - 5 for sheet in sheets}

    def move_formula(expression, sheet_name):
        # Match a whole quoted-sheet reference and optional range at once.
        pattern = r"(?:'([^']+)'!)?(\$?[A-Z]+\$?)(\d+)(?::(\$?[A-Z]+\$?)(\d+))?"

        def move(match):
            other, column, row, end_column, end_row = match.groups()
            shift = offsets[other or sheet_name]
            prefix = f"'{other}'!" if other else ""
            result = f"{prefix}{column}{int(row) + shift}"
            if end_column:
                result += f":{end_column}{int(end_row) + shift}"
            return result

        return re.sub(pattern, move, expression)

    def element(parent, tag, **attributes):
        return ET.SubElement(parent, f"{{{ns}}}{tag}", attributes)

    def xml(root):
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)

    def write_cell(row, address, value, style, sheet_name=None):
        if value is None:
            return
        cell = element(row, "c", r=address, s=str(style))
        if isinstance(value, _ExcelFormula):
            element(cell, "f").text = move_formula(value.expression.lstrip("="), sheet_name)
            value = value.result
        if isinstance(value, (int, float)):
            if not math.isfinite(value):
                cell.set("t", "e")
                element(cell, "v").text = "#NUM!"
            else:
                element(cell, "v").text = str(value)
        else:
            cell.set("t", "inlineStr")
            element(element(cell, "is"), "t").text = str(value)

    styles = ET.Element(f"{{{ns}}}styleSheet")
    formats = element(styles, "numFmts", count="1")
    element(formats, "numFmt", numFmtId="164",
            formatCode="0" if decimals == 0 else "0." + "0" * decimals)
    fonts = element(styles, "fonts", count="3")
    for size, bold, color in [(11, False, "FF203040"),
                               (18, True, "FFFFFFFF"),
                               (11, True, "FFFFFFFF")]:
        font = element(fonts, "font")
        element(font, "sz", val=str(size))
        element(font, "name", val="Calibri")
        element(font, "color", rgb=color)
        if bold:
            element(font, "b")
    fills = element(styles, "fills", count="4")
    for pattern, color in [("none", None), ("gray125", None),
                            ("solid", "FF203D5B"), ("solid", "FFEAF3FA")]:
        fill = element(element(fills, "fill"), "patternFill", patternType=pattern)
        if color:
            element(fill, "fgColor", rgb=color)
            element(fill, "bgColor", indexed="64")
    borders = element(styles, "borders", count="1")
    border = element(borders, "border")
    for edge in ["left", "right", "top", "bottom", "diagonal"]:
        element(border, edge)
    base_styles = element(styles, "cellStyleXfs", count="1")
    element(base_styles, "xf", numFmtId="0", fontId="0", fillId="0", borderId="0")
    cell_styles = element(styles, "cellXfs", count="8")
    # default, title, description, header, text, value, integer, formula
    for font, fill, number, wrap in [(0, 0, 0, False), (1, 2, 0, False),
                                     (0, 0, 0, True), (2, 2, 0, True),
                                     (0, 0, 0, True), (0, 0, 164, False),
                                     (0, 0, 1, False), (0, 3, 164, False)]:
        xf = element(cell_styles, "xf", numFmtId=str(number), fontId=str(font),
                     fillId=str(fill), borderId="0", xfId="0", applyNumberFormat="1")
        element(xf, "alignment", vertical="center", wrapText="1" if wrap else "0")
    named_styles = element(styles, "cellStyles", count="1")
    element(named_styles, "cellStyle", name="Normal", xfId="0", builtinId="0")

    workbook = ET.Element(f"{{{ns}}}workbook")
    views = element(workbook, "bookViews")
    element(views, "workbookView", activeTab="0")
    sheet_list = element(workbook, "sheets")
    relationships = ET.Element("Relationships", xmlns=package_ns)
    content_types = ET.Element("Types", xmlns="http://schemas.openxmlformats.org/package/2006/content-types")
    ET.SubElement(content_types, "Default", Extension="rels", ContentType="application/vnd.openxmlformats-package.relationships+xml")
    ET.SubElement(content_types, "Default", Extension="xml", ContentType="application/xml")
    ET.SubElement(content_types, "Default", Extension="png", ContentType="image/png")
    ET.SubElement(content_types, "Override", PartName="/docProps/custom.xml",
                  ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml")
    for part, kind in [("/xl/workbook.xml", "sheet.main"), ("/xl/styles.xml", "styles")]:
        ET.SubElement(content_types, "Override", PartName=part,
                      ContentType=f"application/vnd.openxmlformats-officedocument.spreadsheetml.{kind}+xml")
    root_rels = ET.Element("Relationships", xmlns=package_ns)
    ET.SubElement(root_rels, "Relationship", Id="rId1", Type=rel_ns + "/officeDocument", Target="xl/workbook.xml")
    ET.SubElement(root_rels, "Relationship", Id="rId2", Type=rel_ns + "/custom-properties", Target="docProps/custom.xml")

    def drawing_part(sheet, index):
        root = ET.Element(f"{{{xdr_ns}}}wsDr")
        def d(parent, tag, **attrs):
            return ET.SubElement(parent, f"{{{xdr_ns}}}{tag}", attrs)
        def a(parent, tag, **attrs):
            return ET.SubElement(parent, f"{{{art_ns}}}{tag}", attrs)
        anchor = d(root, "oneCellAnchor")
        origin = d(anchor, "from")
        for tag, value in [("col", 0), ("colOff", 0), ("row", 3), ("rowOff", 0)]:
            d(origin, tag).text = str(value)
        width, height = sheet["image_size"]
        dimensions = dict(cx=str(width * 9525), cy=str(height * 9525))
        d(anchor, "ext", **dimensions)
        picture = d(anchor, "pic")
        properties = d(picture, "nvPicPr")
        d(properties, "cNvPr", id="1", name=f"Heatmap {index}", descr=sheet["title"])
        a(d(properties, "cNvPicPr"), "picLocks", noChangeAspect="1")
        fill = d(picture, "blipFill")
        blip = a(fill, "blip")
        blip.set(f"{{{rel_ns}}}embed", "rId1")
        a(a(fill, "stretch"), "fillRect")
        shape = d(picture, "spPr")
        transform = a(shape, "xfrm")
        a(transform, "off", x="0", y="0")
        a(transform, "ext", **dimensions)
        a(a(shape, "prstGeom", prst="rect"), "avLst")
        d(anchor, "clientData")
        return root

    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for index, sheet in enumerate(sheets, 1):
            item = element(sheet_list, "sheet", name=sheet["name"], sheetId=str(index))
            item.set(f"{{{rel_ns}}}id", f"rId{index}")
            ET.SubElement(relationships, "Relationship", Id=f"rId{index}",
                          Type=rel_ns + "/worksheet", Target=f"worksheets/sheet{index}.xml")
            ET.SubElement(content_types, "Override", PartName=f"/xl/worksheets/sheet{index}.xml",
                          ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
            root = ET.Element(f"{{{ns}}}worksheet")
            header_row = sheet.get("header_row", 5)
            start_row = header_row + 1
            last_column = _excel_column(len(sheet["headers"]))
            last_row = len(sheet["rows"]) + header_row
            widths = list(sheet["widths"])
            if "image" in sheet:
                while sum(w * 7 + 5 for w in widths) < sheet["image_size"][0]:
                    widths.append(15)
            display_column = _excel_column(len(widths))
            element(root, "dimension", ref=f"A1:{display_column}{last_row}")
            view = element(element(root, "sheetViews"), "sheetView", workbookViewId="0", showGridLines="0", zoomScale="85")
            # Keep the title visible while allowing the heatmap to scroll away.
            frozen = 1 if "image" in sheet else header_row
            element(view, "pane", ySplit=str(frozen), topLeftCell=f"A{frozen + 1}", activePane="bottomLeft", state="frozen")
            element(view, "selection", pane="bottomLeft", activeCell=f"A{frozen + 1}", sqref=f"A{frozen + 1}")
            element(root, "sheetFormatPr", defaultRowHeight="20", customHeight="1")
            columns = element(root, "cols")
            for col_index, width in enumerate(widths, 1):
                element(columns, "col", min=str(col_index), max=str(col_index), width=str(width), customWidth="1")
            data = element(root, "sheetData")
            for number, text, style, height in [(1, sheet["title"], 1, 32),
                                                 (2, sheet["description"], 2, 62)]:
                row = element(data, "row", r=str(number), ht=str(height), customHeight="1")
                write_cell(row, f"A{number}", text, style)
            # Explicit heights prevent Excel from shrinking empty image rows
            # to its usual 15 points and pulling the table over the picture.
            for number in range(3, header_row):
                element(data, "row", r=str(number), ht="20", customHeight="1")
            header = element(data, "row", r=str(header_row), ht="38", customHeight="1")
            for col_index, text in enumerate(sheet["headers"], 1):
                write_cell(header, f"{_excel_column(col_index)}{header_row}", text, 3)
            for row_index, values in enumerate(sheet["rows"], start_row):
                row = element(data, "row", r=str(row_index))
                if sheet["name"] in ("Overview", "Scaling Guide"):
                    lines = max(math.ceil(len(str(value)) / max(1, width - 2))
                                for value, width in zip(values, sheet["widths"]))
                    row.set("ht", str(max(25, 17 * lines)))
                    row.set("customHeight", "1")
                for col_index, value in enumerate(values, 1):
                    style = 7 if isinstance(value, _ExcelFormula) else (
                        6 if isinstance(value, int) or col_index in sheet["integers"] else
                        5 if isinstance(value, (int, float)) else 4)
                    write_cell(row, f"{_excel_column(col_index)}{row_index}", value, style, sheet["name"])
            element(root, "autoFilter", ref=f"A{header_row}:{last_column}{last_row}")
            merges = element(root, "mergeCells", count="2")
            element(merges, "mergeCell", ref=f"A1:{display_column}1")
            element(merges, "mergeCell", ref=f"A2:{display_column}3")
            element(root, "pageMargins", left="0.25", right="0.25", top="0.4", bottom="0.4", header="0.2", footer="0.2")
            element(root, "pageSetup", orientation="landscape", paperSize="9", fitToWidth="1", fitToHeight="0")
            if "image" in sheet:
                drawing = element(root, "drawing")
                drawing.set(f"{{{rel_ns}}}id", "rId1")
                sheet_rels = ET.Element("Relationships", xmlns=package_ns)
                ET.SubElement(sheet_rels, "Relationship", Id="rId1", Type=rel_ns + "/drawing", Target=f"../drawings/drawing{index}.xml")
                picture_rels = ET.Element("Relationships", xmlns=package_ns)
                ET.SubElement(picture_rels, "Relationship", Id="rId1", Type=rel_ns + "/image", Target=f"../media/image{index}.png")
                archive.writestr(f"xl/worksheets/_rels/sheet{index}.xml.rels", xml(sheet_rels))
                archive.writestr(f"xl/drawings/drawing{index}.xml", xml(drawing_part(sheet, index)))
                archive.writestr(f"xl/drawings/_rels/drawing{index}.xml.rels", xml(picture_rels))
                archive.writestr(f"xl/media/image{index}.png", sheet["image"])
                ET.SubElement(content_types, "Override", PartName=f"/xl/drawings/drawing{index}.xml",
                              ContentType="application/vnd.openxmlformats-officedocument.drawing+xml")
            archive.writestr(f"xl/worksheets/sheet{index}.xml", xml(root))
        element(workbook, "calcPr", calcId="191029", fullCalcOnLoad="1", fullPrecision="1")
        ET.SubElement(relationships, "Relationship", Id=f"rId{len(sheets) + 1}",
                      Type=rel_ns + "/styles", Target="styles.xml")
        archive.writestr("xl/workbook.xml", xml(workbook))
        archive.writestr("xl/styles.xml", xml(styles))
        archive.writestr("xl/_rels/workbook.xml.rels", xml(relationships))
        archive.writestr("_rels/.rels", xml(root_rels))
        archive.writestr("[Content_Types].xml", xml(content_types))
        custom = ET.Element("Properties", xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties")
        prop = ET.SubElement(custom, "property", fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}", pid="2", name="OSRPLayout")
        ET.SubElement(prop, "{http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes}lpwstr").text = "chronological-v4-scaling"
        archive.writestr("docProps/custom.xml", xml(custom))


def _calculation_heatmap(panels, caption):
    """Render a labeled PNG in memory without opening or changing notebook figures."""
    from io import BytesIO
    import numpy as np
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_agg import FigureCanvasAgg

    fig = Figure(figsize=(11, 3.6), dpi=100, layout="constrained")
    canvas = FigureCanvasAgg(fig)
    axes = fig.subplots(1, len(panels), squeeze=False)[0]
    for ax, panel in zip(axes, panels):
        matrix = np.asarray(panel["values"], dtype=float)
        sns.heatmap(matrix, ax=ax, cmap=panel.get("cmap", "viridis"),
                    xticklabels=panel.get("xlabels", "auto"),
                    yticklabels=panel.get("ylabels", "auto"),
                    vmin=panel.get("vmin"), vmax=panel.get("vmax"),
                    center=panel.get("center"))
        ax.set_title(panel["title"], fontsize=10)
        ax.tick_params(axis="both", labelsize=7)
        ax.tick_params(axis="x", labelrotation=45)
        ax.tick_params(axis="y", labelrotation=0)
    fig.suptitle(caption, fontsize=10)
    image = BytesIO()
    canvas.print_png(image)
    fig.clear()
    return image.getvalue(), (1100, 360)


def _chronological_calculation_sheets(sheets, sequence, states, w_in, w_rec,
                                      w_out, b_in, b_rec, scores, decimals,
                                      weight_mode="unscaled"):
    """Expand the trace into weights -> individual cells -> sums -> output per input.

    Logical row 6 is the first data row throughout this builder. The XLSX
    writer relocates references together with each image-bearing table.
    """
    by_name = {sheet["name"]: sheet for sheet in sheets}
    h_size, steps, out_size = len(w_in), len(sequence), len(scores)
    neurons = [f"H{j}" for j in range(h_size)]
    F = _ExcelFormula

    def ref(name, column, row):
        return f"'{name}'!{_excel_column(column)}{row}"

    def shown(value):
        return f"{value:.{decimals}f}"

    def number(value):
        return value.result if isinstance(value, F) else value if isinstance(value, (int, float)) else float("nan")

    def panel(values, title, xlabels=None, ylabels=None, **options):
        return dict(values=values, title=title, xlabels=xlabels or "auto",
                    ylabels=ylabels or "auto", **options)

    def picture(sheet, panels, caption=None):
        caption = f"{caption or sheet['title']} | {weight_mode} weights"
        sheet["image"], sheet["image_size"] = _calculation_heatmap(panels, caption)
        # Match the explicit 20-point image rows written by the XLSX writer.
        sheet["header_row"] = _heatmap_table_header_row(sheet["image_size"][1])
        return sheet

    def make(name, title, description, headers, rows, widths, panels):
        sheet = dict(name=name, title=title, description=description, headers=headers,
                     rows=rows, widths=widths, integers=())
        return picture(sheet, panels)

    timeline_labels = [f"{t + 1}: {value}" for t, value in enumerate(sequence)]
    hidden_panel = panel(states[1:], "Hidden states after each input", neurons, timeline_labels)
    native_score_panel = panel([scores], "Final output scores (logits)",
                               [str(p) for p in range(out_size)], ["score"], cmap="RdBu_r", center=0)
    overview = by_name["Overview"]
    overview["description"] = "Read the tabs from left to right. Each input has four adjacent tabs: Weights, Cells, Computation, Output. Heatmaps sit above the tables. White cells are native values; blue cells contain formulas."
    picture(overview, [hidden_panel, native_score_panel], f"Input array: {sequence}")
    picture(by_name["Inputs"], [panel([sequence], "Input values in processing order", timeline_labels, ["x"] )])
    picture(by_name["Input Weights"], [panel(w_in, "Input weights", ["input"], neurons)])
    picture(by_name["Recurrent Weights"], [panel(w_rec, "Recurrent weights: rows receive, columns send", neurons, neurons)])
    picture(by_name["Hidden Biases"], [panel(list(zip(b_in, b_rec)), "Hidden bias terms", ["input bias", "recurrent bias"], neurons)])
    initial = make("Initial State", "Before the first input: zero hidden state",
        "No inputs have been processed. These zero activations are the previous state supplied to step 01. The recurrent weights already exist; they are not learned or changed during this trace.",
        ["Neuron", "Initial activation"], [[neurons[j], 0.0] for j in range(h_size)], [20, 26],
        [panel([states[0]], "Initial hidden state", neurons, ["initial"])])
    ordered = [overview, by_name["Inputs"], by_name["Input Weights"],
               by_name["Recurrent Weights"], by_name["Hidden Biases"], initial]

    for t, value in enumerate(sequence):
        prefix = f"{t + 1:02d}"
        weights_name, cells_name = f"{prefix} Weights", f"{prefix} Cells"
        sums_name, output_name = f"{prefix} Computation", f"{prefix} Output"
        previous_name = "Initial State" if t == 0 else f"{t:02d} Output"
        previous_column = 2 if t == 0 else 5
        context = f"Step {t + 1} | input index {t} | x[{t}] = {value}"
        rec_products = [[states[t][k] * w_rec[j][k] for k in range(h_size)] for j in range(h_size)]
        input_products = [[value * w_in[j][0]] for j in range(h_size)]
        recurrent_sums = [sum(products) for products in rec_products]
        before_relu = [input_products[j][0] + recurrent_sums[j] + b_in[j] + b_rec[j] for j in range(h_size)]
        after_relu = [max(0.0, v) for v in before_relu]
        weight_rows, cell_rows, sum_rows, output_rows = [], [], [], []
        for j in range(h_size):
            row = j + 6
            weight_rows.append([neurons[j], F(ref("Inputs", 3, t + 6), value),
                F(ref("Input Weights", 2, row), w_in[j][0]),
                F(ref("Hidden Biases", 2, row), b_in[j]),
                F(ref("Hidden Biases", 3, row), b_rec[j]),
                F(ref(previous_name, previous_column, row), states[t][j])] +
                [F(ref("Recurrent Weights", k + 2, row), w_rec[j][k]) for k in range(h_size)])
            first_cell_row = len(cell_rows) + 6
            cell_rows.append([neurons[j], "Input", f"x[{t}]",
                F(ref(weights_name, 2, row), value), F(ref(weights_name, 3, row), w_in[j][0]),
                F(f"D{first_cell_row}*E{first_cell_row}", input_products[j][0]),
                f"({shown(value)}) x ({shown(w_in[j][0])}) = {shown(input_products[j][0])}"])
            for k in range(h_size):
                cell_row = len(cell_rows) + 6
                cell_rows.append([neurons[j], "Recurrent", neurons[k],
                    F(ref(weights_name, 6, k + 6), states[t][k]),
                    F(ref(weights_name, k + 7, row), w_rec[j][k]),
                    F(f"D{cell_row}*E{cell_row}", rec_products[j][k]),
                    f"({shown(states[t][k])}) x ({shown(w_rec[j][k])}) = {shown(rec_products[j][k])}"])
            sum_rows.append([neurons[j], F(ref(cells_name, 6, first_cell_row), input_products[j][0]),
                F(f"SUM('{cells_name}'!F{first_cell_row + 1}:F{first_cell_row + h_size})", recurrent_sums[j]),
                F(ref(weights_name, 4, row), b_in[j]), F(ref(weights_name, 5, row), b_rec[j]),
                F(f"B{row}+C{row}+D{row}+E{row}", before_relu[j]),
                F(f"MAX(0,F{row})", after_relu[j]),
                f"({shown(input_products[j][0])}) + ({shown(recurrent_sums[j])}) + ({shown(b_in[j])}) + ({shown(b_rec[j])}) = {shown(before_relu[j])}"])
            difference = after_relu[j] - states[t + 1][j]
            output_rows.append([neurons[j], F(ref(weights_name, 6, row), states[t][j]),
                F(ref(sums_name, 6, row), before_relu[j]), F(ref(sums_name, 7, row), after_relu[j]),
                states[t + 1][j], F(f"D{row}-E{row}", difference),
                F(f"E{row}-B{row}", states[t + 1][j] - states[t][j]),
                "OK" if abs(difference) <= 1e-5 + 1e-5 * abs(states[t + 1][j]) else "Review",
                f"Next: {t + 2:02d} Weights" if t + 1 < steps else "Next: output layer"])
        ordered.append(make(weights_name, f"{context} | 1. Weights and incoming state",
            "The same fixed weights are reused at every step. Previous H[j] comes directly from the preceding step's native output. In the recurrent matrix, each row receives from all sending columns.",
            ["Receiving neuron", "Current input", "Input weight", "Input bias", "Recurrent bias", "Previous H[j]"] + [f"Weight from H{k}" for k in range(h_size)],
            weight_rows, [23, 23, 22, 20, 20, 24] + [19] * h_size,
            [panel(w_in, "Input weights", ["input"], neurons),
             panel(w_rec, "Recurrent weights", neurons, neurons),
             panel([states[t]], "Incoming hidden state", neurons, ["previous"])]))
        ordered.append(make(cells_name, f"{context} | 2. Individual cell multiplications",
            "Every input and recurrent multiplication has its own row. Filter Receiving neuron to follow one neuron. The equation column displays rounded operands; the blue result cell multiplies the full-precision source values.",
            ["Receiving neuron", "Connection", "Sending value", "Source value", "Weight", "Product", "Calculation (display values)"],
            cell_rows, [23, 20, 23, 25, 25, 25, 78],
            [panel(input_products, "Input contributions", ["input x weight"], neurons),
             panel(rec_products, "Recurrent cell contributions", neurons, neurons)]))
        ordered.append(make(sums_name, f"{context} | 3. Sum products, add biases, apply ReLU",
            "Each row gathers its individual products from the Cells tab. Add the input product, recurrent sum and biases, then apply MAX(0, total). The printed equation is rounded for reading; formulas retain full precision.",
            ["Neuron", "Input product", "Recurrent sum", "Input bias", "Recurrent bias", "Before ReLU", "After ReLU", "Sum (display values)"],
            sum_rows, [18, 25, 25, 23, 23, 25, 25, 100],
            [panel([[input_products[j][0], recurrent_sums[j], b_in[j] + b_rec[j], before_relu[j]] for j in range(h_size)],
                   "Contributions and total", ["input", "recurrent", "biases", "before ReLU"], neurons)]))
        maximum = max([1e-12] + states[t] + states[t + 1])
        ordered.append(make(output_name, f"{context} | 4. Hidden-state output",
            "After ReLU is the reconstructed activation. Native output is the actual RNN activation and supplies the NEXT input's previous state. This hidden state is not a class prediction; the output layer runs after the last input.",
            ["Neuron", "Previous activation", "Before ReLU", "After ReLU", "Native output", "Difference", "Native change", "Check", "Carried forward to"],
            output_rows, [18, 27, 25, 25, 25, 23, 25, 15, 30],
            [panel([states[t]], "Incoming state", neurons, ["previous"], vmin=0, vmax=maximum),
             panel([states[t + 1]], "Outgoing state", neurons, ["current"], vmin=0, vmax=maximum)]))

    # The final output computation reads the last step's output directly.
    output_terms = by_name["Output Terms"]
    output_terms["headers"].append("Calculation (display values)")
    output_terms["widths"].append(78)
    for i, row in enumerate(output_terms["rows"]):
        p, k = divmod(i, h_size)
        row[2] = F(ref(f"{steps:02d} Output", 5, k + 6), states[-1][k])
        row.append(f"({shown(states[-1][k])}) x ({shown(w_out[p][k])}) = {shown(states[-1][k] * w_out[p][k])}")
    by_name["Output Weights"]["title"] = "Output layer | 1. Weights"
    output_terms["title"] = "Output layer | 2. Individual cell multiplications"
    by_name["Output Scores"]["title"] = "Output layer | 3. Sum contributions and add output bias"
    final_rows = [[p, F(ref("Output Scores", 2, p + 6), sequence[p]) if p < steps else None,
                   F(ref("Output Scores", 6, p + 6), scores[p]),
                   by_name["Output Scores"]["rows"][p][7], by_name["Output Scores"]["rows"][p][8]] for p in range(out_size)]
    final_output = make("Final Output", "Output layer | 4. Final scores and prediction",
        "The predicted index is the first position with the highest native logit. The task target is the professor's original second-argmax function. This is the final prediction after ALL inputs have been processed; scores are not probabilities.",
        ["Output index", "Input at this index", "Native score", "Prediction", "Task target"],
        final_rows, [20, 26, 27, 25, 25], [native_score_panel])
    ordered.extend([by_name["Output Weights"], by_name["Output Biases"], output_terms,
                    by_name["Output Scores"], final_output])

    picture(by_name["Output Weights"], [panel(w_out, "Output weights", neurons, [str(p) for p in range(out_size)])])
    picture(by_name["Output Biases"], [panel([[number(row[1])] for row in by_name["Output Biases"]["rows"]], "Output biases", ["bias"], [str(p) for p in range(out_size)])])
    picture(output_terms, [panel([[states[-1][k] * w_out[p][k] for k in range(h_size)] for p in range(out_size)],
                                "Each final-state contribution to each score", neurons, [str(p) for p in range(out_size)])])
    picture(by_name["Output Scores"], [native_score_panel])
    picture(by_name["Hidden States"], [hidden_panel])
    picture(by_name["Recurrent Terms"], [panel([[number(by_name["Hidden Calculations"]["rows"][t * h_size + j][6]) for j in range(h_size)] for t in range(steps)],
                                              "Recurrent sums across the sequence", neurons, timeline_labels)])
    picture(by_name["Hidden Calculations"], [hidden_panel])
    for name in ["Rescale Factors", "Rescaled Recurrent", "Rescaled Output"]:
        sheet = by_name[name]
        values = [[number(v) for v in row[1:]] for row in sheet["rows"]]
        picture(sheet, [panel(values, sheet["title"], sheet["headers"][1:], [str(row[0]) for row in sheet["rows"]])])
    for name in ["Hidden States", "Recurrent Terms", "Hidden Calculations"]:
        by_name[name]["description"] = "SUMMARY REFERENCE (not another processing step). " + by_name[name]["description"]
    ordered.extend(by_name[name] for name in ["Hidden States", "Recurrent Terms", "Hidden Calculations",
                                             "Scaling Guide", "Rescale Factors", "Scaling Parameters",
                                             "Rescaled Recurrent", "Rescaled Output",
                                             "Scaling Hidden States", "Scaling Scores"])
    overview["rows"].extend([
        ["Chronological tabs", "01 Weights -> 01 Cells -> 01 Computation -> 01 Output -> 02 Weights ...", "Repeat for every input. Each Output tab's native activations feed the next Weights tab. Only the final hidden state supplies the output layer."],
        ["Heatmaps", "Above processing and matrix tables", "Images are snapshots of this export and do not update if cells are edited in Excel. Scaling Guide and detailed scaling comparisons use numerical tables."],
        ["Display equations", "Rounded operands are shown for readability", "The blue formula cells use full precision. Multiplying the rounded numbers by hand can therefore differ slightly from the displayed rounded result."],
        ["Reference tabs", "After Final Output", "Hidden States, Recurrent Terms and Hidden Calculations summarize the whole run. Rescaling is an alternative view of the fixed model, not another input-processing step."],
    ])
    return ordered


def _add_scaling_sheets(add, model, inputs, sequence, states, scores):
    """Explain the original -> normalized transformation in either trace mode."""
    from copy import deepcopy

    F = _ExcelFormula
    def ref(name, col, row):
        return f"'{name}'!{_excel_column(col)}{row}"

    original = deepcopy(model)
    snapshot = getattr(model, "analysis_original_state_dict", None)
    if snapshot is not None:
        original.load_state_dict(snapshot)
    basis = "Original model before mode selection" if snapshot is not None else "Supplied model (original provenance unavailable)"
    normalized = prepare_analysis_model(original, "scaled") if th.all(original.rnn.weight_ih_l0[:, 0] != 0) else None
    with th.no_grad():
        original_h = original.rnn(inputs.unsqueeze(-1))[0][0].cpu().tolist()
        original_scores = original(inputs)[0].cpu().tolist()
        normalized_h = normalized.rnn(inputs.unsqueeze(-1))[0][0].cpu().tolist() if normalized is not None else None
        normalized_scores = normalized(inputs)[0].cpu().tolist() if normalized is not None else None
    wi = original.rnn.weight_ih_l0.detach().cpu().tolist()
    wr = original.rnn.weight_hh_l0.detach().cpu().tolist()
    wo = original.linear.weight.detach().cpu().tolist()
    n = len(wi)
    d = [abs(row[0]) for row in wi]
    bi = original.rnn.bias_ih_l0.detach().cpu().tolist() if original.rnn.bias else [0.0] * n
    br = original.rnn.bias_hh_l0.detach().cpu().tolist() if original.rnn.bias else [0.0] * n
    mode = getattr(model, "analysis_weight_mode", "unscaled")
    def divide(expression, a, b):
        return F(expression, a / b) if b else "Undefined: zero input weight"

    add("Scaling Guide", "How scaling relates to this trace",
        "Scaling reference tabs always describe the pre-selection model becoming normalized. The numbered processing tabs still use the selected mode. Numbers display two decimals by default; underlying values retain precision.",
        ["Quantity", "Rule / setting", "Meaning"], [
            ["Selected trace mode", mode, "Input Weights, Recurrent Weights, Output Weights and all numbered tabs use this mode."],
            ["Scaling source", basis, "Source parameters are captured by prepare_analysis_model before any weights are changed. Rerun notebook setup after reloading helpers."],
            ["d[j]", "ABS(original W_hi[j,0])", "Positive normalization divisor for receiving neuron j. See Rescale Factors for all numerical values."],
            ["Applied divisor", "d[j] in scaled mode; 1 in unscaled mode", "Rescale Factors separates the original normalization divisor from the divisor actually used by this trace."],
            ["Hidden state", "h_scaled[j] = h_original[j] / d[j]", "Scaling Hidden States compares both native runs and the transformed prediction, including the zero initial state."],
            ["Input weights", "W_hi_scaled[j,0] = W_hi_original[j,0] / d[j]", "Nonzero input weights become +1 or -1. Input sequence values stay the same."],
            ["Recurrent weights", "W_hh_scaled[j,k] = W_hh_original[j,k] * d[k] / d[j]", "Rows receive; columns send. Scaling Parameters lists each original weight, both factors, the multiplier and the scaled value."],
            ["Output weights", "W_oh_scaled[p,k] = W_oh_original[p,k] * d[k]", "The sending activation divided by d[k] cancels the output weight multiplied by d[k]."],
            ["Hidden biases", "b_scaled[j] = b_original[j] / d[j]", "Both hidden bias vectors divide by d[j]. This example has no biases, so they are zero. Output bias stays unchanged."],
            ["Why ReLU permits this", "ReLU(z / d) = ReLU(z) / d for d > 0", "Positive division preserves the preactivation sign and whether a neuron activates. Finite precision can cause small differences near zero."],
            ["Output equivalence", "logits_scaled = logits_original in exact arithmetic", "Scaling Scores shows both native scores and their numerical differences. Scaling does not train the model or improve its task accuracy."],
            ["Initial state", "h0_scaled = h0_original / d", "The notebook uses zero, which stays zero. A manually supplied nonzero initial state must also be transformed."],
            ["Validity", "One-layer scalar-input ReLU RNN; d[j] > 0", "This abs(input weight) normalization is undefined at a zero input weight. It is not generally valid for sigmoid or tanh."],
            ["Snapshot behavior", "Native states, scores and heatmaps are saved snapshots", "Changing a weight cell in Excel does not rerun PyTorch. Rerun the notebook to make a new model trace."],
        ], [28, 72, 105])
    add("Rescale Factors", "Original scaling factors and applied divisors",
        f"Basis: {basis}. d[j] always uses pre-selection input weights, including in scaled mode. Applied divisor is 1 in unscaled mode and d[j] in scaled mode. These are dimensionless factors.",
        ["Neuron", "Original input weight", "Original divisor d[j]", "Normalized input weight", "Normalized input bias", "Normalized recurrent bias", "Applied divisor in trace", "Selected input weight", "Original input bias", "Original recurrent bias"],
        [[f"H{j}", wi[j][0], F(f"ABS(B{j+6})", d[j]),
          divide(f"B{j+6}/C{j+6}", wi[j][0], d[j]),
          divide(f"I{j+6}/C{j+6}", bi[j], d[j]),
          divide(f"J{j+6}/C{j+6}", br[j], d[j]),
          F(f"C{j+6}", d[j]) if mode == "scaled" else 1.0,
          F(ref("Input Weights", 2, j+6), model.rnn.weight_ih_l0[j,0].detach().item()), bi[j], br[j]] for j in range(n)],
        [18, 27, 27, 29, 28, 30, 29, 27, 25, 28])
    rows = []
    for kind, weights, selected in [
        ("Recurrent", wr, model.rnn.weight_hh_l0.detach().cpu().tolist()),
        ("Output", wo, model.linear.weight.detach().cpu().tolist())]:
        for j, weight_row in enumerate(weights):
            for k, value in enumerate(weight_row):
                r = len(rows) + 6
                receiver = d[j] if kind == "Recurrent" else 1.0
                multiplier = d[k] / receiver if receiver else None
                rows.append([kind, f"H{j}" if kind == "Recurrent" else j, f"H{k}", value,
                    F(ref("Rescale Factors", 3, j+6), receiver) if kind == "Recurrent" else 1.0,
                    F(ref("Rescale Factors", 3, k+6), d[k]),
                    divide(f"F{r}/E{r}", d[k], receiver),
                    F(f"D{r}*G{r}", value * multiplier) if multiplier is not None else "Undefined: zero input weight",
                    selected[j][k]])
    add("Scaling Parameters", "Every recurrent and output weight transformation",
        "Original weight x multiplier = normalized weight. Recurrent multiplier = sending d[k] / receiving d[j]. Output multiplier = sending d[k] (receiving divisor is 1). Selected trace weight is a PyTorch snapshot in the chosen mode.",
        ["Weight type", "Receiver H / output index", "Sending neuron", "Original weight", "Receiving divisor d[j]", "Sending factor d[k]", "Multiplier d[k]/d[j]", "Normalized weight", "Selected trace weight"],
        rows, [20, 30, 23, 25, 28, 28, 29, 26, 28])
    add("Rescaled Recurrent", "Normalized recurrent weights from the original model",
        "Original W_hh[j,k] x d[k] / d[j]. Rows receive; columns send. Follow each formula to Scaling Parameters for the original weight and numerical multipliers. This reference is the normalized representation in either trace mode.",
        ["Receiving neuron"] + [f"From H{k}" for k in range(n)],
        [[f"H{j}"] + [F(ref("Scaling Parameters", 8, 6+j*n+k), rows[j*n+k][7].result)
                      if isinstance(rows[j*n+k][7], F) else rows[j*n+k][7] for k in range(n)] for j in range(n)], [23] + [17]*n)
    add("Rescaled Output", "Normalized output weights from the original model",
        "Original W_oh[p,k] x d[k]. Follow each formula to Scaling Parameters for the original weight and sending factor. The output bias is unchanged.",
        ["Output index"] + [f"From H{k}" for k in range(n)],
        [[p] + [F(ref("Scaling Parameters", 8, 6+n*n+p*n+k), rows[n*n+p*n+k][7].result)
                if isinstance(rows[n*n+p*n+k][7], F) else rows[n*n+p*n+k][7] for k in range(n)] for p in range(len(wo))], [20]+[17]*n, (1,))
    hidden_rows = []
    oh = [[0.0]*n] + original_h
    nh = [[0.0]*n] + normalized_h if normalized_h is not None else None
    for t in range(len(oh)):
        for j in range(n):
            r = len(hidden_rows)+6
            expected = oh[t][j] / d[j] if d[j] else None
            native = nh[t][j] if nh is not None else None
            hidden_rows.append([t, f"H{j}", oh[t][j], F(ref("Rescale Factors",3,j+6),d[j]),
                divide(f"C{r}/D{r}",oh[t][j],d[j]), native,
                F(f"F{r}-E{r}",native-expected) if native is not None and expected is not None else None,
                F(ref("Hidden States",j+4,t+6),states[t][j])])
    add("Scaling Hidden States", "Hidden activation units before and after scaling",
        "Step 0 is the zero initial state. Predicted normalized activation = original activation / d[j]. Native normalized values come from a separate PyTorch run with normalized weights. Difference = native normalized minus predicted normalized. Selected trace follows the chosen mode.",
        ["Step", "Neuron", "Original native activation", "Original divisor d[j]", "Predicted normalized activation", "Native normalized activation", "Floating-point difference", "Selected trace activation"],
        hidden_rows,[12,17,31,27,36,33,31,31],(1,))
    score_rows = []
    for p, value in enumerate(original_scores):
        r=p+6
        native = normalized_scores[p] if normalized_scores is not None else None
        score_rows.append([p,value,native,F(f"C{r}-B{r}",native-value) if native is not None else None,scores[p]])
    add("Scaling Scores", "Output scores before and after scaling",
        "Both score columns are native PyTorch runs on the same inputs. Difference = normalized minus original. They agree mathematically; finite-precision evaluation may differ slightly. These are logits, not probabilities. Selected trace scores use the chosen mode.",
        ["Output index", "Original native score", "Normalized native score", "Floating-point difference", "Selected trace score"],
        score_rows,[20,29,31,32,29],(1,))


def prepare_analysis_model(base_model, weight_mode="unscaled"):
    """Choose the weights used by every plot and calculation, without training.

    Work on a fresh copy of the original model. For scaled weights use the
    professor's positive ReLU reparameterization, d = abs(W_hi[:, 0]):
    W_hi' = W_hi / d; W_hh' = W_hh / d[:, None] * d[None, :];
    W_oh' = W_oh * d[None, :]. Hidden biases also divide by d.
    The original model and its parameters are never modified.
    """
    from copy import deepcopy

    mode = str(weight_mode).strip().lower()
    if mode not in ("scaled", "unscaled"):
        raise ValueError("WEIGHT_MODE must be 'scaled' or 'unscaled'.")
    selected = deepcopy(base_model)
    # Keep exact pre-transformation parameters so scaled exports can explain
    # the actual normalization, rather than normalizing +/-1 a second time.
    selected.analysis_original_state_dict = {
        name: value.detach().clone() for name, value in base_model.state_dict().items()
    }
    selected.analysis_weight_mode = mode
    if mode == "scaled":
        rnn = selected.rnn
        if rnn.nonlinearity != "relu" or rnn.num_layers != 1 or rnn.bidirectional:
            raise ValueError("This rescaling is for the professor's one-layer ReLU RNN.")
        with th.no_grad():
            d = base_model.rnn.weight_ih_l0[:, 0].detach().abs()
            if th.any(d == 0):
                raise ValueError("The professor's rescaling is undefined for a zero input weight.")
            rnn.weight_ih_l0.copy_(base_model.rnn.weight_ih_l0 / d[:, None])
            rnn.weight_hh_l0.copy_(base_model.rnn.weight_hh_l0 / d[:, None] * d[None, :])
            selected.linear.weight.copy_(base_model.linear.weight * d[None, :])
            if rnn.bias:
                rnn.bias_ih_l0.copy_(base_model.rnn.bias_ih_l0 / d)
                rnn.bias_hh_l0.copy_(base_model.rnn.bias_hh_l0 / d)
        selected.analysis_scale_factors = d.clone()
    else:
        selected.analysis_scale_factors = th.ones_like(selected.rnn.weight_ih_l0[:, 0])
    return selected


def _write_calculation_csvs(path, sheets):
    """Write one values-only CSV per calculation table and a table index."""
    import csv

    path.mkdir(parents=True, exist_ok=True)
    with (path / "index.csv").open("w", newline="", encoding="utf-8-sig") as handle:
        index = csv.writer(handle)
        index.writerow(["File", "Title", "Description"])
        for sheet in sheets:
            filename = f"{sheet['name']}.csv"
            index.writerow([filename, sheet["title"], sheet["description"]])
            with (path / filename).open("w", newline="", encoding="utf-8-sig") as table:
                writer = csv.writer(table)
                writer.writerow(sheet["headers"])
                for row in sheet["rows"]:
                    writer.writerow([
                        value.result if isinstance(value, _ExcelFormula) else value
                        for value in row
                    ])


def export_calculation_workbook(x, model, output_root="saved_spreadsheets",
                                decimals=2, overwrite=True):
    """Export a one-layer ReLU RNN calculation trace as a folder of CSVs.

    All indices are zero-based, matching PyTorch. Steps are one-based.
    Full-precision weights and native hidden states are stored as references;
    Formula cells are exported as their calculated values at full precision.
    CSV cannot store formulas, formatting, or embedded heatmap images.
    `decimals` is retained for compatibility with existing notebook calls;
    CSV numbers are not rounded. No training or parameter changes occur.
    The model returned by prepare_analysis_model determines the weight mode.
    Exports go in output_root / mode / calculations. Existing array-named
    exports in that mode are replaced by default. Each input gets a folder
    with one CSV per table and index.csv describing the tables. The function
    name is retained for compatibility; it returns the CSV folder path.
    """
    from pathlib import Path

    rnn = model.rnn
    if (rnn.num_layers != 1 or rnn.bidirectional or rnn.input_size != 1
            or rnn.nonlinearity != "relu" or not rnn.batch_first):
        raise ValueError("This calculation trace is for a one-layer, batch-first ReLU RNN with one input feature.")
    if x.ndim != 2 or x.shape[0] != 1:
        raise ValueError("Supply one sequence as x = tensor([[...]]), as in this notebook.")
    if not isinstance(decimals, int) or not 0 <= decimals <= 12:
        raise ValueError("decimals must be an integer from 0 to 12.")
    weight = rnn.weight_ih_l0
    inputs = x.detach().to(device=weight.device, dtype=weight.dtype)
    sequence = inputs.cpu().tolist()[0]
    weight_mode = getattr(model, "analysis_weight_mode", "unscaled")
    folder = Path(output_root) / weight_mode / "calculations"
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / str(sequence)
    if path.exists() and not overwrite:
        print(f"Already saved: {path.resolve()}")
        return path

    with th.no_grad():
        hidden, final = rnn(inputs.unsqueeze(-1))
        native_scores = model(inputs)[0]
        target = int(task_2nd_argmax(inputs[0]).item())
    states = [[0.0] * rnn.hidden_size] + hidden[0].detach().cpu().tolist()
    w_in = weight.detach().cpu().tolist()
    w_rec = rnn.weight_hh_l0.detach().cpu().tolist()
    w_out = model.linear.weight.detach().cpu().tolist()
    scores = native_scores.detach().cpu().tolist()
    h_size, out_size, steps = rnn.hidden_size, len(scores), len(sequence)
    b_in = rnn.bias_ih_l0.detach().cpu().tolist() if rnn.bias else [0.0] * h_size
    b_rec = rnn.bias_hh_l0.detach().cpu().tolist() if rnn.bias else [0.0] * h_size
    b_out = model.linear.bias.detach().cpu().tolist() if model.linear.bias is not None else [0.0] * out_size
    sheets = []

    def add(name, title, description, headers, rows, widths=None, integers=()):
        sheets.append(dict(name=name, title=title, description=description,
                           headers=headers, rows=rows,
                           widths=widths or [22] * len(headers), integers=integers))

    def ref(name, column, row):
        return f"'{name}'!{_excel_column(column)}{row}"

    def formula(expression, result):
        return _ExcelFormula(expression, result)

    overview = []
    add("Overview", "Inside the model: calculation guide",
        "Start here. White numeric cells are source values from PyTorch; light-blue cells contain Excel formulas. Click a calculated cell to inspect its formula. All values are saved at full precision.",
        ["Item / worksheet", "Value / calculation", "Where it comes from / how to read it"], overview, [29, 66, 110])
    add("Inputs", "Input sequence", "Input indices start at 0. Step 1 reads input index 0. The same input sequence drives every calculation in this workbook.",
        ["Input index", "Step", "Input value x[t]"],
        [[t, t + 1, value] for t, value in enumerate(sequence)], [18, 14, 24], (1, 2))
    add("Input Weights", "Input-to-hidden weights (W_hi)",
        "Each row is a destination neuron. Its input contribution at step t is W_hi[j, 0] multiplied by the current input x[t]. Source: model.rnn.weight_ih_l0.",
        ["Hidden neuron", "Input weight"], [[f"H{j}", w_in[j][0]] for j in range(h_size)], [22, 25])
    add("Recurrent Weights", "Hidden-to-hidden weights (W_hh)",
        "Rows receive; columns send. Cell (Hj, Hk) multiplies neuron Hk's activation from the previous step and contributes to neuron Hj at the current step. Source: model.rnn.weight_hh_l0.",
        ["Receiving neuron"] + [f"From H{k}" for k in range(h_size)],
        [[f"H{j}"] + w_rec[j] for j in range(h_size)], [23] + [15] * h_size)
    add("Output Weights", "Hidden-to-output weights (W_oh)",
        "Each row is an output index. Each column weights one neuron from the FINAL hidden state. Output index p is a candidate position in the input sequence. Source: model.linear.weight.",
        ["Output index"] + [f"From H{k}" for k in range(h_size)],
        [[p] + w_out[p] for p in range(out_size)], [19] + [15] * h_size, (1,))
    add("Hidden Biases", "Hidden-layer biases",
        "The professor's example model has no biases, so these entries are zero. Biases are shown explicitly to account for every term in the hidden-state equation.",
        ["Hidden neuron", "Input bias", "Recurrent bias"],
        [[f"H{j}", b_in[j], b_rec[j]] for j in range(h_size)], [22, 23, 23])
    add("Output Biases", "Output-layer biases", "Source: model.linear.bias when present; otherwise zero. Added after summing all final-state contributions to an output score.",
        ["Output index", "Output bias"], [[p, b_out[p]] for p in range(out_size)], [20, 24], (1,))
    add("Hidden States", "Native hidden states: the model's actual values",
        "The initial state is zero. Subsequent rows are the native RNN activations after each step, matching the hidden-state heatmap. Recurrent Terms uses these full-precision reference values from the preceding row.",
        ["Step", "Input index", "Input value"] + [f"H{j}" for j in range(h_size)],
        [[0, "initial", None] + states[0]] + [[t + 1, t, sequence[t]] + states[t + 1] for t in range(steps)],
        [12, 17, 19] + [16] * h_size, (1, 2))

    recurrent_rows, hidden_rows, hidden_errors = [], [], []
    for t, value in enumerate(sequence):
        for j in range(h_size):
            recurrent_start = len(recurrent_rows) + 6
            products = []
            for k in range(h_size):
                row = len(recurrent_rows) + 6
                previous = states[t][k]
                product = previous * w_rec[j][k]
                products.append(product)
                recurrent_rows.append([t + 1, t, f"H{j}", f"H{k}",
                    formula(ref("Hidden States", k + 4, t + 6), previous),
                    formula(ref("Recurrent Weights", k + 2, j + 6), w_rec[j][k]),
                    formula(f"E{row}*F{row}", product)])
            row = len(hidden_rows) + 6
            input_part = value * w_in[j][0]
            recurrent_part = sum(products)
            preactivation = input_part + recurrent_part + b_in[j] + b_rec[j]
            activation = max(0.0, preactivation)
            actual = states[t + 1][j]
            difference = activation - actual
            hidden_errors.append(abs(difference))
            hidden_rows.append([t + 1, t, formula(ref("Inputs", 3, t + 6), value), f"H{j}",
                formula(ref("Input Weights", 2, j + 6), w_in[j][0]),
                formula(f"C{row}*E{row}", input_part),
                formula(f"SUM('Recurrent Terms'!G{recurrent_start}:G{recurrent_start + h_size - 1})", recurrent_part),
                formula(ref("Hidden Biases", 2, j + 6), b_in[j]),
                formula(ref("Hidden Biases", 3, j + 6), b_rec[j]),
                formula(f"F{row}+G{row}+H{row}+I{row}", preactivation),
                formula(f"MAX(0,J{row})", activation),
                formula(ref("Hidden States", j + 4, t + 7), actual),
                formula(f"K{row}-L{row}", difference),
                "OK" if abs(difference) <= 1e-5 + 1e-5 * abs(actual) else "Review"])
    add("Recurrent Terms", "Every recurrent multiplication",
        "One row per step, receiving neuron and sending neuron. Contribution = previous activation x recurrent weight. Filter by Step and Receiving neuron to see the terms summed for that neuron.",
        ["Step", "Input index", "Receiving neuron", "Sending neuron", "Previous activation", "Recurrent weight", "Contribution"],
        recurrent_rows, [11, 16, 23, 23, 25, 24, 24], (1, 2))
    add("Hidden Calculations", "From an input number to each neuron's activation",
        "Read left to right: input x weight; sum recurrent terms; add biases; apply ReLU = MAX(0, preactivation). Compare the reconstruction with the native model value. Check tolerance: 0.00001 + 0.00001 x abs(native value).",
        ["Step", "Input index", "Input x[t]", "Neuron", "Input weight", "Input contribution", "Recurrent sum", "Input bias", "Recurrent bias", "Before ReLU", "After ReLU", "Native activation", "Difference", "Check"],
        hidden_rows, [10, 15, 19, 13, 20, 25, 24, 18, 20, 24, 24, 25, 23, 14], (1, 2))

    output_rows, score_rows, score_errors = [], [], []
    predicted = int(native_scores.argmax().item())
    for p in range(out_size):
        start = len(output_rows) + 6
        products = []
        for k in range(h_size):
            row = len(output_rows) + 6
            product = states[-1][k] * w_out[p][k]
            products.append(product)
            output_rows.append([p, f"H{k}",
                formula(ref("Hidden States", k + 4, steps + 6), states[-1][k]),
                formula(ref("Output Weights", k + 2, p + 6), w_out[p][k]),
                formula(f"C{row}*D{row}", product)])
        row = len(score_rows) + 6
        total = sum(products)
        reconstructed = total + b_out[p]
        difference = reconstructed - scores[p]
        score_errors.append(abs(difference))
        score_rows.append([p,
            formula(ref("Inputs", 3, p + 6), sequence[p]) if p < steps else None,
            formula(f"SUM('Output Terms'!E{start}:E{start + h_size - 1})", total),
            formula(ref("Output Biases", 2, p + 6), b_out[p]),
            formula(f"C{row}+D{row}", reconstructed), scores[p],
            formula(f"E{row}-F{row}", difference),
            "PREDICTED" if p == predicted else "",
            "TASK TARGET" if p == target else "",
            "OK" if abs(difference) <= 1e-5 + 1e-5 * abs(scores[p]) else "Review"])
    add("Output Terms", "Every output-score multiplication",
        "Contribution = one FINAL hidden activation x its output weight. Filter by Output index to see every term contributing to that score.",
        ["Output index", "Sending neuron", "Final hidden activation", "Output weight", "Contribution"],
        output_rows, [19, 24, 29, 24, 25], (1,))
    add("Output Scores", "Output scores and prediction",
        "Score = sum of final-hidden-state contributions + output bias. The model predicts the index with the highest NATIVE score (first index on a tie). Scores are logits, not probabilities. TASK TARGET uses alg_zoo's original task function.",
        ["Output index", "Input at this index", "Contribution sum", "Output bias", "Calculated score", "Native score", "Difference", "Prediction", "Task target", "Check"],
        score_rows, [18, 24, 26, 21, 26, 26, 24, 23, 23, 15], (1,))

    _add_scaling_sheets(add, model, inputs, sequence, states, scores)
    overview.extend([
        ["Input array", str(sequence), "Source: the notebook's existing x tensor; no duplicate-value restrictions are added."],
        ["Model", type(model).__name__, "One-layer ReLU RNN. Weights are read, never trained or modified."],
        ["Weight mode", weight_mode, "Processing weights and numbered calculations use this representation. Scaling reference tabs separately show the original-to-normalized transformation in either mode."],
        ["Dimensions", f"{steps} steps; {h_size} hidden neurons; {out_size} outputs", "Neuron H0 and output index 0 use zero-based numbering; processing steps start at 1."],
        ["Numeric precision", "Full precision", "CSV stores calculated values without display rounding. The decimals argument is retained for notebook compatibility."],
        ["Predicted index", predicted, "PyTorch argmax of the native output scores. On tied scores, argmax picks the first index."],
        ["Task target index", target, "alg_zoo.tasks.task_2nd_argmax(x): argsort(x)[-2]. Tied input values follow that function's existing behavior; they are not treated as distinct-value ranks."],
        ["Prediction matches task", "Yes" if predicted == target else "No", "A model prediction can be incorrect even when every calculation check is OK."],
        ["Largest hidden difference", max(hidden_errors), "Maximum absolute difference between a reconstructed activation and the native RNN result."],
        ["Largest score difference", max(score_errors), "Maximum absolute difference between a reconstructed logit and the native model score."],
        ["Calculation checks", "OK" if all(r[-1] == "OK" for r in hidden_rows + score_rows) else "Review", "Each comparison allows abs(error) <= 0.00001 + 0.00001 x abs(native value). Minor differences arise from floating-point multiplication and summation order."],
        ["Reading order", "Weights -> Cells -> Computation -> Output, repeated per input", "Follow the numbered tabs from left to right. After the last hidden-state output, follow the output-layer weights, individual products, summed scores and final prediction."],
        ["Hidden-state equation", "h[t] = ReLU(W_hi*x[t] + W_hh*h[t-1] + biases)", "ReLU sets a negative preactivation to zero and preserves a positive one. The initial hidden state is zero."],
        ["Source vs reconstruction", "Hidden States stores the native activations", "Each step is reconstructed using the preceding NATIVE hidden state. This isolates that step's arithmetic instead of accumulating reconstruction differences across steps."],
        ["Output equation", "logit[p] = SUM_k(W_oh[p,k]*h_final[k]) + bias[p]", "Only the final hidden state supplies the output layer. The score is not a probability."],
        ["Rescaling", "d[j] = ABS(W_hi[j,0]); h'[j] = h[j]/d[j]", "Scaling Guide and Rescale Factors identify the original factors before mode selection. Scaling Parameters lists every recurrent/output multiplier. Scaling Hidden States and Scaling Scores compare original and normalized native runs. Division by zero is labeled undefined."],
        ["Recalculation", "Rerun the notebook", "CSV contains calculated values, not live formulas. Editing a CSV does not rerun the model. Graphs are saved separately by the notebook's graph helpers."],
        ["Saving", path.name, f"Folder: {weight_mode}/calculations. Each input folder contains one CSV per table and index.csv. Exporting the same array replaces its CSV tables within this mode."],
    ])
    sheets = _chronological_calculation_sheets(
        sheets, sequence, states, w_in, w_rec, w_out, b_in, b_rec, scores, decimals, weight_mode)
    _write_calculation_csvs(path, sheets)
    print(f"Saved calculation CSVs: {path.resolve()}")
    return path

def neuron_activations(x, model, neuron):
    """Return selected neurons' activations after each input, without training.

    ``neuron`` is zero-based: 0 selects H0, 15 selects H15 in the
    example model. ``x`` can be a single sequence (a list or 1-D tensor)
    or a batch shaped [batch, timesteps], as in the existing notebook.
    Pass an integer for shape [batch, timesteps], or a nonempty list of
    integers for shape [batch, timesteps, selected_neurons], in list order.
    Uses the supplied model's current scaled or unscaled weights.

    Example::

        neuron = 0
        activations = neuron_activations(x, model, neuron)
        print(activations[0])  # First sequence, in timestep order.
    """
    multiple = isinstance(neuron, (list, tuple))
    neurons = list(neuron) if multiple else [neuron]
    if not neurons:
        raise ValueError("Provide at least one neuron index.")
    if any(isinstance(n, bool) or not isinstance(n, int) for n in neurons):
        raise TypeError("neuron must be an integer or a list of integer indices.")
    if model.rnn.num_layers != 1 or model.rnn.bidirectional:
        raise ValueError("This helper expects a single-layer, unidirectional RNN.")
    if any(not 0 <= n < model.rnn.hidden_size for n in neurons):
        raise ValueError(
            f"neuron must be between 0 and {model.rnn.hidden_size - 1}."
        )

    parameter = model.rnn.weight_ih_l0
    inputs = th.as_tensor(x, dtype=parameter.dtype, device=parameter.device)
    if inputs.ndim == 1:
        inputs = inputs.unsqueeze(0)
    if inputs.ndim != 2 or inputs.shape[0] == 0 or inputs.shape[1] == 0:
        raise ValueError("x must be a nonempty sequence or [batch, timesteps] array.")
    if not th.isfinite(inputs).all():
        raise ValueError("x must contain only finite numbers.")

    rnn_inputs = inputs.unsqueeze(-1)
    if not model.rnn.batch_first:
        rnn_inputs = rnn_inputs.transpose(0, 1)
    with th.no_grad():
        states, _ = model.rnn(rnn_inputs)
    if not model.rnn.batch_first:
        states = states.transpose(0, 1)
    selection = neurons if multiple else neurons[0]
    return states[:, :, selection].detach().clone()


def plot_neuron_activations(x, model, neuron, sequence_index=0):
    """Plot selected neurons' activations after each input in a sequence.

    Pass neuron=0 or neuron=[0, 4, 7] for labeled lines on the same axes.
    Neuron and sequence indices start at zero. For a single sequence,
    leave sequence_index at 0. Returns (figure, axes) for customization
    or saving with figure.savefig(...).
    """
    activations = neuron_activations(x, model, neuron)
    neurons = list(neuron) if isinstance(neuron, (list, tuple)) else [neuron]
    if activations.ndim == 2:
        activations = activations.unsqueeze(-1)
    if isinstance(sequence_index, bool) or not isinstance(sequence_index, int):
        raise TypeError("sequence_index must be an integer index.")
    if not 0 <= sequence_index < activations.shape[0]:
        raise ValueError(
            f"sequence_index must be between 0 and {activations.shape[0] - 1}."
        )

    inputs = th.as_tensor(x).detach().cpu()
    if inputs.ndim == 1:
        inputs = inputs.unsqueeze(0)
    values = activations[sequence_index].cpu()
    sequence = inputs[sequence_index].tolist()
    timesteps = list(range(1, len(values) + 1))

    fig, ax = plt.subplots(figsize=(10, 4))
    colors = plt.get_cmap("tab20")
    for column, index in enumerate(neurons):
        ax.plot(timesteps, values[:, column].tolist(), marker="o",
                linewidth=2, color=colors(column % 20), label=f"H{index}")
    ax.set_xticks(timesteps)
    ax.set_xticklabels([f"{t}\nx={value:g}" for t, value in zip(timesteps, sequence)])
    ax.set_xlabel("Timestep and input value (activation measured after input)")
    ax.set_ylabel("Activation")
    mode = getattr(model, "analysis_weight_mode", "unspecified")
    labels = ", ".join(f"H{index}" for index in neurons)
    ax.set_title(f"Neurons {labels} | {mode} weights | sequence {sequence_index}")
    ax.legend(title="Neuron")
    ax.grid(True, alpha=0.3)
    fig.tight_layout()
    plt.show()
    return fig, ax


def mute_neurons(x, model, neuron, sequence_index=0, plot=True):
    """Compare normal output with selected neurons clamped to zero.

    Accepts one index or a list, e.g. neuron=0 or neuron=[0, 4]. Muting
    happens AFTER every RNN step, before recurrence and the final output
    layer. Starts from a zero hidden state. The model's parameters and
    training mode are unchanged; later ordinary model calls are unaffected.

    This is for the project's single-layer scalar-input RNN with a linear
    readout of the final hidden state. Returns a dictionary of detached
    tensors for the entire batch: hidden states [batch, time, hidden],
    scores [batch, outputs], and predictions [batch]. Predictions are
    zero-based output positions; score_change is muted minus original.
    If plot=True, plots output scores for sequence_index and adds figure
    and axes to the result. Outlines both bars at the position with the
    largest absolute score change (first position on ties), and reports
    original/muted predictions and the actual task target. Actual targets
    use task_2nd_argmax, including its existing handling of tied inputs.
    No softmax is applied to the output scores.
    """
    # Reuse input/index validation.
    neuron_activations(x, model, neuron)
    neurons = list(neuron) if isinstance(neuron, (list, tuple)) else [neuron]
    if model.rnn.input_size != 1:
        raise ValueError("This helper expects a scalar-input RNN.")
    parameter = model.rnn.weight_ih_l0
    inputs = th.as_tensor(x, dtype=parameter.dtype, device=parameter.device)
    if inputs.ndim == 1:
        inputs = inputs.unsqueeze(0)
    if inputs.shape[1] < 2:
        raise ValueError("At least two inputs are required for second-argmax targets.")
    if isinstance(sequence_index, bool) or not isinstance(sequence_index, int):
        raise TypeError("sequence_index must be an integer index.")
    if not 0 <= sequence_index < inputs.shape[0]:
        raise ValueError(f"sequence_index must be between 0 and {inputs.shape[0] - 1}.")

    with th.no_grad():
        native_inputs = inputs.unsqueeze(-1)
        if not model.rnn.batch_first:
            native_inputs = native_inputs.transpose(0, 1)
        original_states, original_final = model.rnn(native_inputs)
        original_scores = model.linear(original_final[0])
        if not model.rnn.batch_first:
            original_states = original_states.transpose(0, 1)

        hidden = inputs.new_zeros(1, inputs.shape[0], model.rnn.hidden_size)
        muted_states = []
        for timestep in range(inputs.shape[1]):
            step = inputs[:, timestep:timestep + 1].unsqueeze(-1)
            if not model.rnn.batch_first:
                step = step.transpose(0, 1)
            _, hidden = model.rnn(step, hidden)
            hidden[:, :, neurons] = 0
            muted_states.append(hidden[0].clone())
        muted_states = th.stack(muted_states, dim=1)
        muted_scores = model.linear(hidden[0])

    result = {
        "muted_neurons": neurons,
        "original_hidden": original_states.detach(),
        "muted_hidden": muted_states.detach(),
        "original_scores": original_scores.detach(),
        "muted_scores": muted_scores.detach(),
        "score_change": (muted_scores - original_scores).detach(),
        "original_prediction": original_scores.argmax(dim=-1),
        "muted_prediction": muted_scores.argmax(dim=-1),
    }
    result["actual_position"] = th.tensor(
        [int(task_2nd_argmax(row).item()) for row in inputs],
        dtype=th.long, device=inputs.device,
    )
    result["largest_change_position"] = result["score_change"].abs().argmax(dim=-1)
    result["largest_score_change"] = result["score_change"].gather(
        1, result["largest_change_position"].unsqueeze(1)
    ).squeeze(1)
    if plot:
        original = original_scores[sequence_index].cpu().tolist()
        muted = muted_scores[sequence_index].cpu().tolist()
        positions = list(range(len(original)))
        fig, ax = plt.subplots(figsize=(10, 4))
        original_bars = ax.bar([p - 0.2 for p in positions], original, width=0.4, label="Original")
        muted_bars = ax.bar([p + 0.2 for p in positions], muted, width=0.4, label="Muted")
        largest = result["largest_change_position"][sequence_index].item()
        change = result["largest_score_change"][sequence_index].item()
        for bars in (original_bars, muted_bars):
            bars[largest].set_edgecolor("crimson")
            bars[largest].set_linewidth(3)
        original_bars[largest].set_label("Largest absolute change")
        ax.set_xticks(positions)
        ax.set_xlabel("Output position (zero-based)")
        ax.set_ylabel("Output score (logit)")
        before = result["original_prediction"][sequence_index].item()
        after = result["muted_prediction"][sequence_index].item()
        actual = result["actual_position"][sequence_index].item()
        labels = ", ".join(f"H{n}" for n in neurons)
        ax.set_title(
            f"Muted {labels} | Original prediction: {before} | Muted prediction: {after} | Actual: {actual}\n"
            f"Largest absolute change at position {largest}: {change:+.6g} (muted - original)"
        )
        print(f"Sequence {sequence_index} | Actual position: {actual}")
        print(f"Original prediction: {before} ({'correct' if before == actual else 'incorrect'})")
        print(f"Muted prediction: {after} ({'correct' if after == actual else 'incorrect'})")
        print(f"Largest absolute score change: position {largest}, "
              f"{original[largest]:.6g} -> {muted[largest]:.6g} (change {change:+.6g})")
        ax.legend()
        ax.grid(axis="y", alpha=0.3)
        fig.tight_layout()
        plt.show()
        result.update(figure=fig, axes=ax)
    return result


def create_test_inputs(num_sequences=1000, sequence_length=10,
                       low=0.0, high=10.0, seed=None):
    """Generate independent uniform random inputs for accuracy experiments.

    Returns a CPU float32 tensor [num_sequences, sequence_length] with
    values sampled from [low, high). Defaults are an experimental choice,
    not a claim about the model's training distribution. The example model
    expects sequences of length 10. Set seed to an integer to reproduce
    the same batch in the same PyTorch environment, or leave it as None
    for a fresh batch. Uses a local generator, leaving global RNG untouched.

    Example::

        test_inputs = create_test_inputs(num_sequences=1000, seed=42)
        results = plot_muting_accuracy(test_inputs, model)
    """
    import math
    from numbers import Real

    for name, value, minimum in (("num_sequences", num_sequences, 1),
                                  ("sequence_length", sequence_length, 2)):
        if isinstance(value, bool) or not isinstance(value, int):
            raise TypeError(f"{name} must be an integer.")
        if value < minimum:
            raise ValueError(f"{name} must be at least {minimum}.")
    if any(isinstance(value, bool) or not isinstance(value, Real)
           for value in (low, high)):
        raise TypeError("low and high must be real numbers.")
    if not (math.isfinite(low) and math.isfinite(high) and low < high):
        raise ValueError("low and high must be finite, with low < high.")
    # Keep the float32 output representable, including the interval width.
    limit = th.finfo(th.float32).max
    if max(abs(low), abs(high), high - low) > limit:
        raise ValueError("The requested range is too large for float32 inputs.")
    if seed is not None and (isinstance(seed, bool) or not isinstance(seed, int)):
        raise TypeError("seed must be an integer or None.")

    generator = th.Generator(device="cpu")
    if seed is None:
        generator.seed()
    else:
        generator.manual_seed(seed)
    return th.empty(num_sequences, sequence_length, dtype=th.float32).uniform_(
        low, high, generator=generator
    )


def plot_muting_accuracy(x, model, neurons=None):
    """Plot accuracy and cross-entropy loss with each neuron muted separately.

    Supply a batch of test sequences as x=[sequence_1, sequence_2, ...]
    or a [batch, timesteps] tensor. A single sequence also works, but its
    accuracy is only 0% or 100%. Each selected neuron is independently
    clamped to zero at EVERY timestep; neurons are never muted together.
    Accepts an integer, list, tuple, or range of zero-based neuron indices.
    Omit neurons (or pass None) to test every neuron in the model.

    Accuracy uses task_2nd_argmax targets, including its tie convention.
    Bars show accuracy as a percentage, with the original model first.
    Returned accuracies are fractions
    in [0, 1]; accuracy_change_pp uses percentage points. The supplied model
    is unchanged. Results describe only the supplied test sequences.
    The second panel shows mean cross-entropy of raw logits against the
    task targets (lower is better). This evaluation metric need not be the
    model's original training objective. Also returns per-sequence losses;
    muted_sequence_losses has shape [selected_neurons, batch].
    """
    if neurons is None:
        neurons = range(model.rnn.hidden_size)
    selected = list(neurons) if isinstance(neurons, (list, tuple, range)) else [neurons]
    # Validate the entire selection before running individual interventions.
    neuron_activations(x, model, selected)
    selected = list(dict.fromkeys(selected))
    muted_accuracies = []
    muted_predictions = []
    muted_sequence_losses = []
    for neuron in selected:
        comparison = mute_neurons(x, model, neuron, plot=False)
        targets = comparison["actual_position"]
        muted_predictions.append(comparison["muted_prediction"])
        muted_sequence_losses.append(th.nn.functional.cross_entropy(
            comparison["muted_scores"], targets, reduction="none"
        ))
        muted_accuracies.append(
            (comparison["muted_prediction"] == targets).float().mean().item()
        )

    baseline_predictions = comparison["original_prediction"]
    baseline = (baseline_predictions == targets).float().mean().item()
    original_sequence_losses = th.nn.functional.cross_entropy(
        comparison["original_scores"], targets, reduction="none"
    )
    original_loss = original_sequence_losses.mean().item()
    muted_losses = [loss.mean().item() for loss in muted_sequence_losses]
    changes = [100 * (accuracy - baseline) for accuracy in muted_accuracies]
    count = targets.numel()
    fig, (ax, loss_ax) = plt.subplots(
        2, 1, figsize=(max(7, (len(selected) + 1) * 0.8), 9), sharex=True
    )
    positions = list(range(len(selected) + 1))
    percentages = [100 * baseline] + [100 * accuracy for accuracy in muted_accuracies]
    bars = ax.bar(positions, percentages,
                  color=["#4c72b0"] + ["#dd8452"] * len(selected))
    ax.axhline(100 * baseline, color="#4c72b0", linewidth=1,
               linestyle="--", alpha=0.6)
    ax.set_xticks(positions)
    ax.set_xticklabels(["Original"] + [f"Mute H{neuron}" for neuron in selected],
                       rotation=45, ha="right")
    ax.set_xlabel("Original model and neurons muted independently at every timestep")
    ax.set_ylabel("Accuracy (%)")
    mode = getattr(model, "analysis_weight_mode", "unspecified")
    ax.set_title(
        f"Accuracy after muting individual neurons | {mode} weights\n"
        f"Original accuracy: {baseline:.1%} | Test sequences: {count}"
    )
    for bar, percentage in zip(bars, percentages):
        ax.annotate(f"{percentage:.1f}%",
                    xy=(bar.get_x() + bar.get_width() / 2, percentage),
                    xytext=(0, 5),
                    textcoords="offset points", ha="center",
                    va="bottom")
    ax.set_ylim(0, 110)
    ax.set_yticks(range(0, 101, 20))
    ax.grid(axis="y", alpha=0.3)
    loss_values = [original_loss] + muted_losses
    loss_bars = loss_ax.bar(
        positions, loss_values,
        color=["#4c72b0"] + ["#dd8452"] * len(selected)
    )
    loss_ax.axhline(original_loss, color="#4c72b0", linestyle="--", alpha=0.6)
    loss_ax.set_ylabel("Mean cross-entropy loss")
    loss_ax.set_title("Loss on the same test sequences (lower is better)")
    loss_ax.set_xlabel("Original model and neurons muted independently at every timestep")
    ax.set_xlabel("")
    for bar, loss in zip(loss_bars, loss_values):
        loss_ax.annotate(f"{loss:.3g}",
                         xy=(bar.get_x() + bar.get_width() / 2, loss),
                         xytext=(0, 5), textcoords="offset points",
                         ha="center", va="bottom")
    loss_ax.set_ylim(0, max(0.1, max(loss_values) * 1.2))
    loss_ax.grid(axis="y", alpha=0.3)
    fig.tight_layout()
    print(f"Original accuracy: {baseline:.2%} | Loss: {original_loss:.6g} | Sequences: {count}")
    for neuron, accuracy, change, loss in zip(selected, muted_accuracies, changes, muted_losses):
        print(f"Mute H{neuron}: {accuracy:.2%} accuracy ({change:+.2f} percentage points) "
              f"| Loss: {loss:.6g}")
    plt.show()
    return {
        "neurons": selected,
        "num_sequences": count,
        "original_accuracy": baseline,
        "muted_accuracies": muted_accuracies,
        "accuracy_change_pp": changes,
        "original_loss": original_loss,
        "muted_losses": muted_losses,
        "original_sequence_losses": original_sequence_losses,
        "muted_sequence_losses": th.stack(muted_sequence_losses, dim=0),
        "actual_position": targets,
        "original_prediction": baseline_predictions,
        "muted_predictions": th.stack(muted_predictions, dim=0),
        "figure": fig,
        "axes": ax,
        "loss_axes": loss_ax,
    }


def hidden_state_evolution(x, model):
    x = x.to(th.float32)
    model.eval()
    with th.no_grad():
        out = model.rnn(x.unsqueeze(dim=-1))
    fig, axes = plt.subplots(figsize = (6,5))
    sns.heatmap(out[0][0], ax= axes, cmap = 'viridis')
    axes.set_xlabel('Hidden dimensions')
    axes.set_ylabel('Hidden states')
    plt.show()

def print_params(model):
    for name, param in model.named_parameters():
        print(name, param.size())

def plot_weights(model):
    fig, axes = plt.subplots(1, 3, figsize = (13,5), gridspec_kw={'width_ratios':[4, 20, 20]})
    sns.heatmap(model.rnn._flat_weights[0].detach(), ax= axes[0], cmap = 'viridis')
    W_hh = model.rnn._flat_weights[1].detach()
    sns.heatmap(W_hh, ax= axes[1], cmap = 'viridis')
    for i in range(W_hh.shape[0]):
        axes[1].add_patch(patches.Rectangle((i, i), 1, 1, fill=False, edgecolor='white', lw=1.5))
    sns.heatmap(model.linear.weight.detach(), ax= axes[2], cmap = 'viridis')
    pos = axes[1].get_position()
    axes[1].set_position([pos.x0 + 0.005, pos.y0, pos.width, pos.height])
    axes[0].set_title('W_hi')
    axes[1].set_title('W_hh')
    axes[2].set_title('W_oh')
    plt.show()



def plot_logits(x, model):
    x = x.to(th.float32)
    model.eval()
    with th.no_grad():
        out = model.rnn(x.unsqueeze(dim=-1))
        logits = model.linear(out[1]).squeeze(0)
        pred = model(x).squeeze(0).argmax().int()
    fig, axes = plt.subplots(figsize = (10,2))
    sns.heatmap(logits, ax= axes, cmap='RdBu_r', center=True)
    axes.set_xlabel('Hidden dimensions')
    axes.set_ylabel('Logits')
    plt.subplots_adjust(bottom= 0.3)
    fig.text(0, 0.1, f"x = {x[0].int().tolist()}") 
    fig.text(0, 0.04, f"actual index = {task_2nd_argmax(x.squeeze(0))}, predicted index ={pred}") 
    plt.show()

def get_rescaled_weights(model):
    """Return normalized matrices for the supplied scalar-input ReLU model.

    d = abs(W_hi[:, 0]); D = diag(d), with all d > 0.
    W_hi' = D^-1 W_hi; W_hh' = D^-1 W_hh D; W_oh' = W_oh D.
    ReLU(D^-1 z) = D^-1 ReLU(z), so h' = D^-1 h preserves logits.
    This plotting reference does not modify weights or return hidden biases.
    prepare_analysis_model also transforms hidden biases for actual runs.
    An already normalized model has d = 1; original factors in Excel come
    from the snapshot captured before mode selection instead.
    """
    W_hi = model.rnn._flat_weights[0].detach()  # (hidden_size, 1)
    W_hh = model.rnn._flat_weights[1].detach()  # (hidden_size, hidden_size)
    W_oh = model.linear.weight.detach()          # (output_size, hidden_size)

    d = W_hi[:, 0].abs()  # (hidden_size,)

    W_hi_r = W_hi / d[:, None]
    W_hh_r = W_hh / d[:, None] * d[None, :]
    W_oh_r = W_oh * d[None, :]

    return W_hi_r, W_hh_r, W_oh_r


def plot_weights_rescaled(model):
    W_hi_r, W_hh_r, W_oh_r = get_rescaled_weights(model)

    fig, axes = plt.subplots(1, 3, figsize=(13, 5), gridspec_kw={'width_ratios': [4, 20, 20]})
    sns.heatmap(W_hi_r.detach(), ax=axes[0], cmap='viridis', vmin=-1, vmax=1)
    sns.heatmap(W_hh_r.detach(), ax=axes[1], cmap='viridis')
    for i in range(W_hh_r.shape[0]):
        axes[1].add_patch(patches.Rectangle((i, i), 1, 1, fill=False, edgecolor='white', lw=1.5))
    sns.heatmap(W_oh_r.detach(), ax=axes[2], cmap='viridis')
    pos = axes[1].get_position()
    axes[1].set_position([pos.x0 + 0.005, pos.y0, pos.width, pos.height])
    axes[0].set_title("W_hi'")
    axes[1].set_title("W_hh'")
    axes[2].set_title("W_oh'")
    plt.show()


if __name__ == "__main__":
    from alg_zoo import example_2nd_argmax
    model = example_2nd_argmax()
    x= th.tensor([[2, 4, 5, 5, 8, 21, 33, 9, 1, 0]], dtype= th.float32)
    plot_logits(x, model)



