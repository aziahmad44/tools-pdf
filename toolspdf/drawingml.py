"""Bentuk vektor sebagai XML DrawingML, dipakai Word dan PowerPoint."""

EMU = 12700  # satu poin


def emu(points) -> int:
    return int(round(points * EMU))


def geometry(shape) -> str:
    """<a:custGeom> yang menggambar ulang jalur vektor persis seperti di PDF."""
    x0, y0, x1, y1 = shape.box
    width, height = max(emu(x1 - x0), 1), max(emu(y1 - y0), 1)

    def point(p):
        return f'<a:pt x="{emu(p.x - x0)}" y="{emu(p.y - y0)}"/>'

    paths = []
    for path in shape.paths:
        steps = []
        for step in path:
            if step[0] == "M":
                steps.append(f"<a:moveTo>{point(step[1])}</a:moveTo>")
            elif step[0] == "L":
                steps.append(f"<a:lnTo>{point(step[1])}</a:lnTo>")
            elif step[0] == "C":
                steps.append(f"<a:cubicBezTo>{''.join(point(p) for p in step[1:])}</a:cubicBezTo>")
            else:
                steps.append("<a:close/>")
        paths.append("".join(steps))
    body = "".join(f'<a:path w="{width}" h="{height}">{p}</a:path>' for p in paths)
    return ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
            f'<a:rect l="0" t="0" r="0" b="0"/><a:pathLst>{body}</a:pathLst></a:custGeom>')


def _solid(color, alpha):
    inner = f'<a:alpha val="{int(alpha * 100000)}"/>' if alpha < 0.999 else ""
    return f'<a:solidFill><a:srgbClr val="{color}">{inner}</a:srgbClr></a:solidFill>'


def paint(shape) -> str:
    fill = _solid(shape.fill, shape.fill_alpha) if shape.fill else "<a:noFill/>"
    if shape.stroke:
        line = (f'<a:ln w="{max(emu(shape.width), 3175)}">'
                f'{_solid(shape.stroke, shape.stroke_alpha)}</a:ln>')
    else:
        line = "<a:ln><a:noFill/></a:ln>"
    return fill + line


def properties(shape, offset=True) -> str:
    x0, y0, x1, y1 = shape.box
    position = f'<a:off x="{emu(x0) if offset else 0}" y="{emu(y0) if offset else 0}"/>'
    size = f'<a:ext cx="{max(emu(x1 - x0), 1)}" cy="{max(emu(y1 - y0), 1)}"/>'
    return f"<a:xfrm>{position}{size}</a:xfrm>{geometry(shape)}{paint(shape)}"
