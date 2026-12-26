"""Pure lxml geometry, EMU/pixel conversion, 960x540 contain scaling, and group affine math."""

from __future__ import annotations

import math
from dataclasses import dataclass

from hsu_extractor.domain.document import TARGET_CANVAS_HEIGHT, TARGET_CANVAS_WIDTH
from hsu_extractor.domain.geometry import BoundingBox, Dimensions, Number, Point2D
from hsu_extractor.pptx.namespaces import (
    XmlElement,
    elem_find_child,
    find,
    get_shape_id,
    local_name,
)

EMU_PER_INCH: int = 914400
PX_PER_INCH: float = 96.0
PT_PER_INCH: float = 72.0
EMU_PER_PIXEL: int = 9525  # Exact: 914400 / 96
PX_PER_PT: float = PX_PER_INCH / PT_PER_INCH  # Exact: 96 / 72 = 4 / 3
OOXML_ANGLE_UNITS_PER_DEGREE: float = 60000.0

_SHAPE_CONTAINER_TAGS = frozenset({"sp", "cxnSp", "pic", "graphicFrame"})


def emu_to_px(emu: int | float | None) -> int | None:
    """Convert EMU to rounded CSS pixels at 96 DPI."""
    if emu is None:
        return None
    return round(float(emu) / EMU_PER_PIXEL)


def emu_to_px_float(emu: int | float) -> float:
    """Convert EMU to unrounded floating-point CSS pixels at 96 DPI."""
    return float(emu) / EMU_PER_PIXEL


def px_to_emu(px: int | float) -> int:
    """Convert CSS pixels at 96 DPI to integer EMU."""
    return round(float(px) * EMU_PER_PIXEL)


def pt_to_scaled_px(
    pt: int | float,
    scale_factor: float = 1.0,
    *,
    ndigits: int = 1,
) -> float:
    """Convert typographic points to canvas-scaled CSS pixels using exact 96/72 scaling."""
    return round(float(pt) * PX_PER_PT * scale_factor, ndigits)


def centipt_to_scaled_px(
    hundredths_pt: int | float,
    scale_factor: float = 1.0,
    *,
    ndigits: int = 1,
) -> float:
    """Convert OOXML hundredths-of-a-point font sizes (a:rPr@sz) to scaled CSS pixels."""
    return pt_to_scaled_px(float(hundredths_pt) / 100.0, scale_factor, ndigits=ndigits)


def normalize_rotation_deg(raw_rot_units: int | float | None) -> int | float:
    """Convert OOXML 1/60,000-degree rotation units into normalized [0, 360) degrees."""
    if not raw_rot_units:
        return 0
    deg = (float(raw_rot_units) / OOXML_ANGLE_UNITS_PER_DEGREE) % 360.0
    if abs(deg) < 1e-9 or abs(deg - 360.0) < 1e-9:
        return 0
    return deg


def normalize_degrees(degrees: float) -> int | float:
    """Normalize a degree value into [0, 360), returning int 0 when effectively zero."""
    deg = float(degrees) % 360.0
    if abs(deg) < 1e-9 or abs(deg - 360.0) < 1e-9:
        return 0
    return deg


def rotate_point(
    px: float,
    py: float,
    cx: float,
    cy: float,
    degrees: float,
) -> tuple[float, float]:
    """Rotate point (px, py) clockwise around (cx, cy) in screen coordinates (+Y down)."""
    if not degrees:
        return px, py
    rad = math.radians(degrees)
    cos_r = math.cos(rad)
    sin_r = math.sin(rad)
    dx = px - cx
    dy = py - cy
    return cx + dx * cos_r - dy * sin_r, cy + dx * sin_r + dy * cos_r


@dataclass(frozen=True)
class CanvasTransform:
    """Uniform contain transform mapping source slide pixel coordinates onto the target canvas."""

    source_width_px: int
    source_height_px: int
    scale: float
    offset_x: float
    offset_y: float
    target_width: int = TARGET_CANVAS_WIDTH
    target_height: int = TARGET_CANVAS_HEIGHT

    @property
    def source_dimensions(self) -> Dimensions:
        """Return source slide dimensions in rounded 96-DPI pixels."""
        return Dimensions(width=self.source_width_px, height=self.source_height_px)

    @property
    def target_dimensions(self) -> Dimensions:
        """Return target canvas dimensions in pixels."""
        return Dimensions(width=self.target_width, height=self.target_height)

    def map_x(self, x_px: float) -> int:
        """Map an X coordinate from source slide pixels to rounded target canvas pixels."""
        return round(x_px * self.scale + self.offset_x)

    def map_y(self, y_px: float) -> int:
        """Map a Y coordinate from source slide pixels to rounded target canvas pixels."""
        return round(y_px * self.scale + self.offset_y)

    def map_length(self, length_px: float) -> int:
        """Scale a width or height length from source slide pixels to target canvas pixels."""
        return round(length_px * self.scale)

    def map_point(self, x_px: float, y_px: float) -> Point2D:
        """Map a 2D point from source slide pixels to target canvas coordinates."""
        return Point2D(x=self.map_x(x_px), y=self.map_y(y_px))

    def map_box(
        self,
        x_px: float,
        y_px: float,
        w_px: float,
        h_px: float,
        rotation: Number = 0,
    ) -> BoundingBox:
        """Map a source-pixel rectangle and rotation into a 960x540 BoundingBox."""
        return BoundingBox(
            x=self.map_x(x_px),
            y=self.map_y(y_px),
            width=self.map_length(w_px),
            height=self.map_length(h_px),
            rotation=rotation,
        )

    def map_emu_box(
        self,
        x_emu: float,
        y_emu: float,
        w_emu: float,
        h_emu: float,
        rotation: Number = 0,
    ) -> BoundingBox:
        """Map a slide-absolute EMU rectangle and rotation into a 960x540 BoundingBox."""
        return self.map_box(
            emu_to_px_float(x_emu),
            emu_to_px_float(y_emu),
            emu_to_px_float(w_emu),
            emu_to_px_float(h_emu),
            rotation=rotation,
        )

    def scale_pt(self, pt: int | float, *, ndigits: int = 1) -> float:
        """Scale a font size in points to target canvas CSS pixels."""
        return pt_to_scaled_px(pt, self.scale, ndigits=ndigits)


def compute_canvas_transform_from_px(
    slide_width_px: int | float,
    slide_height_px: int | float,
    *,
    target_width: int = TARGET_CANVAS_WIDTH,
    target_height: int = TARGET_CANVAS_HEIGHT,
) -> CanvasTransform:
    """Compute uniform contain scale and centering offsets from source pixel dimensions."""
    w_int = round(slide_width_px)
    h_int = round(slide_height_px)
    if w_int <= 0 or h_int <= 0:
        return CanvasTransform(
            source_width_px=max(w_int, 0),
            source_height_px=max(h_int, 0),
            scale=1.0,
            offset_x=0.0,
            offset_y=0.0,
            target_width=target_width,
            target_height=target_height,
        )
    sx = target_width / w_int
    sy = target_height / h_int
    scale = min(sx, sy)
    offset_x = (target_width - w_int * scale) / 2.0
    offset_y = (target_height - h_int * scale) / 2.0
    return CanvasTransform(
        source_width_px=w_int,
        source_height_px=h_int,
        scale=scale,
        offset_x=offset_x,
        offset_y=offset_y,
        target_width=target_width,
        target_height=target_height,
    )


def compute_canvas_transform(
    slide_w_emu: int,
    slide_h_emu: int,
    *,
    target_width: int = TARGET_CANVAS_WIDTH,
    target_height: int = TARGET_CANVAS_HEIGHT,
) -> CanvasTransform:
    """Compute uniform 960x540 contain transform from source slide EMU dimensions."""
    w_px = emu_to_px(slide_w_emu) or 0
    h_px = emu_to_px(slide_h_emu) or 0
    return compute_canvas_transform_from_px(
        w_px,
        h_px,
        target_width=target_width,
        target_height=target_height,
    )


def compute_scale_factor(
    slide_w_emu: int,
    slide_h_emu: int,
    *,
    target_width: int = TARGET_CANVAS_WIDTH,
    target_height: int = TARGET_CANVAS_HEIGHT,
) -> float:
    """Compute the uniform contain scale factor from source slide EMU to the target canvas."""
    return compute_canvas_transform(
        slide_w_emu,
        slide_h_emu,
        target_width=target_width,
        target_height=target_height,
    ).scale


@dataclass(frozen=True)
class GroupTransform:
    """Composed 2D affine transform mapping child EMU space inside nested p:grpSp to slide EMU.

    Represents the 2x3 matrix:
        x' = a * x + b * y + tx
        y' = c * x + d * y + ty

    Also tracks cumulative orientation flags (`rotation_deg`, `flip_h`, `flip_v`) so
    child bounding boxes, line endpoints, and arcs inherit group flips and rotations.
    """

    a: float = 1.0
    b: float = 0.0
    tx: float = 0.0
    c: float = 0.0
    d: float = 1.0
    ty: float = 0.0
    rotation_deg: float = 0.0
    flip_h: bool = False
    flip_v: bool = False

    @classmethod
    def identity(cls) -> GroupTransform:
        """Return the identity transform."""
        return cls()

    @classmethod
    def from_group_xfrm(cls, xfrm: XmlElement | None) -> GroupTransform:
        """Build a local-to-parent GroupTransform from a p:grpSpPr/a:xfrm element."""
        if xfrm is None:
            return cls.identity()

        off_x, off_y, ext_cx, ext_cy, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy = _read_xfrm_emu(
            xfrm
        )
        if not ch_ext_cx:
            ch_ext_cx = ext_cx if ext_cx else 1
        if not ch_ext_cy:
            ch_ext_cy = ext_cy if ext_cy else 1

        sx = ext_cx / ch_ext_cx if ch_ext_cx else 1.0
        sy = ext_cy / ch_ext_cy if ch_ext_cy else 1.0
        flip_h = xfrm.get("flipH") == "1"
        flip_v = xfrm.get("flipV") == "1"
        rot_deg = float(normalize_rotation_deg(int(xfrm.get("rot", "0"))))

        # Base child-to-outer translation + scale:
        # u = off_x + (x - ch_off_x) * sx = sx * x + (off_x - ch_off_x * sx)
        # v = off_y + (y - ch_off_y) * sy = sy * y + (off_y - ch_off_y * sy)
        a = sx
        b = 0.0
        tx = off_x - ch_off_x * sx
        c = 0.0
        d = sy
        ty = off_y - ch_off_y * sy

        cx = off_x + ext_cx / 2.0
        cy = off_y + ext_cy / 2.0

        # Apply flipH / flipV about outer bounding box center (cx, cy) before rotation.
        if flip_h:
            a = -a
            b = -b
            tx = 2.0 * cx - tx
        if flip_v:
            c = -c
            d = -d
            ty = 2.0 * cy - ty

        # Apply clockwise rotation about (cx, cy).
        if rot_deg:
            rad = math.radians(rot_deg)
            cos_r = math.cos(rad)
            sin_r = math.sin(rad)
            tx_rel = tx - cx
            ty_rel = ty - cy
            a_rot = cos_r * a - sin_r * c
            b_rot = cos_r * b - sin_r * d
            tx_rot = cx + cos_r * tx_rel - sin_r * ty_rel
            c_rot = sin_r * a + cos_r * c
            d_rot = sin_r * b + cos_r * d
            ty_rot = cy + sin_r * tx_rel + cos_r * ty_rel
            a, b, tx, c, d, ty = a_rot, b_rot, tx_rot, c_rot, d_rot, ty_rot

        return cls(
            a=a,
            b=b,
            tx=tx,
            c=c,
            d=d,
            ty=ty,
            rotation_deg=rot_deg,
            flip_h=flip_h,
            flip_v=flip_v,
        )

    @property
    def is_identity(self) -> bool:
        """Return True when this transform performs no translation, scaling, flip, or rotation."""
        return (
            self.a == 1.0
            and self.b == 0.0
            and self.tx == 0.0
            and self.c == 0.0
            and self.d == 1.0
            and self.ty == 0.0
            and self.rotation_deg == 0.0
            and not self.flip_h
            and not self.flip_v
        )

    @property
    def scale_x(self) -> float:
        """Magnitude of local X-axis scaling."""
        return math.hypot(self.a, self.c)

    @property
    def scale_y(self) -> float:
        """Magnitude of local Y-axis scaling."""
        return math.hypot(self.b, self.d)

    def compose(self, child: GroupTransform) -> GroupTransform:
        """Compose this parent transform with a nested child group transform (self o child)."""
        # Matrix multiplication: self @ child
        new_a = self.a * child.a + self.b * child.c
        new_b = self.a * child.b + self.b * child.d
        new_tx = self.a * child.tx + self.b * child.ty + self.tx
        new_c = self.c * child.a + self.d * child.c
        new_d = self.c * child.b + self.d * child.d
        new_ty = self.c * child.tx + self.d * child.ty + self.ty

        # Track orientation parity and net rotation:
        # Reflection in the parent flips the sign of child rotation.
        parent_reflected = self.flip_h ^ self.flip_v
        child_rot_signed = -child.rotation_deg if parent_reflected else child.rotation_deg
        new_rot = float(normalize_degrees(self.rotation_deg + child_rot_signed))

        return GroupTransform(
            a=new_a,
            b=new_b,
            tx=new_tx,
            c=new_c,
            d=new_d,
            ty=new_ty,
            rotation_deg=new_rot,
            flip_h=self.flip_h ^ child.flip_h,
            flip_v=self.flip_v ^ child.flip_v,
        )

    def apply_point(self, x_emu: float, y_emu: float) -> tuple[float, float]:
        """Map a 2D point from group child EMU space into slide-absolute EMU space."""
        return (
            self.a * x_emu + self.b * y_emu + self.tx,
            self.c * x_emu + self.d * y_emu + self.ty,
        )

    def apply_emu_box(
        self,
        x_emu: float,
        y_emu: float,
        w_emu: float,
        h_emu: float,
        *,
        rotation_deg: float = 0.0,
    ) -> tuple[float, float, float, float, int | float]:
        """Transform a child bounding box in EMU to slide-absolute EMU and effective rotation.

        Returns `(abs_x_emu, abs_y_emu, abs_w_emu, abs_h_emu, effective_rotation_deg)`.
        """
        if self.is_identity:
            return x_emu, y_emu, w_emu, h_emu, normalize_degrees(rotation_deg)

        # Fast path for unrotated, unflipped groups (exact affine offset + scale).
        if not self.rotation_deg and not self.flip_h and not self.flip_v:
            return (
                self.tx + self.a * x_emu,
                self.ty + self.d * y_emu,
                self.a * w_emu,
                self.d * h_emu,
                normalize_degrees(rotation_deg),
            )

        # General path supporting group flipH, flipV, and rotation.
        child_cx = x_emu + w_emu / 2.0
        child_cy = y_emu + h_emu / 2.0
        abs_cx, abs_cy = self.apply_point(child_cx, child_cy)
        abs_w = self.scale_x * w_emu
        abs_h = self.scale_y * h_emu
        abs_x = abs_cx - abs_w / 2.0
        abs_y = abs_cy - abs_h / 2.0

        reflected = self.flip_h ^ self.flip_v
        signed_child_rot = -rotation_deg if reflected else rotation_deg
        eff_rot = normalize_degrees(self.rotation_deg + signed_child_rot)
        return abs_x, abs_y, abs_w, abs_h, eff_rot

    def apply_flips(self, flip_h: bool, flip_v: bool) -> tuple[bool, bool]:
        """Combine child shape flip flags with group flip flags."""
        return self.flip_h ^ flip_h, self.flip_v ^ flip_v


def _read_xfrm_emu(
    xfrm: XmlElement | None,
) -> tuple[int, int, int, int, int, int, int, int]:
    """Read (off_x, off_y, ext_cx, ext_cy, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy) in EMU."""
    if xfrm is None:
        return (0, 0, 0, 0, 0, 0, 0, 0)
    off = elem_find_child(xfrm, "a:off")
    ext = elem_find_child(xfrm, "a:ext")
    ch_off = elem_find_child(xfrm, "a:chOff")
    ch_ext = elem_find_child(xfrm, "a:chExt")
    return (
        int(off.get("x", "0")) if off is not None else 0,
        int(off.get("y", "0")) if off is not None else 0,
        int(ext.get("cx", "0")) if ext is not None else 0,
        int(ext.get("cy", "0")) if ext is not None else 0,
        int(ch_off.get("x", "0")) if ch_off is not None else 0,
        int(ch_off.get("y", "0")) if ch_off is not None else 0,
        int(ch_ext.get("cx", "0")) if ch_ext is not None else 0,
        int(ch_ext.get("cy", "0")) if ch_ext is not None else 0,
    )


def compute_group_transforms(slide_root: XmlElement) -> dict[str, GroupTransform]:
    """Walk slide p:spTree and return `{shape_id: GroupTransform}` for every element.

    Covers `p:sp`, `p:cxnSp`, `p:pic`, `p:graphicFrame` (including `a:tbl` tables),
    and `p:grpSp` nodes across arbitrary nesting depths.
    """
    transforms: dict[str, GroupTransform] = {}
    sp_tree = find(slide_root, ".//p:spTree")
    if sp_tree is None:
        return transforms

    def _walk(container: XmlElement, parent_xform: GroupTransform) -> None:
        for child in container:
            tag = local_name(child)
            if tag == "grpSp":
                gid = get_shape_id(child)
                if gid:
                    transforms[gid] = parent_xform
                grp_sp_pr = elem_find_child(child, "p:grpSpPr")
                xfrm = elem_find_child(grp_sp_pr, "a:xfrm") if grp_sp_pr is not None else None
                local_xform = GroupTransform.from_group_xfrm(xfrm)
                composed = parent_xform.compose(local_xform)
                _walk(child, composed)
            elif tag in _SHAPE_CONTAINER_TAGS:
                sid = get_shape_id(child)
                if sid:
                    transforms[sid] = parent_xform
            else:
                # Descend into structural containers such as mc:AlternateContent
                _walk(child, parent_xform)

    _walk(sp_tree, GroupTransform.identity())
    return transforms


def compute_group_membership(slide_root: XmlElement) -> dict[str, str]:
    """Return `{child_shape_id: parent_group_id}` for every element nested inside a p:grpSp."""
    membership: dict[str, str] = {}
    sp_tree = find(slide_root, ".//p:spTree")
    if sp_tree is None:
        return membership

    def _walk(container: XmlElement, current_group_id: str | None) -> None:
        for child in container:
            tag = local_name(child)
            if tag == "grpSp":
                gid = get_shape_id(child)
                if gid and current_group_id:
                    membership[gid] = current_group_id
                _walk(child, gid or current_group_id)
            elif tag in _SHAPE_CONTAINER_TAGS:
                sid = get_shape_id(child)
                if sid and current_group_id:
                    membership[sid] = current_group_id
            else:
                _walk(child, current_group_id)

    _walk(sp_tree, None)
    return membership


def extract_xfrm_element(shape_elem: XmlElement) -> XmlElement | None:
    """Locate the transform element (`p:spPr/a:xfrm`, `p:grpSpPr/a:xfrm`, or `p:xfrm`)."""
    sp_pr = elem_find_child(shape_elem, "p:spPr")
    if sp_pr is not None:
        xfrm = elem_find_child(sp_pr, "a:xfrm")
        if xfrm is not None:
            return xfrm
    p_xfrm = elem_find_child(shape_elem, "p:xfrm")
    if p_xfrm is not None:
        return p_xfrm
    grp_sp_pr = elem_find_child(shape_elem, "p:grpSpPr")
    if grp_sp_pr is not None:
        return elem_find_child(grp_sp_pr, "a:xfrm")
    return None


def get_xfrm_flips(shape_elem: XmlElement) -> tuple[bool, bool]:
    """Return `(flip_h, flip_v)` booleans from a shape element's transform."""
    xfrm = extract_xfrm_element(shape_elem)
    if xfrm is None:
        return False, False
    return xfrm.get("flipH") == "1", xfrm.get("flipV") == "1"


def extract_layout_from_xfrm(
    xfrm: XmlElement | None,
    canvas: CanvasTransform | None = None,
    *,
    group_transform: GroupTransform | None = None,
) -> BoundingBox | None:
    """Extract a BoundingBox from an `a:xfrm` or `p:xfrm` XML element.

    Applies `group_transform` in EMU space before converting to source pixels and
    mapping onto `canvas` (or rounding source pixels directly when `canvas` is None).
    """
    if xfrm is None:
        return None
    off = elem_find_child(xfrm, "a:off")
    ext = elem_find_child(xfrm, "a:ext")
    if off is None or ext is None:
        return None

    x_emu = float(int(off.get("x", "0")))
    y_emu = float(int(off.get("y", "0")))
    w_emu = float(int(ext.get("cx", "0")))
    h_emu = float(int(ext.get("cy", "0")))
    rotation: int | float = normalize_rotation_deg(int(xfrm.get("rot", "0")))

    if group_transform is not None:
        x_emu, y_emu, w_emu, h_emu, rotation = group_transform.apply_emu_box(
            x_emu,
            y_emu,
            w_emu,
            h_emu,
            rotation_deg=float(rotation),
        )

    if canvas is not None:
        return canvas.map_emu_box(x_emu, y_emu, w_emu, h_emu, rotation=rotation)

    return BoundingBox(
        x=round(emu_to_px_float(x_emu)),
        y=round(emu_to_px_float(y_emu)),
        width=round(emu_to_px_float(w_emu)),
        height=round(emu_to_px_float(h_emu)),
        rotation=rotation,
    )


def extract_layout_from_element(
    shape_elem: XmlElement,
    canvas: CanvasTransform | None = None,
    *,
    group_transform: GroupTransform | None = None,
) -> BoundingBox | None:
    """Extract a BoundingBox from any shape, connector, picture, group, or graphicFrame."""
    xfrm = extract_xfrm_element(shape_elem)
    return extract_layout_from_xfrm(xfrm, canvas, group_transform=group_transform)
