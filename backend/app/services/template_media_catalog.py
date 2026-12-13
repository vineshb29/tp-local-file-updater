from __future__ import annotations

import hashlib
import io
import json
import mimetypes
import re
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timezone
from functools import lru_cache
from pathlib import Path
from typing import Dict, Iterable, List, Optional

try:
    from PIL import Image
except Exception:  # pragma: no cover
    Image = None  # type: ignore

ROLE_LOGO_LIGHT_BG = "logo_light_bg"
ROLE_LOGO_DARK_BG = "logo_dark_bg"
ROLE_PIXEL_PATTERN = "pixel_pattern"
ROLE_BACKGROUND = "background"
ROLE_FOOTER_GRAPHIC = "footer_graphic"
ROLE_WATERMARK = "watermark"
ROLE_SECTION_GRAPHIC = "section_graphic"

REQUIRED_TEMPLATE_ROLES = {ROLE_LOGO_LIGHT_BG: "error", ROLE_PIXEL_PATTERN: "warning"}

SLIDE_INDEX_TO_LAYOUT = {
    1: "title",
    2: "agenda",
    3: "executive_summary",
    4: "section",
    5: "big_message",
    6: "two_column",
    7: "three_pillar",
    8: "process_flow",
    9: "timeline",
    10: "chart",
    11: "table",
    12: "risk_mitigation",
    13: "recommendation",
    14: "closing",
}

PLACEHOLDER_NAMES_BY_ROLE = {
    ROLE_LOGO_LIGHT_BG: ["logo_primary", "logo_footer", "brand_logo"],
    ROLE_LOGO_DARK_BG: ["logo_on_dark", "logo_cover", "brand_logo_dark_bg"],
    ROLE_PIXEL_PATTERN: ["pixel_pattern", "decorative_pixel_grid", "section_pattern"],
    ROLE_BACKGROUND: ["cover_background", "section_background", "content_background"],
    ROLE_FOOTER_GRAPHIC: ["footer_graphic", "footer_brand_bar"],
    ROLE_WATERMARK: ["watermark", "brand_watermark"],
    ROLE_SECTION_GRAPHIC: ["section_right_visual", "transition_visual", "decorative_section_graphic"],
    "logo": ["logo_primary", "logo_footer", "brand_logo"],
}

@dataclass(frozen=True)
class TemplateMediaAsset:
    id: str
    package_path: str
    content_type: str
    extension: str
    sha1: str
    size_bytes: int
    width: Optional[int] = None
    height: Optional[int] = None
    owners: List[str] = field(default_factory=list)
    roles: List[str] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {
            "id": self.id,
            "package_path": self.package_path,
            "content_type": self.content_type,
            "extension": self.extension,
            "sha1": self.sha1,
            "size_bytes": self.size_bytes,
            "width": self.width,
            "height": self.height,
            "owners": list(self.owners),
            "roles": list(self.roles),
            "primary_role": self.role,
        }

    @property
    def role(self) -> Optional[str]:
        return self.roles[0] if self.roles else None

class TemplateMediaCatalog:
    def __init__(self, template_path: str | Path):
        self.template_path = Path(template_path)
        if not self.template_path.exists():
            raise FileNotFoundError(f"Template not found: {self.template_path}")
        self.assets: List[TemplateMediaAsset] = []
        self._bytes_by_path: Dict[str, bytes] = {}
        self._by_sha1: Dict[str, TemplateMediaAsset] = {}
        self._load()

    def _load(self) -> None:
        with zipfile.ZipFile(self.template_path) as z:
            media = sorted(n for n in z.namelist() if n.startswith("ppt/media/") and not n.endswith("/"))
            owners_by_media = self._collect_owners(z)
            assets: List[TemplateMediaAsset] = []
            for name in media:
                raw = z.read(name)
                self._bytes_by_path[name] = raw
                sha1 = hashlib.sha1(raw).hexdigest()
                ext = Path(name).suffix.lower().lstrip(".")
                content_type = mimetypes.types_map.get("." + ext, "application/octet-stream")
                width, height = self._dimensions(name, raw)
                roles = self._infer_roles(name, raw, width, height, owners_by_media.get(name, []))
                asset = TemplateMediaAsset(
                    id=f"asset_{len(assets)+1:03d}",
                    package_path=name,
                    content_type=content_type,
                    extension=ext,
                    sha1=sha1,
                    size_bytes=len(raw),
                    width=width,
                    height=height,
                    owners=owners_by_media.get(name, []),
                    roles=roles,
                )
                assets.append(asset)
                self._by_sha1[sha1] = asset
            self.assets = assets

    def _collect_owners(self, z: zipfile.ZipFile) -> Dict[str, List[str]]:
        owners: Dict[str, List[str]] = {}
        # Map relationship ids in slide/layout/master rels to media paths.
        for rel_name in [n for n in z.namelist() if n.startswith("ppt/") and n.endswith(".rels")]:
            rel_dir = str(Path(rel_name).parent)
            xml = z.read(rel_name).decode("utf-8", errors="ignore")
            for rid, target in re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', xml):
                if "media/" not in target:
                    continue
                if target.startswith("../"):
                    target_path = "ppt/" + target[3:]
                elif target.startswith("/ppt/"):
                    target_path = target.lstrip("/")
                else:
                    target_path = str(Path(rel_dir).parent / target).replace("\\", "/")
                if target_path.startswith("ppt/media/"):
                    owners.setdefault(target_path, []).append(rel_name)
        return owners

    def _dimensions(self, name: str, raw: bytes) -> tuple[Optional[int], Optional[int]]:
        if name.lower().endswith(".svg"):
            txt = raw[:2000].decode("utf-8", errors="ignore")
            m = re.search(r'<svg[^>]*\bwidth="([\d.]+)"[^>]*\bheight="([\d.]+)"', txt)
            if m:
                return int(float(m.group(1))), int(float(m.group(2)))
            m = re.search(r'viewBox="[\d.\-]+ [\d.\-]+ ([\d.]+) ([\d.]+)"', txt)
            if m:
                return int(float(m.group(1))), int(float(m.group(2)))
            return None, None
        if Image is not None:
            try:
                im = Image.open(io.BytesIO(raw))
                return int(im.width), int(im.height)
            except Exception:
                return None, None
        return None, None

    def _infer_roles(self, name: str, raw: bytes, width: Optional[int], height: Optional[int], owners: List[str]) -> List[str]:
        roles: List[str] = []
        ext = Path(name).suffix.lower()
        # In the Company template the logo appears as relatively small wide PNG/SVG assets.
        if ext == ".svg" or ((width or 0) <= 800 and (height or 0) <= 350 and (width or 1) / max(height or 1, 1) > 1.8):
            roles.append(ROLE_LOGO_LIGHT_BG)
            roles.append("logo")
        if (width or 0) >= 700 and (height or 0) >= 300:
            roles.append(ROLE_BACKGROUND)
        if (width or 0) >= 700 and (height or 0) >= 700:
            roles.append(ROLE_PIXEL_PATTERN)
        if any("slideMasters" in o or "slideLayouts" in o for o in owners):
            if ROLE_FOOTER_GRAPHIC not in roles:
                roles.append(ROLE_FOOTER_GRAPHIC)
        if "image11" in name or "image12" in name:
            if ROLE_PIXEL_PATTERN not in roles:
                roles.append(ROLE_PIXEL_PATTERN)
            if ROLE_SECTION_GRAPHIC not in roles:
                roles.append(ROLE_SECTION_GRAPHIC)
        return list(dict.fromkeys(roles))

    def to_dict(self) -> dict:
        return {
            "template_path": str(self.template_path),
            "generated_at": datetime.now(timezone.utc).isoformat(),
            "asset_count": len(self.assets),
            "required_template_roles": dict(REQUIRED_TEMPLATE_ROLES),
            "assets": [asset.to_dict() for asset in self.assets],
        }

    def placeholder_catalog(self) -> dict:
        """Return a reusable asset-placeholder catalog for PPT agents.

        This catalog is intentionally separate from the low-level media manifest.
        It tells the deck planner/renderer which original PPTX image bytes can be
        used for semantic placeholders such as logo_primary, cover_background,
        pixel_pattern, footer_graphic, and section_right_visual.
        """
        placeholders = []
        for asset in self.assets:
            layouts = self._suggest_layouts(asset)
            names = self._suggest_placeholder_names(asset)
            primary = names[0]
            placeholders.append({
                "placeholder_id": f"ph_{asset.id}",
                "placeholder_name": primary,
                "alternate_names": names[1:],
                "asset_id": asset.id,
                "semantic_roles": list(asset.roles),
                "source_package_path": asset.package_path,
                "content_type": asset.content_type,
                "extension": asset.extension,
                "sha1": asset.sha1,
                "size_bytes": asset.size_bytes,
                "width": asset.width,
                "height": asset.height,
                "owners": list(asset.owners),
                "suggested_layouts": layouts,
                "insertion_policy": (
                    "template-owned: use original PPTX bytes/relationships; do not regenerate or redraw"
                    if asset.roles else
                    "template asset: reuse original PPTX bytes when selected; do not approximate"
                ),
                "usage_notes": self._usage_notes(asset),
            })
        return {
            "catalog_type": "company_template_asset_placeholders",
            "canonical_template": str(self.template_path),
            "generated_at": datetime.now(timezone.utc).isoformat(),
            "asset_count": len(self.assets),
            "rules": [
                "PPTX-embedded media is authoritative for logos, backgrounds, pixel patterns, footers and decorative assets.",
                "Do not use AI-generated images for template-owned brand assets.",
                "Only use new/generated images for genuinely new user-requested content visuals.",
                "When a loose file matches a PPTX media SHA1, prefer the PPTX media bytes.",
            ],
            "required_template_roles": dict(REQUIRED_TEMPLATE_ROLES),
            "placeholders": placeholders,
            "lookup_by_role": self._lookup_by_role(placeholders),
            "lookup_by_layout": self._lookup_by_layout(placeholders),
        }

    def export_catalogs(self, output_dir: str | Path, *, include_asset_files: bool = True) -> dict:
        """Write JSON catalogs and optionally extracted original image files."""
        out = Path(output_dir)
        out.mkdir(parents=True, exist_ok=True)
        media_out = out / "template_media_assets"
        if include_asset_files:
            media_out.mkdir(parents=True, exist_ok=True)

        media_manifest = self.to_dict()
        placeholder_manifest = self.placeholder_catalog()

        if include_asset_files:
            for asset in self.assets:
                filename = f"{asset.id}_{Path(asset.package_path).name}"
                target = media_out / filename
                target.write_bytes(self.asset_bytes(asset))
                for item in media_manifest["assets"]:
                    if item["id"] == asset.id:
                        item["extracted_file"] = str(target.relative_to(out)).replace("\\", "/")
                for item in placeholder_manifest["placeholders"]:
                    if item["asset_id"] == asset.id:
                        item["extracted_file"] = str(target.relative_to(out)).replace("\\", "/")

        (out / "template_media_catalog.json").write_text(
            json.dumps(media_manifest, indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
        (out / "asset_placeholder_catalog.json").write_text(
            json.dumps(placeholder_manifest, indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
        return {
            "template_media_catalog": str(out / "template_media_catalog.json"),
            "asset_placeholder_catalog": str(out / "asset_placeholder_catalog.json"),
            "asset_dir": str(media_out) if include_asset_files else None,
            "asset_count": len(self.assets),
        }

    def _suggest_placeholder_names(self, asset: TemplateMediaAsset) -> List[str]:
        names: List[str] = []
        for role in asset.roles:
            names.extend(PLACEHOLDER_NAMES_BY_ROLE.get(role, []))
        if not names:
            names.append(f"asset_{asset.id}_placeholder")
        return list(dict.fromkeys(names))

    def _suggest_layouts(self, asset: TemplateMediaAsset) -> List[str]:
        layouts = set()
        for owner in asset.owners:
            m = re.search(r"slides/_rels/slide(\d+)\.xml\.rels", owner)
            if m:
                layout = SLIDE_INDEX_TO_LAYOUT.get(int(m.group(1)))
                if layout:
                    layouts.add(layout)
            if "slideMasters" in owner:
                layouts.add("global_master")
            if "slideLayouts" in owner:
                layouts.add("layout_master")
        for role in asset.roles:
            if role in {ROLE_LOGO_LIGHT_BG, ROLE_LOGO_DARK_BG, "logo", ROLE_FOOTER_GRAPHIC}:
                layouts.add("all_layouts")
            if role in {ROLE_BACKGROUND, ROLE_PIXEL_PATTERN}:
                layouts.update({"title", "section", "closing"})
            if role == ROLE_SECTION_GRAPHIC:
                layouts.add("section")
        return sorted(layouts) if layouts else ["available_on_request"]

    def _usage_notes(self, asset: TemplateMediaAsset) -> str:
        roles = set(asset.roles)
        if ROLE_LOGO_LIGHT_BG in roles or "logo" in roles:
            return "Use for Company logo placeholders; preserve the original PPTX bytes."
        if ROLE_PIXEL_PATTERN in roles:
            return "Use for decorative pixel-pattern placeholders and section/cover accents."
        if ROLE_BACKGROUND in roles:
            return "Use as a background or large decorative image only when layout geometry expects it."
        if ROLE_FOOTER_GRAPHIC in roles:
            return "Use for footer or brand-bar placeholders; normally inherited from the template."
        if ROLE_SECTION_GRAPHIC in roles:
            return "Use for section divider or right-side decorative visual placeholders."
        return "Reusable embedded template image; keep original bytes and placement rules from the catalog."

    def _lookup_by_role(self, placeholders: list[dict]) -> dict:
        out: Dict[str, List[str]] = {}
        for item in placeholders:
            roles = item.get("semantic_roles") or ["unclassified"]
            for role in roles:
                out.setdefault(role, []).append(item["placeholder_id"])
        return out

    def _lookup_by_layout(self, placeholders: list[dict]) -> dict:
        out: Dict[str, List[str]] = {}
        for item in placeholders:
            for layout in item.get("suggested_layouts") or []:
                out.setdefault(layout, []).append(item["placeholder_id"])
        return out

    def find_by_role(self, role: str) -> Optional[TemplateMediaAsset]:
        role = (role or "").lower()
        aliases = {
            "logo": ROLE_LOGO_LIGHT_BG,
            "background": ROLE_BACKGROUND,
            "footer": ROLE_FOOTER_GRAPHIC,
            "watermark": ROLE_WATERMARK,
            "pixel_pattern": ROLE_PIXEL_PATTERN,
        }
        wanted = aliases.get(role, role)
        for asset in self.assets:
            if wanted in asset.roles or role in asset.roles:
                return asset
        return self.assets[0] if self.assets else None

    def asset_bytes(self, asset: TemplateMediaAsset) -> bytes:
        return self._bytes_by_path[asset.package_path]

    def resolve_loose_file(self, path: str | Path) -> Optional[TemplateMediaAsset]:
        p = Path(path)
        if not p.is_file():
            return None
        try:
            sha1 = hashlib.sha1(p.read_bytes()).hexdigest()
            return self._by_sha1.get(sha1)
        except Exception:
            return None

    def required_role_hashes(self) -> Dict[str, str]:
        out: Dict[str, str] = {}
        for role in REQUIRED_TEMPLATE_ROLES:
            asset = self.find_by_role(role)
            if asset:
                out[role] = asset.sha1
        return out

def export_template_asset_catalogs(
    template_path: str | Path,
    output_dir: str | Path,
    *,
    include_asset_files: bool = True,
) -> dict:
    """Convenience wrapper used by scripts/tests to materialise the catalogs."""
    return TemplateMediaCatalog(template_path).export_catalogs(
        output_dir,
        include_asset_files=include_asset_files,
    )


def _default_template_path() -> Path:
    return Path(__file__).resolve().parents[1] / "assets" / "templates" / "company_client_template.pptx"


def main() -> int:
    import argparse

    parser = argparse.ArgumentParser(description="Export Company PPTX template media and placeholder catalogs.")
    parser.add_argument("--template", default=str(_default_template_path()))
    parser.add_argument("--output-dir", default="output")
    parser.add_argument("--no-assets", action="store_true", help="Only write JSON catalogs, not extracted image files")
    args = parser.parse_args()

    result = export_template_asset_catalogs(
        args.template,
        args.output_dir,
        include_asset_files=not args.no_assets,
    )
    print(json.dumps(result, indent=2))
    return 0


@lru_cache(maxsize=16)
def get_template_media_catalog(template_path: str | Path) -> TemplateMediaCatalog:
    return TemplateMediaCatalog(Path(template_path))

def media_hashes_in_pptx(pptx_bytes: bytes) -> set[str]:
    with zipfile.ZipFile(io.BytesIO(pptx_bytes)) as z:
        return {hashlib.sha1(z.read(n)).hexdigest() for n in z.namelist() if n.startswith("ppt/media/") and not n.endswith("/")}

def check_required_template_media(pptx_bytes: bytes, template_path: str | Path) -> List[dict]:
    catalog = get_template_media_catalog(Path(template_path))
    present = media_hashes_in_pptx(pptx_bytes)
    checks: List[dict] = []
    for role, severity in REQUIRED_TEMPLATE_ROLES.items():
        asset = catalog.find_by_role(role)
        passed = bool(asset and asset.sha1 in present)
        checks.append({
            "name": f"template_media_{role}",
            "passed": passed,
            "severity": severity,
            "message": (
                f"Template media role '{role}' retained" if passed else f"Template media role '{role}' missing from output"
            ),
        })
    return checks


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
