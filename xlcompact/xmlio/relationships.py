"""OPC 관계 그래프(.rels)와 [Content_Types].xml을 정합성 있게 패치하는 헬퍼.

xlsx 안에서 파트를 완전히 제거할 때는 그 파트를 가리키는 관계(.rels)와
콘텐츠 타입 선언([Content_Types].xml)도 함께 지워야 한다. 이걸 빠뜨리면
Excel이 파일을 열 때 "복구하시겠습니까?" 프롬프트를 띄운다. 이 모듈은
그런 3자 정합성(파트 / .rels / Content_Types)을 한 번에 관리한다.
"""
from __future__ import annotations

import posixpath

from lxml import etree

from xlcompact.constants import NS
from xlcompact.xmlio.package import OpcPackage

CONTENT_TYPES_PART = "[Content_Types].xml"


def rels_path_for(part_name: str) -> str:
    """part_name과 같은 디렉터리의 _rels/<basename>.rels 경로를 반환."""
    if "/" in part_name:
        directory, base = part_name.rsplit("/", 1)
        return f"{directory}/_rels/{base}.rels"
    return f"_rels/{part_name}.rels"


def resolve_relative_target(owner_part_name: str, target: str) -> str:
    """.rels의 Target(상대경로 또는 절대경로)을 owner_part_name 기준으로 풀어
    zip 안의 완전한 파트 이름으로 변환한다. 예: owner='xl/worksheets/sheet1.xml',
    target='../drawings/drawing1.xml' -> 'xl/drawings/drawing1.xml'"""
    if target.startswith("/"):
        return target.lstrip("/")
    owner_dir = posixpath.dirname(owner_part_name)
    return posixpath.normpath(posixpath.join(owner_dir, target))


def owner_of_rels(rels_path: str) -> str:
    """rels_path_for의 역함수. 'xl/drawings/_rels/drawing1.xml.rels' ->
    'xl/drawings/drawing1.xml', '_rels/.rels' -> '' (패키지 루트)."""
    directory, base = rels_path.rsplit("/", 1) if "/" in rels_path else ("", rels_path)
    owner_base = base[: -len(".rels")]
    parent = directory[: -len("_rels")].rstrip("/")
    return f"{parent}/{owner_base}" if parent else owner_base


def relative_target(owner_part_name: str, part_name: str) -> str:
    """resolve_relative_target의 역함수: owner 기준 상대경로를 만든다."""
    owner_dir = posixpath.dirname(owner_part_name)
    if not owner_dir:
        return part_name
    return posixpath.relpath(part_name, owner_dir)


def get_relationships(package: OpcPackage, part_name: str) -> dict[str, tuple[str, str]]:
    """part_name을 소유자로 하는 .rels 파트를 읽어 {rId: (type, target)} 반환.
    .rels 파트가 없으면 빈 dict."""
    rels_path = rels_path_for(part_name)
    if not package.has_part(rels_path):
        return {}
    root = package.get_xml(rels_path)
    result: dict[str, tuple[str, str]] = {}
    for rel in root.findall(f"{{{NS['pkgrel']}}}Relationship"):
        result[rel.get("Id")] = (rel.get("Type"), rel.get("Target"))
    return result


def remove_relationship(package: OpcPackage, part_name: str, r_id: str) -> None:
    rels_path = rels_path_for(part_name)
    if not package.has_part(rels_path):
        return
    root = package.get_xml(rels_path)
    for rel in root.findall(f"{{{NS['pkgrel']}}}Relationship"):
        if rel.get("Id") == r_id:
            root.remove(rel)
            break
    if len(root) == 0:
        package.remove_part(rels_path)
    else:
        package.mark_dirty(rels_path)


def remove_content_type_override(package: OpcPackage, part_name: str) -> None:
    """[Content_Types].xml에서 이 파트를 가리키는 <Override PartName="/part_name">를 제거."""
    if not package.has_part(CONTENT_TYPES_PART):
        return
    root = package.get_xml(CONTENT_TYPES_PART)
    target = "/" + part_name if not part_name.startswith("/") else part_name
    for override in root.findall(f"{{{NS['ct']}}}Override"):
        if override.get("PartName") == target:
            root.remove(override)
            package.mark_dirty(CONTENT_TYPES_PART)
            return


def ensure_default_content_type(package: OpcPackage, extension: str, content_type: str) -> None:
    """[Content_Types].xml에 <Default Extension=...>가 없으면 추가한다
    (예: PNG만 있던 파일에 처음으로 JPEG 그림이 생길 때)."""
    root = package.get_xml(CONTENT_TYPES_PART)
    for default in root.findall(f"{{{NS['ct']}}}Default"):
        if (default.get("Extension") or "").lower() == extension.lower():
            return
    el = root.makeelement(
        f"{{{NS['ct']}}}Default", {"Extension": extension, "ContentType": content_type}
    )
    root.insert(0, el)
    package.mark_dirty(CONTENT_TYPES_PART)


def remove_part_fully(package: OpcPackage, part_name: str) -> None:
    """파트 자체 + 그 파트를 소유하는 .rels + Content_Types Override를 모두 제거.
    이 파트를 '가리키는' 다른 파트의 관계는 건드리지 않는다 — 그건 호출부가
    remove_relationship(owner, r_id)로 별도 처리해야 한다."""
    package.remove_part(part_name)
    package.remove_part(rels_path_for(part_name))
    remove_content_type_override(package, part_name)
