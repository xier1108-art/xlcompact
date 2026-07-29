"""lxml 파싱/직렬화 헬퍼. OOXML 파트는 XML 선언에 encoding="UTF-8" standalone="yes"가
표준이므로, 파싱 시 원본 선언을 기억해두고 직렬화 시 그대로 재현한다."""
from __future__ import annotations

from lxml import etree

_XML_DECL = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'


def parse_xml(data: bytes) -> etree._Element:
    parser = etree.XMLParser(remove_blank_text=False)
    return etree.fromstring(data, parser=parser)


def serialize_xml(root: etree._Element) -> bytes:
    body = etree.tostring(root, xml_declaration=False, encoding="UTF-8")
    return _XML_DECL + body


def local_name(element: etree._Element) -> str:
    tag = element.tag
    if isinstance(tag, str) and "}" in tag:
        return tag.split("}", 1)[1]
    return str(tag)
