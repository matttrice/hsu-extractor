"""PowerPoint OOXML reading and export subsystem."""

from hsu_extractor.pptx.archive import PptxArchive, PptxSource, Relationship, SlideXmlContext
from hsu_extractor.pptx.namespaces import NS, XmlElement, find, findall, get_attr, local_name, qn
from hsu_extractor.pptx.writer import PptxDeckWriter

__all__ = [
    "NS",
    "PptxArchive",
    "PptxDeckWriter",
    "PptxSource",
    "Relationship",
    "SlideXmlContext",
    "XmlElement",
    "find",
    "findall",
    "get_attr",
    "local_name",
    "qn",
]
