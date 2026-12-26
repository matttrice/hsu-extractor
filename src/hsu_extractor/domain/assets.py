"""Media asset references inside the IR and binary payloads outside the IR."""

from __future__ import annotations

from pydantic import BaseModel


class AssetRef(BaseModel):
    """Serializable metadata for an extracted media asset referenced by DeckDocument."""

    id: str
    filename: str
    media_path: str
    mime_type: str | None = None
    byte_size: int | None = None
    sha256: str | None = None
    width: int | None = None
    height: int | None = None


class MediaBlob(BaseModel):
    """Binary media payload stored alongside DeckDocument in service results."""

    ref: AssetRef
    data: bytes

    @property
    def filename(self) -> str:
        """Return the base filename of the media asset."""
        return self.ref.filename

    @property
    def media_path(self) -> str:
        """Return the archive-relative media path (e.g. 'media/image1.png')."""
        return self.ref.media_path
