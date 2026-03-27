from typing import Any
from pydantic import BaseModel, Field


class Product(BaseModel):
    url: str
    id: int
    name: str
    price: float
    description: str = ""
    characteristic: list[Any]
    urls_photo: list[str]
    name_supplier: str
    url_supplier: str
    sizes: list[str]
    totalquantity: int = 0
    rating: float = 0.0
    count_review: int | None = None