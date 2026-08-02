# from typing import Annotated

# from fastapi import Depends, FastAPI, HTTPException, Query
from sqlmodel import Field, Session, SQLModel, create_engine, select
from sqlalchemy import UniqueConstraint

class ExcelRecaps(SQLModel, table=True):
    __table_args__ = (UniqueConstraint("title"),)  # ← Garantit l'unicité
    
    id: int | None = Field(default=None, primary_key=True)
    title: str  # ex: "08/2026" — clé métier unique
    path: str
    raws: int | None = Field(default=None)
    created_at: str | None = Field(default=None)
    updated_at: str | None = Field(default=None)