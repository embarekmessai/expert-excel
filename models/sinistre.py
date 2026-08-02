# from typing import Annotated

# from fastapi import Depends, FastAPI, HTTPException, Query
from sqlmodel import Field, Session, SQLModel, create_engine, select

class Sinistre(SQLModel, table=True):
    id: int | None = Field(default=None, primary_key=True)
    assure: str | None = Field(default=None, index=True)
    tiers: str | None = Field(default=None, index=True)
    sinistre: str | None = Field(default=None)
    date_accident: str | None = Field(default=None)
    montant_dommage: float | None = Field(default=None)
    hair_ttc: float
    excel_file: str 
    excel_row: int
    created_at: str | None = Field(default=None)
    updated_at: str | None = Field(default=None)
# Code below omitted 👇