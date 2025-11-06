import asyncio
import databases
from numpy import True_
import sqlalchemy
import uuid
from sqlalchemy import create_engine
from sqlalchemy.engine import make_url
from sqlalchemy.ext.asyncio import create_async_engine

from .config import settings

DATABASE_URL = str(settings.database_url)

metadata = sqlalchemy.MetaData()

_url = make_url(DATABASE_URL)
_backend = _url.get_backend_name()
_drivername = _url.drivername or _backend


def _needs_async_engine(driver: str) -> bool:
    return "+" in driver and driver.split("+")[-1] in {"asyncpg", "aiosqlite", "asyncmy", "aiomysql"}


async def create_tables() -> None:
    """Create metadata tables using the appropriate SQLAlchemy engine."""

    if _needs_async_engine(_drivername):
        async_engine = create_async_engine(DATABASE_URL)
        try:
            async with async_engine.begin() as conn:
                await conn.run_sync(metadata.create_all)
        finally:
            await async_engine.dispose()
    else:
        connect_args = {"check_same_thread": False} if _backend == "sqlite" else {}

        def _run_sync() -> None:
            sync_engine = create_engine(_url.set(drivername=_backend), connect_args=connect_args)
            try:
                metadata.create_all(sync_engine)
            finally:
                sync_engine.dispose()

        await asyncio.to_thread(_run_sync)


database = databases.Database(DATABASE_URL)

documents = sqlalchemy.Table(
    "documents",
    metadata,
    sqlalchemy.Column("id", sqlalchemy.String, primary_key=True, default=lambda: str(uuid.uuid4())),
    sqlalchemy.Column("original_filename", sqlalchemy.String, nullable=False),
    sqlalchemy.Column("stored_filename", sqlalchemy.String, nullable=True),
    sqlalchemy.Column("status", sqlalchemy.String, default="Your document is processing", nullable=False),
    sqlalchemy.Column("percentage", sqlalchemy.Integer, default=0, nullable=False),
    sqlalchemy.Column("created_at", sqlalchemy.DateTime, default=sqlalchemy.func.now(), nullable=False),
    sqlalchemy.Column("updated_at", sqlalchemy.DateTime, default=sqlalchemy.func.now(), onupdate=sqlalchemy.func.now(), nullable=False),
)
