"""Entrypoint raiz da aplicação FastAPI para deploy nativo no Vercel e uso local."""

from src.web.app import app

__all__ = ["app"]
