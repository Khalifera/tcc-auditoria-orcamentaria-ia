"""Entrypoint Vercel Serverless para a aplicação FastAPI."""

from src.web.app import app

__all__ = ["app"]
