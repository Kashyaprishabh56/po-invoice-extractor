#!/usr/bin/env python
"""Start the PO Invoice Extractor backend server"""
import uvicorn

if __name__ == "__main__":
    uvicorn.run("backend.main:app", host="0.0.0.0", port=8000, reload=True)