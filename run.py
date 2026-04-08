#!/usr/bin/env python3
import os

import uvicorn


if __name__ == "__main__":
    uvicorn.run(
        "app:app",
        host="0.0.0.0",
        port=int(os.environ.get("PORT", 18080)),
        reload=False,
    )
