from __future__ import annotations

import argparse
import threading
import webbrowser

import uvicorn

from src.config import load_config, resolve_ssl_files


def main() -> None:
    parser = argparse.ArgumentParser(description="Start toolmen-offic-agent local web server + /mcp")
    parser.add_argument("--no-browser", action="store_true", help="Do not open browser automatically")
    parser.add_argument("--host", type=str, default=None, help="Bind host override")
    parser.add_argument("--port", type=int, default=None, help="Bind port override")
    parser.add_argument("--https", action="store_true", help="Force HTTPS using office-addin-dev-certs or configured certs")
    parser.add_argument("--http", action="store_true", help="Force plain HTTP")
    args = parser.parse_args()

    cfg = load_config()
    if args.https:
        cfg.use_https = "true"
    elif args.http:
        cfg.use_https = "false"

    host = args.host or cfg.host or "127.0.0.1"
    port = args.port or cfg.port or 8765
    ssl_cert, ssl_key = resolve_ssl_files(cfg)
    scheme = "https" if (ssl_cert and ssl_key) else "http"
    display_host = "localhost" if (scheme == "https" and host == "127.0.0.1") else host
    url = f"{scheme}://{display_host}:{port}"
    print(f"toolmen-offic-agent Web UI: {url}")
    print(f"toolmen-offic-agent MCP:    {url}/mcp")
    if ssl_cert and ssl_key:
        print(f"Using TLS cert: {ssl_cert}")

    if not args.no_browser:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()

    uvicorn_kwargs: dict = {"host": host, "port": port, "log_level": "info"}
    if ssl_cert and ssl_key:
        uvicorn_kwargs["ssl_certfile"] = ssl_cert
        uvicorn_kwargs["ssl_keyfile"] = ssl_key

    uvicorn.run("src.server:app", **uvicorn_kwargs)


if __name__ == "__main__":
    main()
