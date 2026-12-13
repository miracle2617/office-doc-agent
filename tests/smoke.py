import asyncio, threading, functools, http.server, socketserver, json, os, sys
from playwright.async_api import async_playwright

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PORT = 8799

def serve():
    handler = functools.partial(http.server.SimpleHTTPRequestHandler, directory=ROOT)
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.TCPServer(("127.0.0.1", PORT), handler)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd

async def main():
    httpd = serve()
    logs, errors, requests_seen = [], [], []
    async with async_playwright() as p:
        browser = await p.chromium.launch()
        ctx = await browser.new_context(viewport={"width": 1440, "height": 900})
        page = await ctx.new_page()
        page.on("console", lambda m: logs.append((m.type, m.text)))
        page.on("pageerror", lambda e: errors.append(str(e)))
        page.on("request", lambda r: requests_seen.append(r.url))
        await page.goto(f"http://127.0.0.1:{PORT}/index.html", wait_until="load")
        await page.wait_for_timeout(1500)
        await page.screenshot(path=f"{ROOT}/tests/out/home-desktop.png", full_page=True)
        # mobile
        m = await browser.new_context(viewport={"width": 390, "height": 844}, device_scale_factor=2)
        mp = await m.new_page()
        mp.on("pageerror", lambda e: errors.append("mobile:" + str(e)))
        await mp.goto(f"http://127.0.0.1:{PORT}/index.html", wait_until="load")
        await mp.wait_for_timeout(1200)
        await mp.screenshot(path=f"{ROOT}/tests/out/home-mobile.png", full_page=True)
        # external requests?
        ext = [u for u in requests_seen if not u.startswith(f"http://127.0.0.1:{PORT}")]
        print(json.dumps({
            "console": logs,
            "pageerrors": errors,
            "external_requests": ext,
            "request_count": len(requests_seen)
        }, ensure_ascii=False, indent=1))
        await browser.close()
    httpd.shutdown()

asyncio.run(main())
