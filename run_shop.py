"""Open the local shop only once Uvicorn has bound its socket."""
import threading
import webbrowser

import faulthandler
import traceback
from pathlib import Path


def log(message):
    print(message, flush=True)
    with Path(__file__).with_name("shop-startup.log").open("a", encoding="utf-8") as stream:
        print(message, file=stream)


def open_when_ready(server):
    for _ in range(300):
        if server.started:
            faulthandler.cancel_dump_traceback_later()
            log("Shop ready at http://127.0.0.1:8000/")
            webbrowser.open("http://127.0.0.1:8000/")
            return
        threading.Event().wait(0.1)
    log("Server still starting after 30 seconds. Check the console for errors.")


if __name__ == "__main__":
    with Path(__file__).with_name("shop-startup.log").open("a", encoding="utf-8") as diagnostics:
        try:
            log("Starting the shop on port 8000...")
            import uvicorn
            import app
            server = uvicorn.Server(uvicorn.Config(app.app, host="127.0.0.1", port=8000))
            faulthandler.dump_traceback_later(25, file=diagnostics)
            threading.Thread(target=open_when_ready, args=(server,), daemon=True).start()
            server.run()
        except BaseException:
            traceback.print_exc(file=diagnostics)
            raise
        finally:
            faulthandler.cancel_dump_traceback_later()
