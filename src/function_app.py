"""Azure Functions entry points.

POST /api/employee/ask        {"question": "...", "allowedDocumentIds": ["..."] (optional)}
POST /api/management/check    {"title": "...", "type": "Policy|Procedure", "department": "...", "description": "..."}
POST /api/procedure/ask       {"question": "...", "equipment": "..." (optional)}  - Procedure Steps list
POST /api/process             re-process SharePoint documents now (also runs nightly)
GET  /api/setup/check         plain-language readiness report; creates the AI-Processed library on first run
Timer every 5 minutes         when every check passes, saves address + key in the site's configuration list
                              (rows apiBaseUrl, functionKey, ..., azureSetup {"stage": "done"} last)
All HTTP routes need a function key (x-functions-key header). Keep the key on a server, never in browser code.
"""
import json
import logging

import azure.functions as func

from bots import BadRequest, employee_ask, management_check
from procedure_bot import procedure_ask
from core import HttpError
from setup_check import PERMISSION_HINT, setup_check
from setup_save import save_settings
from processing import process_all

app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)

HEADERS = {"X-Content-Type-Options": "nosniff", "Cache-Control": "no-store", "Referrer-Policy": "no-referrer"}


def _reply(obj, status=200):
    return func.HttpResponse(json.dumps(obj, ensure_ascii=False), status_code=status,
                             mimetype="application/json", headers=HEADERS)


def _handle(req, handler):
    try:
        if len(req.get_body()) > 20_000:
            raise BadRequest("Request too large")
        try:
            body = req.get_json()
        except ValueError:
            raise BadRequest("Body must be JSON") from None
        return _reply(handler(body))
    except BadRequest as e:
        return _reply({"error": str(e)}, 400)
    except Exception:
        logging.exception("request failed")
        return _reply({"error": "Something went wrong. Please try again later."}, 500)


@app.route(route="employee/ask", methods=["POST"])
def employee_ai(req: func.HttpRequest) -> func.HttpResponse:
    return _handle(req, employee_ask)


@app.route(route="management/check", methods=["POST"])
def management_ai(req: func.HttpRequest) -> func.HttpResponse:
    return _handle(req, management_check)


@app.route(route="procedure/ask", methods=["POST"])
def procedure_ai(req: func.HttpRequest) -> func.HttpResponse:
    return _handle(req, procedure_ask)


@app.route(route="process", methods=["POST"])
def process_now(req: func.HttpRequest) -> func.HttpResponse:
    try:
        return _reply({"report": process_all()})
    except Exception:
        logging.exception("processing failed")
        return _reply({"error": "Processing failed; see logs."}, 500)


@app.route(route="setup/check", methods=["GET"])
def setup_check_route(req: func.HttpRequest) -> func.HttpResponse:
    try:
        return _reply(setup_check())
    except Exception:
        logging.exception("setup check failed")
        return _reply({"error": "Setup check failed; see logs."}, 500)


# NIGHTLY_SCHEDULE app setting (NCRONTAB, UTC), e.g. "0 30 20 * * *" = 02:00 IST
@app.timer_trigger(schedule="%NIGHTLY_SCHEDULE%", arg_name="timer")
def nightly_process(timer: func.TimerRequest) -> None:
    logging.info("nightly processing: %s", process_all())


# Every 5 minutes: once all checks pass, save the connection details in the site's configuration list.
# Does nothing when they are already saved for this version and key.
@app.timer_trigger(schedule="0 */5 * * * *", arg_name="timer", run_on_startup=True)
def save_setup(timer: func.TimerRequest) -> None:
    try:
        result = save_settings()
        logging.info("save setup: %s", result["reason"])
        for c in result["checks"]:
            if not c["ok"]:
                logging.warning("setup check failed: %s: %s", c["name"], c["detail"])
    except HttpError as e:
        if e.code in (401, 403):
            logging.warning("save setup: %s", PERMISSION_HINT)
        else:
            logging.exception("save setup failed")
    except Exception:
        logging.exception("save setup failed")
