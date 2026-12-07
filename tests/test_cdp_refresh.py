from __future__ import annotations

import asyncio
import base64
import json
import time

import pytest

from m365_copilot_openai_proxy import cli
from m365_copilot_openai_proxy.cli import _CDP_EVALUATE_TIMEOUT_SECONDS, _cdp_evaluate


def make_jwt(exp: int, aud: str = "https://substrate.office.com/sydney") -> str:
    def encode(data: dict) -> str:
        raw = json.dumps(data, separators=(",", ":")).encode("utf-8")
        return base64.urlsafe_b64encode(raw).decode("ascii").rstrip("=")

    return f"{encode({'alg': 'none'})}.{encode({'aud': aud, 'exp': exp, 'oid': 'oid', 'tid': 'tid'})}.sig"


class FakeCDPWebSocket:
    """Scripted CDP frame source; once the queue is empty it stalls forever."""

    def __init__(self, frames: list[dict]) -> None:
        self.sent: list[dict] = []
        self._frames = list(frames)

    async def __aenter__(self) -> "FakeCDPWebSocket":
        return self

    async def __aexit__(self, *exc: object) -> bool:
        return False

    async def send(self, payload: str) -> None:
        self.sent.append(json.loads(payload))

    async def recv(self) -> str:
        if not self._frames:
            await asyncio.sleep(cli._CDP_EVALUATE_TIMEOUT_SECONDS + 5)
            raise AssertionError("recv should have been cancelled by the deadline")
        return json.dumps(self._frames.pop(0))


def evaluate_response(value: object) -> dict:
    return {"id": 1, "result": {"result": {"type": "array", "value": value}}}


def test_cdp_evaluate_timeout_constant() -> None:
    assert _CDP_EVALUATE_TIMEOUT_SECONDS == 10.0


def test_cdp_evaluate_sets_return_by_value_and_skips_unrelated_events() -> None:
    ws = FakeCDPWebSocket([
        {"method": "Network.webSocketCreated", "params": {"url": "https://example.com"}},
        {"id": 2, "result": {}},
        evaluate_response(["token-a"]),
    ])
    response = asyncio.run(_cdp_evaluate(ws, "1+1"))
    request = ws.sent[0]
    assert request["method"] == "Runtime.evaluate"
    assert request["params"]["expression"] == "1+1"
    assert request["params"]["returnByValue"] is True
    assert response["result"]["result"]["value"] == ["token-a"]


def test_cdp_evaluate_is_bounded(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(cli, "_CDP_EVALUATE_TIMEOUT_SECONDS", 0.2)
    started = time.monotonic()
    with pytest.raises(TimeoutError):
        asyncio.run(_cdp_evaluate(FakeCDPWebSocket([]), "1+1"))
    assert time.monotonic() - started < 5


def test_cdp_evaluate_treats_protocol_errors_as_failures() -> None:
    with pytest.raises(RuntimeError):
        asyncio.run(_cdp_evaluate(FakeCDPWebSocket([{"id": 1, "error": {"code": -32000, "message": "boom"}}]), "1+1"))
    with pytest.raises(RuntimeError):
        asyncio.run(_cdp_evaluate(FakeCDPWebSocket([{"id": 1, "result": {"exceptionDetails": {"text": "boom"}}}]), "1+1"))


def test_extract_token_ignores_events_before_response(monkeypatch: pytest.MonkeyPatch) -> None:
    token = make_jwt(int(time.time()) + 3600)
    ws = FakeCDPWebSocket([
        {"method": "Network.webSocketCreated", "params": {"url": "wss://substrate.office.com"}},
        evaluate_response([token]),
    ])

    class FakeTabsClient:
        def __init__(self, **kwargs) -> None:
            pass

        async def __aenter__(self) -> "FakeTabsClient":
            return self

        async def __aexit__(self, *exc: object) -> bool:
            return False

        async def get(self, url: str) -> object:
            class Response:
                @staticmethod
                def json() -> list[dict]:
                    return [{
                        "type": "page",
                        "url": "https://m365.cloud.microsoft/chat",
                        "webSocketDebuggerUrl": "ws://fake",
                    }]

            return Response()

    monkeypatch.setattr(cli.httpx, "AsyncClient", FakeTabsClient)
    monkeypatch.setattr(cli.websockets, "connect", lambda url, **kwargs: ws)

    assert asyncio.run(cli._cdp_extract_token(9222, allow_nudge=False)) == token


def test_extract_token_times_out_instead_of_hanging(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(cli, "_CDP_EVALUATE_TIMEOUT_SECONDS", 0.2)
    ws = FakeCDPWebSocket([{"method": "Page.loadEventFired", "params": {}}])

    class FakeTabsClient:
        def __init__(self, **kwargs) -> None:
            pass

        async def __aenter__(self) -> "FakeTabsClient":
            return self

        async def __aexit__(self, *exc: object) -> bool:
            return False

        async def get(self, url: str) -> object:
            class Response:
                @staticmethod
                def json() -> list[dict]:
                    return [{
                        "type": "page",
                        "url": "https://m365.cloud.microsoft/chat",
                        "webSocketDebuggerUrl": "ws://fake",
                    }]

            return Response()

    monkeypatch.setattr(cli.httpx, "AsyncClient", FakeTabsClient)
    monkeypatch.setattr(cli.websockets, "connect", lambda url, **kwargs: ws)

    started = time.monotonic()
    assert asyncio.run(cli._cdp_extract_token(9222, allow_nudge=False)) is None
    assert time.monotonic() - started < 5
