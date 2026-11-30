"""OpenAI-compatible HTTPS client for structural reviews."""

from dataclasses import dataclass
import http.client
import json
import logging
import os
from pathlib import Path
import re
import ssl
import sys
from urllib.parse import urlsplit


_CHAT = "/v1/chat/completions"
_MAX_RESPONSE = 2 * 1024 * 1024
_FENCE = re.compile(r"\s*\x60{3}(?:json)?[ \t]*\r?\n(.*?)\r?\n\x60{3}\s*", re.I | re.S)
_THINKING = re.compile(r"<think>.*?</think>", re.I | re.S)
_ENV_NAME = "pcf-llm.env"
_WINDOWS_ENV = Path(r"C:\.env") if os.name == "nt" else None
_QUOTED_VALUE = re.compile(r"""(?:"([^"]*)"|'([^']*)')\s*(?:#.*)?""")
_TRUSTSTORE_WHEEL = Path(__file__).with_name("_vendor") / "truststore-0.10.5-py3-none-any.whl"
_HD_GATEWAY = "api.model.hd-aic.com"
_CERT_E_UNTRUSTEDROOT = 0x800B0109
_LOG = logging.getLogger(__name__)


class GatewayError(RuntimeError):
    pass


def _read_settings(path: Path) -> dict[str, str] | None:
    try:
        lines = path.read_text(encoding="utf-8-sig").splitlines()
    except FileNotFoundError:
        return None
    except (OSError, UnicodeError):
        raise GatewayError(f"Could not read {path}. Save it as UTF-8.") from None

    settings = {}
    for line in lines:
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        name, separator, value = line.partition("=")
        name, value = name.strip(), value.strip()
        if not separator or not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", name):
            continue
        if value.startswith(('"', "'")):
            quoted = _QUOTED_VALUE.fullmatch(value)
            if quoted is None:
                continue
            value = quoted[1] if quoted[1] is not None else quoted[2]
        else:
            value = re.split(r"(?:^|\s+)#", value, maxsplit=1)[0].strip()
        settings[name] = value
    return settings


def _file_settings() -> list[dict[str, str]]:
    project = Path(__file__).resolve().parents[1]
    paths = dict.fromkeys((project / _ENV_NAME, Path.cwd() / _ENV_NAME))
    return [settings for path in paths if (settings := _read_settings(path)) is not None]


def _message_text(content: str | list) -> str:
    if isinstance(content, list):
        content = "".join(
            block["text"] for block in content
            if isinstance(block, dict) and block.get("type") == "text" and isinstance(block.get("text"), str)
        )
    if not isinstance(content, str):
        raise GatewayError("LLM response has no message content.")
    return content


def completion_json(content: str | list) -> dict:
    content = _message_text(content)
    try:
        data = json.loads(content)
    except ValueError:
        visible = _THINKING.sub("", content)
        fence = _FENCE.search(visible)
        try:
            if not fence:
                raise ValueError
            data = json.loads(fence[1])
        except ValueError:
            first = visible.find("{")
            if first < 0:
                raise GatewayError("LLM message is not valid JSON.") from None
            try:
                data, _ = json.JSONDecoder().raw_decode(visible, first)
            except ValueError:
                raise GatewayError("LLM message is not valid JSON.") from None
    if not isinstance(data, dict):
        raise GatewayError("LLM message must be a JSON object.")
    return data


def _tls_context(verify: str, ca_file: str) -> ssl.SSLContext:
    if verify == "0":
        context = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
        context.check_hostname = False
        context.verify_mode = ssl.CERT_NONE
        return context
    if not ca_file and sys.platform == "win32":
        bundled = str(_TRUSTSTORE_WHEEL)
        if _TRUSTSTORE_WHEEL.is_file() and bundled not in sys.path:
            sys.path.insert(0, bundled)
        try:
            import truststore
        except ModuleNotFoundError as exc:
            if exc.name != "truststore":
                raise
            raise GatewayError("Windows TLS verification requires truststore. Re-extract the full PCF Parser ZIP.") from None
        return truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)

    context = ssl.create_default_context()
    if ca_file:
        context.load_verify_locations(cafile=ca_file)
    return context


@dataclass(repr=False)
class GatewayClient:
    host: str
    port: int
    model: str
    key: str
    context: ssl.SSLContext
    timeout: float = 120
    retry_untrusted_root: bool = False

    @classmethod
    def from_env(cls) -> "GatewayClient":
        windows_path = None
        windows_settings = None
        if _WINDOWS_ENV is not None:
            for name in (".env", "env", ".env.txt", "env.txt"):
                candidate = _WINDOWS_ENV.with_name(name)
                if candidate.is_dir():
                    continue
                windows_settings = _read_settings(candidate)
                if windows_settings is not None:
                    windows_path = candidate
                    break
        file_settings = None

        def setting(*names: str) -> str:
            nonlocal file_settings
            if windows_settings is not None:
                return next((windows_settings[name] for name in names if windows_settings.get(name)), "")
            for name in names:
                value = os.environ.get(name, "").strip()
                if value:
                    return value
            if file_settings is None:
                file_settings = _file_settings()
            return next((settings[name] for settings in file_settings for name in names if settings.get(name)), "")

        raw = setting("PCF_LLM_URL", "MAILSEARCH_GATEWAY_URL")
        key = setting("PCF_LLM_API_KEY", "MAILSEARCH_GATEWAY_API_KEY")
        models = setting("PCF_LLM_MODEL", "MAILSEARCH_GATEWAY_REWRITE_MODEL", "MAILSEARCH_GATEWAY_ANSWER_MODELS")
        model = next((name.strip() for name in models.split(",") if name.strip()), "")
        if not raw or not key or not model:
            if windows_path is not None and windows_settings is not None:
                required = {"PCF_LLM_URL": raw, "PCF_LLM_API_KEY": key, "PCF_LLM_MODEL": model}
                missing = ", ".join(name for name, value in required.items() if not value)
                raise GatewayError(f"C:\\{windows_path.name} is missing a value for {missing}.")
            if _WINDOWS_ENV is not None:
                raise GatewayError(r"No gateway configuration file found at C:\.env, C:\env, C:\.env.txt or C:\env.txt. "
                                   r"Save the settings to C:\env or to pcf-llm.env next to run-pcf.cmd.")
            raise GatewayError("Set PCF_LLM_URL, PCF_LLM_API_KEY, and PCF_LLM_MODEL in the environment or pcf-llm.env. "
                               "MAILSEARCH_GATEWAY equivalents are also supported.")
        if any(ord(char) <= 32 or ord(char) >= 127 for char in raw):
            raise GatewayError("The gateway URL must be an HTTPS origin.")
        try:
            endpoint = urlsplit(raw)
            port = endpoint.port
        except ValueError:
            raise GatewayError("The gateway URL or port is invalid.") from None
        if (endpoint.scheme != "https" or not endpoint.hostname or "@" in endpoint.netloc
                or "?" in raw or "#" in raw or port == 0
                or endpoint.path not in {"", "/", "/v1", "/v1/", _CHAT, _CHAT + "/"}):
            raise GatewayError("The gateway URL must be an HTTPS origin or /v1/chat/completions endpoint.")
        if "\n" in key or "\r" in key:
            raise GatewayError("The gateway API key contains a line break.")
        verify = setting("PCF_LLM_TLS_VERIFY", "MAILSEARCH_GATEWAY_TLS_VERIFY") or "1"
        ca_file = setting("PCF_LLM_CA_FILE", "MAILSEARCH_GATEWAY_CA_FILE")
        if verify not in {"0", "1"} or (verify == "0" and ca_file):
            raise GatewayError("Set TLS verification to 0 or 1. A CA file requires TLS verification.")
        try:
            context = _tls_context(verify, ca_file)
        except OSError:
            raise GatewayError(
                "Could not load the gateway TLS configuration. "
                "Check that PCF_LLM_CA_FILE points to a readable PEM CA bundle."
            ) from None
        retry_untrusted_root = (
            sys.platform == "win32" and windows_settings is not None and endpoint.hostname == _HD_GATEWAY
            and (port or 443) == 443 and verify == "1" and not ca_file
        )
        return cls(endpoint.hostname, port or 443, model, key, context, retry_untrusted_root=retry_untrusted_root)

    def _request(self, body: bytes, context: ssl.SSLContext) -> bytes:
        connection = http.client.HTTPSConnection(self.host, self.port, timeout=self.timeout, context=context)
        try:
            connection.request("POST", _CHAT, body=body, headers={
                "Authorization": f"Bearer {self.key}", "Content-Type": "application/json", "Accept": "application/json",
            })
            response = connection.getresponse()
            if response.status != 200:
                raise GatewayError(f"LLM gateway returned HTTP {response.status}.")
            return response.read(_MAX_RESPONSE + 1)
        finally:
            connection.close()

    def _completion(self, instructions: str, prompt: str) -> tuple[str | list, str | None]:
        token_field = "max_completion_tokens" if self.host == "api.openai.com" else "max_tokens"
        body = json.dumps({
            "model": self.model,
            "messages": [{"role": "system", "content": instructions}, {"role": "user", "content": prompt}],
            "temperature": 0,
            token_field: 8192 if self.model.startswith("deepseek-") else 4096,
            "stream": False,
        }, ensure_ascii=False).encode("utf-8")
        retry_context = None
        try:
            try:
                payload = self._request(body, self.context)
            except ssl.SSLCertVerificationError as exc:
                code = getattr(exc, "verify_code", None)
                if (not self.retry_untrusted_root or not isinstance(code, int)
                        or (code & 0xFFFFFFFF) != _CERT_E_UNTRUSTEDROOT):
                    raise
                _LOG.warning("Retrying HTTPS to %s with certificate verification disabled after CERT_E_UNTRUSTEDROOT.",
                             self.host)
                retry_context = _tls_context("0", "")
                payload = self._request(body, retry_context)
        except ssl.SSLCertVerificationError as exc:
            reason = getattr(exc, "verify_message", None) or "certificate validation failed"
            raise GatewayError(
                f"TLS certificate verification failed for {self.host}: {reason}. "
                "Check the gateway certificate and its trust chain. For a company CA, set "
                "PCF_LLM_CA_FILE in your gateway configuration to the approved PEM CA bundle, "
                "or use your OS trusted certificate store."
            ) from None
        except TimeoutError:
            raise GatewayError(f"LLM gateway timed out after {self.timeout:g} seconds.") from None
        except (OSError, http.client.HTTPException, ValueError) as exc:
            raise GatewayError(f"LLM gateway request failed ({type(exc).__name__}).") from None
        if len(payload) > _MAX_RESPONSE:
            raise GatewayError("LLM response exceeded the size limit.")
        try:
            choice = json.loads(payload)["choices"][0]
            content = choice["message"]["content"]
            finish_reason = choice.get("finish_reason")
        except (AttributeError, ValueError, KeyError, IndexError, TypeError):
            raise GatewayError("LLM gateway response does not contain choices[0].message.content.") from None
        if retry_context is not None:
            self.context = retry_context
            self.retry_untrusted_root = False
        return content, finish_reason

    def complete(self, instructions: str, prompt: str) -> dict:
        content, _ = self._completion(instructions, prompt)
        try:
            return completion_json(content)
        except GatewayError:
            instructions += "\nReturn ONLY a valid JSON object with no extra text."

        content, finish_reason = self._completion(instructions, prompt)
        try:
            return completion_json(content)
        except GatewayError as exc:
            message = str(exc)
            if finish_reason == "length":
                message = "LLM response reached the token limit before producing valid JSON."
            preview = " ".join(_message_text(content).splitlines())[:120] if isinstance(content, (str, list)) else ""
            raise GatewayError(f"{message} Response preview: {preview}") from None
