import unittest
from types import SimpleNamespace
from unittest.mock import AsyncMock, MagicMock, patch

import httpx
from fastapi import HTTPException
import server


class ProviderDiscoveryTests(unittest.IsolatedAsyncioTestCase):
    async def test_deepseek_live_preserves_capabilities(self):
        response = MagicMock()
        response.json.return_value = {"data": [
            {"id": "deepseek-flash", "name": "Flash", "input_modalities": ["text", "image"]},
            {"id": "deepseek-v4-pro", "input_modalities": ["text"]},
        ]}
        client = AsyncMock()
        client.get.return_value = response
        context = MagicMock()
        context.__aenter__ = AsyncMock(return_value=client)
        context.__aexit__ = AsyncMock(return_value=False)
        request = SimpleNamespace(headers={"X-DeepSeek-Key": "test-key"})
        with patch.object(server, "make_async_client", return_value=context):
            result = await server.list_provider_models(request, "deepseek")
        self.assertEqual(result["source"], "live")
        self.assertEqual(result["models"][0]["input_modalities"], ["text", "image"])
        self.assertEqual(result["models"][1]["input_modalities"], ["text"])
        self.assertEqual(client.get.call_args.kwargs["headers"]["Authorization"], "Bearer test-key")

    async def test_rejected_key_is_not_reported_as_live(self):
        response = httpx.Response(401, request=httpx.Request("GET", "https://api.deepseek.com/models"))
        client = AsyncMock()
        client.get.return_value = response
        context = MagicMock()
        context.__aenter__ = AsyncMock(return_value=client)
        context.__aexit__ = AsyncMock(return_value=False)
        request = SimpleNamespace(headers={"X-DeepSeek-Key": "test-key"})
        with patch.object(server, "make_async_client", return_value=context):
            result = await server.list_provider_models(request, "deepseek")
        self.assertEqual(result["source"], "fallback")
        self.assertIn("401", result["warning"])
        self.assertNotIn("test-key", result["warning"])

    async def test_scan_rejects_text_only_pro_before_upload(self):
        request = SimpleNamespace(headers={
            "X-AI-Provider": "deepseek", "X-AI-Model": "deepseek-v4-pro",
            "X-DeepSeek-Key": "test-key",
        })
        with self.assertRaises(HTTPException) as error:
            await server.assistant_scan(request, [], "Read")
        self.assertEqual(error.exception.status_code, 422)
        self.assertIn("Flash", error.exception.detail)


if __name__ == "__main__":
    unittest.main()
