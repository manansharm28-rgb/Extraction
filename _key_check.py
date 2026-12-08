it """Temporary diagnostic script to verify .env API keys are valid. Safe to delete."""
import os
import ssl
import httpx
from dotenv import load_dotenv

os.environ["PYTHONHTTPSVERIFY"] = "0"
ssl._create_default_https_context = ssl._create_unverified_context

load_dotenv()

llama_key = os.environ.get("LLAMA_CLOUD_API_KEY", "")
azure_key = os.environ.get("AZURE_OPENAI_GPT_KEY", "")
azure_endpoint = os.environ.get("AZURE_OPENAI_GPT_ENDPOINT", "")
azure_deployment = os.environ.get("AZURE_OPENAI_GPT_DEPLOYMENT", "")
azure_version = os.environ.get("AZURE_OPENAI_GPT_VERSION", "")

print("=== LlamaCloud ===")
if not llama_key:
    print("FAIL: LLAMA_CLOUD_API_KEY is missing/empty")
else:
    try:
        from llama_cloud import LlamaCloud
        client = LlamaCloud(api_key=llama_key, http_client=httpx.Client(verify=False))
        client.files.list()
        print("OK: LlamaCloud key is valid")
    except Exception as e:
        print(f"FAIL: LlamaCloud key rejected -> {type(e).__name__}: {e}")

print("\n=== Azure OpenAI ===")
if not all([azure_key, azure_endpoint, azure_deployment, azure_version]):
    print("FAIL: one or more Azure OpenAI env vars are missing/empty")
else:
    try:
        from openai import AzureOpenAI
        client = AzureOpenAI(
            azure_endpoint=azure_endpoint,
            api_key=azure_key,
            api_version=azure_version,
            http_client=httpx.Client(verify=False),
        )
        resp = client.chat.completions.create(
            model=azure_deployment,
            messages=[{"role": "user", "content": "ping"}],
            max_tokens=5,
        )
        print(f"OK: Azure OpenAI key/deployment valid -> reply: {resp.choices[0].message.content!r}")
    except Exception as e:
        print(f"FAIL: Azure OpenAI key/deployment rejected -> {type(e).__name__}: {e}")
