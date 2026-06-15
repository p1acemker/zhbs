#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""统一 LLM 客户端，支持 OpenAI 兼容 API"""

import time
import requests
from typing import List, Dict


class LLMClient:
    """OpenAI 兼容 API 客户端"""

    def __init__(self, base_url: str, api_key: str = "sk-xxx", model: str = "qwen3",
                 max_tokens: int = 2048, temperature: float = 0.1,
                 max_retries: int = 2, timeout: int = 120):
        self.base_url = base_url.rstrip('/')
        self.api_key = api_key
        self.model = model
        self.max_tokens = max_tokens
        self.temperature = temperature
        self.max_retries = max_retries
        self.timeout = timeout

    def chat(self, messages: List[Dict], temperature: float = None,
             max_tokens: int = None) -> str:
        """发送聊天请求，自动重试"""
        url = f"{self.base_url}/chat/completions"
        headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {self.api_key}"
        }
        payload = {
            "model": self.model,
            "messages": messages,
            "max_tokens": max_tokens or self.max_tokens,
            "temperature": temperature or self.temperature,
            "stream": False
        }

        last_error = None
        for attempt in range(self.max_retries + 1):
            try:
                response = requests.post(url, headers=headers, json=payload, timeout=self.timeout)
                response.raise_for_status()
                result = response.json()
                if "choices" in result and result["choices"]:
                    msg = result["choices"][0]["message"]
                    content = (msg.get("content")
                               or msg.get("reasoning")
                               or msg.get("reasoning_content", ""))
                    if content:
                        return content
                raise Exception(f"无法解析模型返回: {result}")
            except Exception as e:
                last_error = e
                if attempt < self.max_retries:
                    wait = (attempt + 1) * 2
                    time.sleep(wait)

        raise Exception(f"API 调用失败（已重试 {self.max_retries} 次）: {last_error}")

    @classmethod
    def from_config(cls, config: dict) -> "LLMClient":
        """从配置字典创建客户端"""
        return cls(
            base_url=config["base_url"],
            api_key=config.get("api_key", "sk-xxx"),
            model=config["model"],
            max_tokens=config.get("max_tokens", 2048),
            temperature=config.get("temperature", 0.1),
            max_retries=config.get("max_retries", 2),
        )
