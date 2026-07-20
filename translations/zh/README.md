[English](../../README.md) · [Русский](../ru/README.md) · [中文](README.md)

# VK Sender

一个实用的 VK 外联工具集，用于收集公开社区联系人并准备经过审核的个性化消息。

## 工作流程

1. `collect_admins.py` 将可用的社区联系人收集到 Excel。
2. 操作者人工审核并选择收件人。
3. `message.txt` 使用 `{name}`、`{region}`、`{user_id}` 和 `{vk_url}` 占位符定义模板。
4. `send.py --dry-run` 在不发送的情况下预览全部消息。
5. `send.py --send` 要求明确确认，并记录发送结果以防止重复发送。

## 安全措施

- 推荐默认使用 dry-run
- 发送前必须明确确认
- 通过本地日志避免重复发送
- 可按收件人跳过
- API 请求节流和清晰的错误处理

请仅将本工具用于合法、适当且尊重同意的沟通，并遵守 VK 规则和适用法律。

## 安装

```bash
pip install -r requirements.txt
cp .env.example .env
python send.py --dry-run
```

在 `.env` 中设置 `VK_TOKEN`。请勿提交或分享该令牌。

## 主要文件

- `collect_admins.py` — 收集联系人
- `send.py` — 预览与发送流程
- `message.txt` — 消息模板
- Excel 文件 — 由操作者维护的源数据和收件人数据
