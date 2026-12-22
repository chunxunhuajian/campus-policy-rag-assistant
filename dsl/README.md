# Dify 应用导出包（DSL）

`campus-policy-rag-assistant.zip` 是从 Dify **1.21.0**（本地部署）导出的应用包。

> Dify 1.21 的导出格式是 **zip 压缩包**（`format: dify.app`，`format_version: 2`），不是单个 `.yml` 文件。
> 解压后包含 `manifest.yaml` 和 `app.yaml` 两个文件，其中 `app.yaml` 是应用配置本体（提示词、模型参数、知识库检索设置等）。

## 包内包含什么

- 应用基本信息（名称、图标、简介）
- 模型配置：`qwen4-max`（langgenius/tongyi）
- 提示词（v2 版本）、开场白
- 知识库检索设置：混合检索（向量 0.7 / 关键词 0.3）、Rerank `gte-rerank-v2`、TopK 6、Score 阈值关闭
- 知识库关联（仅记录数据集 ID，**不含知识库文档内容**）

## 怎么导入

在 Dify 工作室首页 →「创建应用」/「导入 DSL 文件」→ 选择该 zip 文件即可。

> 导入后知识库关联会失效（因为数据集 ID 属于原实例），需要自己重新上传文档并关联知识库。

## 说明

- 包内**不含** API Key、密钥或任何账号凭证；模型和 Embedding 使用的 provider key 需要在目标 Dify 中自行配置。
- 知识库原文（学生手册拆分版 md）不随仓库提供，可按 `docs/` 里的清洗规范与 `eval/scripts/build_v2_docs.py` 自行准备。