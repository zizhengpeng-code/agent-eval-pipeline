# -*- coding: utf-8 -*-
"""
expert_forge：面向非代码专业办公与财务岗位（Cowork / Finance / Office）的
Agent 任务对抗验题、过程遥测、脱敏失败回流、自动分桶与 Harbor/DPO 导出引擎。

架构定位：
- 对齐 MiniMax-M4（arXiv:2612.11484）Section 6：Harbor 三元组、MSynth 双通道（含 Failure-Card 靶向回流与 Workspace Snapshot Replay）与 Mill 四阶段验题；
- 与编码轨仓库 RepoForge 形成双轨互补：共享规则单源真值、机械对抗门禁、分桶、快照复现与 Harbor/DPO 生态协议。
"""

__version__ = "0.3.0"
