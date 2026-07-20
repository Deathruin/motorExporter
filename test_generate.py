# -*- coding: utf-8 -*-
from datetime import date
from pathlib import Path

from report_generator import Application, ReportData, Vulnerability, generate_report

data = ReportData(
    doc_number="TEST-001",
    version="Ver 1.0",
    date=date.today().isoformat(),
    client_name="浙江移动",
    applications=[
        Application(
            name="测试应用系统",
            vulnerabilities=[
                Vulnerability(
                    name="示例漏洞",
                    severity="低危",
                    risk_url="https://example.com/api",
                    risk_description="这是一个用于验证模板生成的示例风险描述。",
                    target_interface="POST /api/login",
                    fix_suggestions=["加强输入校验。", "启用参数化查询。"],
                )
            ],
        )
    ],
)

output = Path(__file__).parent / "output_test.docx"
generate_report(data, output, refresh_toc=False)
print(f"generated: {output}")
