"""
菲律宾 CIC 最终上报 Excel 校验 - 本地上传页面。

#本地启动
cd "/Users/aliewang/自动化脚本 - Gaia/gaia"
launchctl remove phl-final_report_excel_validation
launchctl submit -l phl-final_report_excel_validation -- "$PWD/.venv/bin/python" "$PWD/test_case/biz_compliance/phl/final_report_excel_validation/phl_final_report_excel_web.py" --host 0.0.0.0 --port 5010
"""
from __future__ import annotations

import argparse
import html
import sys
import uuid
from pathlib import Path

from flask import Flask, Response, abort, redirect, render_template_string, request, send_file, url_for
from werkzeug.exceptions import BadRequest, RequestEntityTooLarge
from werkzeug.utils import secure_filename

PROJECT_ROOT = Path(__file__).resolve().parents[4]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

try:
    from test_case.biz_compliance.phl.final_report_excel_validation.phl_final_report_check_config import FinalReportCheckConfig
    from test_case.biz_compliance.phl.final_report_excel_validation.phl_final_report_check_module6_output import build_result_payload
    from test_case.biz_compliance.phl.final_report_excel_validation.phl_final_report_check_main import run_final_report_check
except ImportError:
    from phl_final_report_check_config import FinalReportCheckConfig
    from phl_final_report_check_module6_output import build_result_payload
    from phl_final_report_check_main import run_final_report_check


WORK_DIR = Path("/tmp/phl_final_report_excel_web")
UPLOAD_DIR = WORK_DIR / "uploads"
RESULT_DIR = WORK_DIR / "results"
ALLOWED_SUFFIXES = {".xlsx", ".xlsm"}

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 1024 * 1024 * 1024
app.config["MAX_FORM_MEMORY_SIZE"] = 1024 * 1024 * 1024


PAGE_TEMPLATE = """
<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>菲律宾 CIC 上报 Excel 校验</title>
  <style>
    :root {
      color-scheme: light;
      --bg: #f5f7fb;
      --panel: #ffffff;
      --line: #d9e0ea;
      --text: #172033;
      --muted: #667085;
      --accent: #0f766e;
      --danger: #b42318;
      --ok: #067647;
      --warn-bg: #fff7ed;
      --warn-line: #fed7aa;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      background: var(--bg);
      color: var(--text);
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      font-size: 14px;
    }
    main {
      width: min(1180px, calc(100vw - 32px));
      margin: 28px auto 48px;
    }
    h1 {
      margin: 0 0 6px;
      font-size: 24px;
      font-weight: 700;
      letter-spacing: 0;
    }
    .subtle {
      color: var(--muted);
      margin: 0 0 22px;
      line-height: 1.5;
    }
    .panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 18px;
      margin-bottom: 18px;
    }
    form {
      display: grid;
      grid-template-columns: minmax(260px, 1fr) 160px;
      gap: 12px;
      align-items: end;
    }
    label {
      display: block;
      margin-bottom: 7px;
      color: #344054;
      font-weight: 600;
    }
    input[type="file"], input[type="text"] {
      width: 100%;
      min-height: 40px;
      border: 1px solid #cbd5e1;
      border-radius: 6px;
      background: #fff;
      padding: 8px 10px;
      color: var(--text);
    }
    button, .button {
      display: inline-flex;
      justify-content: center;
      align-items: center;
      min-height: 40px;
      border: 1px solid var(--accent);
      border-radius: 6px;
      background: var(--accent);
      color: #fff;
      padding: 8px 14px;
      font-weight: 700;
      text-decoration: none;
      cursor: pointer;
    }
    button:hover, .button:hover { background: #115e59; }
    .secondary {
      background: #fff;
      color: var(--accent);
    }
    .secondary:hover { background: #f0fdfa; }
    .stats {
      display: grid;
      grid-template-columns: repeat(6, minmax(120px, 1fr));
      gap: 10px;
      margin-top: 10px;
    }
    .stat {
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 12px;
      background: #fbfdff;
    }
    .stat span {
      display: block;
      color: var(--muted);
      margin-bottom: 5px;
    }
    .stat strong {
      font-size: 20px;
      letter-spacing: 0;
    }
    .status-ok { color: var(--ok); }
    .status-fail { color: var(--danger); }
    table {
      width: 100%;
      border-collapse: collapse;
      margin-top: 12px;
      table-layout: fixed;
    }
    th, td {
      border-bottom: 1px solid var(--line);
      padding: 10px 8px;
      text-align: left;
      vertical-align: top;
      word-wrap: break-word;
    }
    th {
      color: #344054;
      font-size: 13px;
      background: #f8fafc;
    }
    .rule { width: 42%; }
    .count { width: 90px; }
    .message {
      border: 1px solid var(--warn-line);
      background: var(--warn-bg);
      border-radius: 8px;
      padding: 12px 14px;
      margin-bottom: 16px;
      color: #7c2d12;
    }
    .actions {
      display: flex;
      gap: 10px;
      flex-wrap: wrap;
      margin-top: 14px;
    }
    .submit-status {
      display: none;
      margin-top: 10px;
      color: var(--muted);
      line-height: 1.5;
    }
    .submit-status.active { display: block; }
    button[disabled] {
      cursor: wait;
      opacity: 0.75;
    }
    @media (max-width: 780px) {
      main { width: min(100vw - 20px, 1180px); margin-top: 18px; }
      form { grid-template-columns: 1fr; }
      .stats { grid-template-columns: repeat(2, minmax(0, 1fr)); }
      .rule { width: auto; }
      .count { width: auto; }
    }
  </style>
</head>
<body>
  <main>
    <h1>菲律宾 CIC 上报 Excel 校验</h1>
    <p class="subtle">上传最终导出的 Excel，系统会按 DATA sheet 中的 HD / ID / CI / FT 分段校验，并生成失败明细 CSV。</p>

    {% if error %}
      <div class="message">{{ error }}</div>
    {% endif %}

    <section class="panel">
      <form id="validate-form" action="{{ url_for('validate_upload') }}" method="post" enctype="multipart/form-data">
        <div>
          <label for="excel_file">Excel 文件</label>
          <input id="excel_file" name="excel_file" type="file" accept=".xlsx,.xlsm" required>
        </div>
        <button id="submit-button" type="submit">运行校验</button>
      </form>
      <p id="submit-status" class="submit-status">正在上传并校验，文件较大时可能需要 1-2 分钟，请不要重复点击或关闭页面。</p>
    </section>

    {% if result %}
      <section class="panel">
        <h2 class="{{ 'status-ok' if result.total_failures == 0 else 'status-fail' }}">
          {{ '校验通过' if result.total_failures == 0 else '校验发现异常' }}
        </h2>
        <p class="subtle">文件：{{ result.filename }}{% if result.report_date %}；上报日期：{{ result.report_date }}{% endif %}</p>
        <div class="stats">
          <div class="stat"><span>HD</span><strong>{{ result.hd }}</strong></div>
          <div class="stat"><span>ID</span><strong>{{ result.id }}</strong></div>
          <div class="stat"><span>CI</span><strong>{{ result.ci }}</strong></div>
          <div class="stat"><span>FT</span><strong>{{ result.ft }}</strong></div>
          <div class="stat"><span>失败总数</span><strong>{{ result.total_failures }}</strong></div>
          <div class="stat"><span>规则数</span><strong>{{ result.rule_count }}</strong></div>
        </div>
        <div class="actions">
          {% if result.csv_url %}
            <a class="button" href="{{ result.csv_url }}">下载失败明细 CSV</a>
          {% endif %}
          <a class="button secondary" href="{{ url_for('index') }}">重新上传</a>
        </div>
      </section>

      <section class="panel">
          <h2>用户 ID 校验汇总</h2>
          <div class="stats">
            <div class="stat"><span>ID 记录数</span><strong>{{ result.id_summary.count }}</strong></div>
            <div class="stat"><span>ID 报错总数</span><strong>{{ result.id_summary.failure_count }}</strong></div>
            <div class="stat"><span>报错用户数</span><strong>{{ result.id_summary.failed_subject_count }}</strong></div>
            <div class="stat"><span>Provider Subject No 唯一性错误</span><strong>{{ result.id_summary.provider_subject_unique_errors }}</strong></div>
          </div>
          {% if result.id_summary.rules %}
            <table>
              <thead><tr><th class="rule">ID 问题说明</th><th class="count">数量</th></tr></thead>
              <tbody>
                {% for item in result.id_summary.rules %}
                  <tr><td>{{ item.summary }}</td><td>{{ item.count }}</td></tr>
                {% endfor %}
              </tbody>
            </table>
          {% endif %}
          {% if result.id_summary.samples %}
            <table>
              <thead>
                <tr><th>行号</th><th>用户 Provider Subject No</th><th>字段</th><th>实际值</th><th>期望值</th><th>说明</th></tr>
              </thead>
              <tbody>
                {% for item in result.id_summary.samples %}
                  <tr>
                    <td>{{ item.row_number }}</td>
                    <td>{{ item.provider_subject_no }}</td>
                    <td>{{ item.field }}</td>
                    <td>{{ item.actual }}</td>
                    <td>{{ item.expected }}</td>
                    <td>{{ item.message }}</td>
                  </tr>
                {% endfor %}
              </tbody>
            </table>
          {% endif %}
      </section>

      <section class="panel">
          <h2>资产 CI 指标汇总</h2>
          <div class="stats">
            <div class="stat"><span>资产数量</span><strong>{{ result.ci_summary.asset_count }}</strong></div>
            <div class="stat"><span>资产总金额</span><strong>{{ result.ci_summary.total_financed_amount }}</strong></div>
            <div class="stat"><span>CI 报错总数</span><strong>{{ result.ci_summary.failure_count }}</strong></div>
            <div class="stat"><span>报错资产数</span><strong>{{ result.ci_summary.failed_contract_count }}</strong></div>
            <div class="stat"><span>CA 占比</span><strong>{{ result.ci_summary.ca_ratio }}</strong></div>
            <div class="stat"><span>AC 占比</span><strong>{{ result.ci_summary.ac_ratio }}</strong></div>
          </div>
          <table>
            <thead><tr><th>指标</th><th>最大值</th><th>最小值</th><th>平均值</th></tr></thead>
            <tbody>
              {% for item in result.ci_summary.numeric_stats %}
                <tr>
                  <td>{{ item.label }}</td>
                  <td>{{ item.max }}</td>
                  <td>{{ item.min }}</td>
                  <td>{{ item.avg }}</td>
                </tr>
              {% endfor %}
            </tbody>
          </table>
          {% if result.ci_summary.phase_rows %}
            <table>
              <thead><tr><th>Contract Phase</th><th>数量</th><th>占总资产比例</th></tr></thead>
              <tbody>
                {% for item in result.ci_summary.phase_rows %}
                  <tr><td>{{ item.phase }}</td><td>{{ item.count }}</td><td>{{ item.ratio }}</td></tr>
                {% endfor %}
              </tbody>
            </table>
          {% endif %}
          {% if result.ci_summary.rules %}
            <table>
              <thead><tr><th class="rule">CI 问题说明</th><th class="count">数量</th></tr></thead>
              <tbody>
                {% for item in result.ci_summary.rules %}
                  <tr><td>{{ item.summary }}</td><td>{{ item.count }}</td></tr>
                {% endfor %}
              </tbody>
            </table>
          {% endif %}
      </section>

      {% if result.rules %}
        <section class="panel">
          <h2>问题汇总</h2>
          <table>
            <thead><tr><th class="rule">问题说明</th><th class="count">数量</th></tr></thead>
            <tbody>
              {% for item in result.rules %}
                <tr><td>{{ item.summary }}</td><td>{{ item.count }}</td></tr>
              {% endfor %}
            </tbody>
          </table>
        </section>
      {% endif %}

      {% if result.samples %}
        <section class="panel">
          <h2>异常样例</h2>
          <table>
            <thead>
              <tr>
                <th>行号</th><th>类型</th><th>字段</th><th>Provider Subject No</th><th>实际值</th><th>期望值</th><th>说明</th>
              </tr>
            </thead>
            <tbody>
              {% for item in result.samples %}
                <tr>
                  <td>{{ item.row_number }}</td>
                  <td>{{ item.record_type }}</td>
                  <td>{{ item.field }}</td>
                  <td>{{ item.provider_subject_no }}</td>
                  <td>{{ item.actual }}</td>
                  <td>{{ item.expected }}</td>
                  <td>{{ item.message }}</td>
                </tr>
              {% endfor %}
            </tbody>
          </table>
        </section>
      {% endif %}
    {% endif %}
  </main>
  <script>
    const validateForm = document.getElementById("validate-form");
    const submitButton = document.getElementById("submit-button");
    const submitStatus = document.getElementById("submit-status");
    if (validateForm && submitButton && submitStatus) {
      validateForm.addEventListener("submit", () => {
        submitButton.disabled = true;
        submitButton.textContent = "校验中...";
        submitStatus.classList.add("active");
      });
    }
  </script>
</body>
</html>
"""


def ensure_dirs() -> None:
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    RESULT_DIR.mkdir(parents=True, exist_ok=True)


def validate_suffix(filename: str) -> bool:
    return Path(filename).suffix.lower() in ALLOWED_SUFFIXES


@app.get("/")
def index() -> str:
    return render_template_string(PAGE_TEMPLATE, result=None, error=None)


@app.get("/validate")
def validate_page() -> Response:
    return redirect(url_for("index"))


@app.errorhandler(RequestEntityTooLarge)
def upload_too_large(_: RequestEntityTooLarge):
    return render_template_string(PAGE_TEMPLATE, result=None, error="上传文件过大，当前页面最多支持 1GB 文件。"), 413


@app.errorhandler(BadRequest)
def bad_upload_request(_: BadRequest):
    return render_template_string(
        PAGE_TEMPLATE,
        result=None,
        error="上传请求解析失败。请刷新页面后重新选择 Excel 文件再运行校验；如果仍失败，可以先用命令行 main 文件执行。",
    ), 400


@app.post("/validate")
def validate_upload() -> str:
    ensure_dirs()
    uploaded = request.files.get("excel_file")
    if not uploaded or not uploaded.filename:
        return render_template_string(PAGE_TEMPLATE, result=None, error="请选择要校验的 Excel 文件")
    if not validate_suffix(uploaded.filename):
        return render_template_string(PAGE_TEMPLATE, result=None, error="仅支持 .xlsx 或 .xlsm 文件")

    job_id = uuid.uuid4().hex
    safe_name = secure_filename(uploaded.filename) or f"{job_id}.xlsx"
    upload_path = UPLOAD_DIR / f"{job_id}_{safe_name}"
    uploaded.save(upload_path)

    try:
        validator = run_final_report_check(
            upload_path,
            FinalReportCheckConfig(max_samples_per_rule=0),
        )
    except Exception as exc:
        error = f"校验执行失败：{html.escape(str(exc))}"
        return render_template_string(PAGE_TEMPLATE, result=None, error=error)

    csv_path = RESULT_DIR / f"{job_id}_failures.csv"
    csv_url = url_for("download_failures", job_id=job_id) if validator.failures.total_failures else None
    result = build_result_payload(uploaded.filename, validator, csv_path=csv_path, csv_url=csv_url)
    return render_template_string(PAGE_TEMPLATE, result=result, error=None)


@app.get("/download/<job_id>")
def download_failures(job_id: str) -> Response:
    if not job_id or not all(ch in "0123456789abcdef" for ch in job_id):
        abort(404)
    csv_path = RESULT_DIR / f"{job_id}_failures.csv"
    if not csv_path.exists():
        abort(404)
    return send_file(csv_path, as_attachment=True, download_name=f"{job_id}_failures.csv")


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="启动菲律宾 CIC 最终上报 Excel 本地上传校验页面")
    parser.add_argument("--host", default="127.0.0.1", help="监听地址，默认 127.0.0.1")
    parser.add_argument("--port", type=int, default=5010, help="监听端口，默认 5010")
    return parser


def main() -> None:
    args = build_arg_parser().parse_args()
    ensure_dirs()
    app.run(host=args.host, port=args.port, debug=False)


if __name__ == "__main__":
    main()
