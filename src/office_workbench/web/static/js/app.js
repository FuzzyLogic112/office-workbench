import { apiJson, bundleUrl, downloadUrl } from "./api.js";
import { appState, escapeHtml, showToast, statusLabel } from "./state.js";
import { renderDocsView } from "./views/docs.js";
import { renderExcelView } from "./views/excel.js";
import { renderHistoryView } from "./views/history.js";
import { renderOverviewView } from "./views/overview.js";
import { renderPipelineView } from "./views/pipeline.js";
import { renderTemplateView } from "./views/template.js";

const VIEWS = {
  overview: renderOverviewView,
  excel: renderExcelView,
  template: renderTemplateView,
  docs: renderDocsView,
  pipeline: renderPipelineView,
  history: renderHistoryView,
};

export function renderRunResultPanel(container, report) {
  if (!report) {
    container.innerHTML = "";
    return;
  }
  const outputs = (report.outputs || []).filter((p) => !p.endsWith(".zip"));
  const hasZip = (report.outputs || []).length > 0;
  const warnings = report.warnings || [];
  const steps = report.step_reports || [];
  const files = report.files || [];
  const metricEntries = Object.entries(report.metrics || {});

  container.innerHTML = `
    <div class="panel">
      <div class="panel-title">
        <span>任务结果：<code>${escapeHtml(report.action)}</code></span>
        <span class="badge badge-${escapeHtml(report.status)}">${escapeHtml(statusLabel(report.status))}</span>
      </div>
      <div class="field-hint">
        任务编号：<code>${escapeHtml(report.run_id)}</code> · 耗时：${escapeHtml(report.duration_ms || 0)} ms
      </div>
      ${
        metricEntries.length > 0
          ? `<div class="file-chips" style="margin-top:10px;">
              ${metricEntries
                .map(([k, v]) => `<span class="chip">${escapeHtml(k)}: ${escapeHtml(String(v))}</span>`)
                .join("")}
            </div>`
          : ""
      }
      ${report.error ? `<div class="alert alert-danger">${escapeHtml(report.error)}</div>` : ""}
      ${
        steps.length > 0
          ? `<div style="margin-top:12px;">
              <strong>步骤执行明细</strong>
              <div class="table-wrap" style="margin-top:6px;">
                <table class="data-table">
                  <thead><tr><th>步骤</th><th>动作</th><th>状态</th><th>产物数</th></tr></thead>
                  <tbody>
                    ${steps
                      .map(
                        (s) => `<tr>
                          <td>${escapeHtml(s.label || s.step_id)}</td>
                          <td><code>${escapeHtml(s.action)}</code></td>
                          <td><span class="badge badge-${escapeHtml(s.status)}">${escapeHtml(statusLabel(s.status))}</span></td>
                          <td>${(s.outputs || []).length}</td>
                        </tr>`
                      )
                      .join("")}
                  </tbody>
                </table>
              </div>
            </div>`
          : ""
      }
      ${
        files.length > 0
          ? `<div style="margin-top:12px;">
              <strong>逐文件处理状态与预检明细（${files.length} 项）</strong>
              <div class="table-wrap" style="margin-top:6px;">
                <table class="data-table">
                  <thead><tr><th>输入文件 / 对象</th><th>状态</th><th>详情 / 命中片段</th></tr></thead>
                  <tbody>
                    ${files
                      .slice(0, 50)
                      .map((f) => {
                        const meta = f.meta || {};
                        const parts = [];
                        if (meta.hits !== undefined) parts.push(`命中 ${meta.hits} 处`);
                        if (meta.rows !== undefined) parts.push(`${meta.rows} 行`);
                        if (meta.slides !== undefined) parts.push(`${meta.slides} 页`);
                        if (meta.pages !== undefined) parts.push(`${meta.pages} 页`);
                        if (Array.isArray(meta.snippets) && meta.snippets.length > 0) {
                          parts.push("片段：" + meta.snippets.slice(0, 3).join(" | "));
                        }
                        if (f.error) parts.push(f.error);
                        return `<tr>
                          <td><code>${escapeHtml(f.input_name)}</code></td>
                          <td><span class="badge badge-${escapeHtml(f.status)}">${escapeHtml(statusLabel(f.status))}</span></td>
                          <td style="white-space:normal;max-width:460px;">${escapeHtml(parts.join(" · ") || "-")}</td>
                        </tr>`;
                      })
                      .join("")}
                  </tbody>
                </table>
              </div>
            </div>`
          : ""
      }
      ${
        outputs.length > 0
          ? `<div style="margin-top:14px;">
              <strong>生成文件下载（原文件未做任何修改）</strong>
              <div class="btn-row">
                ${
                  hasZip
                    ? `<a class="btn btn-primary btn-sm" href="${bundleUrl(report.run_id)}" download>打包下载全部 (ZIP)</a>`
                    : ""
                }
                ${outputs
                  .slice(0, 12)
                  .map((p) => {
                    const name = p.split(/[\\/]/).pop();
                    return `<a class="btn btn-sm" href="${downloadUrl(report.run_id, p)}" download>${escapeHtml(name)}</a>`;
                  })
                  .join("")}
              </div>
            </div>`
          : ""
      }
      ${
        warnings.length > 0
          ? `<div class="alert alert-warn" style="margin-top:12px;">
              <strong>提醒与警告（${warnings.length} 条）</strong>
              <ul style="margin:6px 0 0;padding-left:18px;">
                ${warnings
                  .slice(0, 10)
                  .map((w) => `<li><code>[${escapeHtml(w.code)}]</code> ${escapeHtml(w.message)}</li>`)
                  .join("")}
              </ul>
            </div>`
          : ""
      }
    </div>
  `;
}

export async function refreshGlobals() {
  const [caps, schemaData, recData, runData] = await Promise.all([
    apiJson("/api/system/capabilities"),
    apiJson("/api/actions/schema"),
    apiJson("/api/pipelines"),
    apiJson("/api/runs?limit=50"),
  ]);
  appState.capabilities = caps;
  appState.actionSchemas = schemaData.actions || [];
  appState.recipes = recData.recipes || [];
  appState.runs = runData.runs || [];

  const envEl = document.getElementById("env-mini");
  if (envEl) {
    envEl.innerHTML = `Python ${escapeHtml(caps.python_version)}<br/>LibreOffice：${
      caps.libreoffice_available ? "已就绪" : "未安装（仅禁用转 PDF）"
    }`;
  }
}

export function navigateTo(viewName) {
  if (!VIEWS[viewName]) viewName = "overview";
  appState.activeView = viewName;
  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.view === viewName);
  });
  const root = document.getElementById("view-root");
  root.innerHTML = "";
  VIEWS[viewName](root, { renderRunResultPanel, navigateTo, refreshGlobals });
}

async function boot() {
  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.addEventListener("click", () => navigateTo(btn.dataset.view));
  });
  try {
    await refreshGlobals();
    navigateTo("overview");
  } catch (err) {
    showToast(`初始化失败：${err.message}`, true);
  }
}

boot();
