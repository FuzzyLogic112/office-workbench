import { apiPostForm, pollRun } from "../api.js";
import { appState, escapeHtml, showToast } from "../state.js";

const TABS = [
  { id: "extract", label: "Word 表格反向汇总" },
  { id: "replace", label: "跨文档批量替换" },
  { id: "merge", label: "Word / PPT 合并" },
  { id: "convert", label: "离线格式转换与长图" },
];

export function renderDocsView(root, ctx) {
  let activeTab = "extract";
  const loAvail = Boolean(appState.capabilities?.libreoffice_available);

  const draw = () => {
    root.innerHTML = `
      <div class="page-header">
        <h1>Word &amp; PPT 批量工具箱</h1>
        <p>反向采集几十份 Word 登记表成 Excel、跨文档保留样式查找替换、批量合并与离线 PDF/长图交付。</p>
      </div>
      <div class="tab-bar">
        ${TABS.map(
          (t) =>
            `<button class="tab-btn ${t.id === activeTab ? "active" : ""}" data-tab="${t.id}" type="button">${t.label}</button>`
        ).join("")}
      </div>
      <div id="docs-host"></div>
      <div id="docs-result"></div>
    `;

    root.querySelectorAll(".tab-btn").forEach((b) =>
      b.addEventListener("click", () => {
        activeTab = b.dataset.tab;
        draw();
      })
    );

    const host = root.querySelector("#docs-host");
    const resHost = root.querySelector("#docs-result");

    const runJob = async (endpoint, fd, btn) => {
      btn.disabled = true;
      const oldText = btn.textContent;
      btn.textContent = "处理中...";
      try {
        const queued = await apiPostForm(endpoint, fd);
        const rep = await pollRun(queued.run_id, (t) => ctx.renderRunResultPanel(resHost, t));
        ctx.renderRunResultPanel(resHost, rep);
        await ctx.refreshGlobals();
        showToast(rep.status === "failed" ? "处理失败，请查看详情" : "处理完成", rep.status === "failed");
      } catch (err) {
        showToast(err.message, true);
      } finally {
        btn.disabled = false;
        btn.textContent = oldText;
      }
    };

    if (activeTab === "extract") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>批量提取 Word 登记表汇总到 Excel</span></div>
          <div class="file-drop">
            <input id="d-files" type="file" accept=".docx" multiple />
            <div class="field-hint">可一次上传几十份同构 Word 表格，自动输出「汇总数据」与「缺漏汇总」两个工作表。</div>
          </div>
          <div class="form-grid" style="margin-top:14px;">
            <div class="field">
              <label>提取模式</label>
              <select id="d-mode">
                <option value="kv_form">键值登记表（如 姓名 | 张三）</option>
                <option value="row_table">明细清单表（按首行表头汇总全部行）</option>
              </select>
            </div>
            <div class="field">
              <label>取值方向（kv_form 模式）</label>
              <select id="d-dir">
                <option value="right">标签右侧单元格</option>
                <option value="below">标签下方单元格</option>
              </select>
            </div>
            <div class="field">
              <label>指定抽取字段标签（逗号分隔，留空自动识别）</label>
              <input id="d-fields" type="text" placeholder="例如：姓名, 部门, 岗位, 联系电话" />
            </div>
            <div class="field">
              <label>必填漏填校验字段（逗号分隔）</label>
              <input id="d-req" type="text" placeholder="例如：姓名, 联系电话" />
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">提取并汇总为 Excel</button>
          </div>
        </div>
      `;
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const files = host.querySelector("#d-files").files;
        if (!files || files.length === 0) return showToast("请选择至少 1 份 .docx 文档", true);
        const splitCsv = (s) => s.split(/[,，]/).map((x) => x.trim()).filter(Boolean);
        const fd = new FormData();
        Array.from(files).forEach((f) => fd.append("files", f));
        fd.append(
          "params_json",
          JSON.stringify({
            mode: host.querySelector("#d-mode").value,
            label_direction: host.querySelector("#d-dir").value,
            field_labels: splitCsv(host.querySelector("#d-fields").value),
            required_fields: splitCsv(host.querySelector("#d-req").value),
          })
        );
        runJob("/api/docs/extract-tables", fd, e.currentTarget);
      });
    } else if (activeTab === "replace") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>Word / PPT 跨文档批量查找替换</span></div>
          <div class="file-drop">
            <input id="r-files" type="file" accept=".docx,.pptx" multiple />
            <div class="field-hint">覆盖 Word 正文/表格/页眉页脚、PPT 文本框/组合形状/表格/备注，跨 Run 尽量保留原格式。</div>
          </div>
          <div class="form-grid" style="margin-top:14px;">
            <div class="field full">
              <label>替换规则（每行一条，格式：查找词=>替换词）*</label>
              <textarea id="r-rules" class="mono" rows="4" placeholder="旧公司名称=>新科技有限公司&#10;2025年=>2026年"></textarea>
            </div>
            <div class="field full">
              <label class="checkbox-row"><input id="r-regex" type="checkbox" /><span>按正则表达式匹配</span></label>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-dry" class="btn" type="button">干跑预检命中次数</button>
            <button id="btn-apply" class="btn btn-primary" type="button">执行批量替换</button>
          </div>
        </div>
      `;
      const submitReplace = (dryRun, btn) => {
        const files = host.querySelector("#r-files").files;
        if (!files || files.length === 0) return showToast("请选择 .docx 或 .pptx 文件", true);
        const useRegex = host.querySelector("#r-regex").checked;
        const rules = host
          .querySelector("#r-rules")
          .value.split(/\r?\n/)
          .map((l) => l.trim())
          .filter(Boolean)
          .map((l) => {
            const idx = l.indexOf("=>");
            if (idx < 0) return null;
            return { find: l.slice(0, idx), replace: l.slice(idx + 2), use_regex: useRegex };
          })
          .filter(Boolean);
        if (rules.length === 0) return showToast("请按「查找词=>替换词」填写至少一条规则", true);
        const fd = new FormData();
        Array.from(files).forEach((f) => fd.append("files", f));
        fd.append("params_json", JSON.stringify({ rules, dry_run: dryRun }));
        runJob("/api/docs/replace", fd, btn);
      };
      host.querySelector("#btn-dry").addEventListener("click", (e) => submitReplace(true, e.currentTarget));
      host.querySelector("#btn-apply").addEventListener("click", (e) => submitReplace(false, e.currentTarget));
    } else if (activeTab === "merge") {
      host.innerHTML = `
        <div class="grid-2">
          <div class="panel">
            <div class="panel-title"><span>合并多份 Word (.docx)</span></div>
            <div class="file-drop">
              <input id="mw-files" type="file" accept=".docx" multiple />
            </div>
            <div style="margin-top:10px;">
              <label class="checkbox-row"><input id="mw-brk" type="checkbox" checked /><span>文档之间自动插入分页符</span></label>
            </div>
            <div class="btn-row">
              <button id="btn-mw" class="btn btn-primary" type="button">合并 Word 文档</button>
            </div>
          </div>
          <div class="panel">
            <div class="panel-title"><span>合并多份 PPT (.pptx)</span></div>
            <div class="file-drop">
              <input id="mp-files" type="file" accept=".pptx" multiple />
            </div>
            <div class="field-hint" style="margin-top:10px;">以首份 PPT 尺寸为准顺序合并，若发现 16:9 / 4:3 混用将在日志预警。</div>
            <div class="btn-row">
              <button id="btn-mp" class="btn btn-primary" type="button">合并 PPT 演示文稿</button>
            </div>
          </div>
        </div>
      `;
      host.querySelector("#btn-mw").addEventListener("click", (e) => {
        const files = host.querySelector("#mw-files").files;
        if (!files || files.length < 2) return showToast("请选择至少 2 份 .docx 文件", true);
        const fd = new FormData();
        Array.from(files).forEach((f) => fd.append("files", f));
        fd.append("params_json", JSON.stringify({ page_break_between: host.querySelector("#mw-brk").checked }));
        runJob("/api/docs/merge-word", fd, e.currentTarget);
      });
      host.querySelector("#btn-mp").addEventListener("click", (e) => {
        const files = host.querySelector("#mp-files").files;
        if (!files || files.length < 2) return showToast("请选择至少 2 份 .pptx 文件", true);
        const fd = new FormData();
        Array.from(files).forEach((f) => fd.append("files", f));
        fd.append("params_json", "{}");
        runJob("/api/docs/merge-ppt", fd, e.currentTarget);
      });
    } else if (activeTab === "convert") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>离线格式转换与逐页/长图导出</span></div>
          ${
            !loAvail
              ? `<div class="alert alert-warn">未检测到本机 LibreOffice：仅支持将 PDF 转为 PNG / 纵向长图。安装 LibreOffice 后即可解锁 Office 文档转 PDF 与旧格式升级。</div>`
              : `<div class="alert alert-ok">本机 LibreOffice 已就绪（隔离用户配置运行，不与已打开文档冲突）。</div>`
          }
          <div class="file-drop">
            <input id="c-files" type="file" accept=".docx,.xlsx,.pptx,.doc,.xls,.ppt,.pdf" multiple />
          </div>
          <div class="form-grid" style="margin-top:14px;">
            <div class="field">
              <label>目标输出格式</label>
              <select id="c-fmt">
                <option value="pdf" ${loAvail ? "" : "disabled"}>PDF 文档 (.pdf)</option>
                <option value="png">逐页高清图片 (.png)</option>
                <option value="long_png">纵向拼接长图 (_long_image.png，适合手机查阅)</option>
                <option value="docx" ${loAvail ? "" : "disabled"}>升级为现代 Word (.docx)</option>
                <option value="xlsx" ${loAvail ? "" : "disabled"}>升级为现代 Excel (.xlsx)</option>
                <option value="pptx" ${loAvail ? "" : "disabled"}>升级为现代 PPT (.pptx)</option>
              </select>
            </div>
            <div class="field">
              <label>图片导出分辨率 (DPI)</label>
              <input id="c-dpi" type="number" min="72" max="400" value="200" />
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">开始离线转换</button>
          </div>
        </div>
      `;
      if (!loAvail) host.querySelector("#c-fmt").value = "png";
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const files = host.querySelector("#c-files").files;
        if (!files || files.length === 0) return showToast("请选择待转换文件", true);
        const fd = new FormData();
        Array.from(files).forEach((f) => fd.append("files", f));
        fd.append(
          "params_json",
          JSON.stringify({
            target_format: host.querySelector("#c-fmt").value,
            dpi: Number(host.querySelector("#c-dpi").value || 200),
            bundle_zip: true,
          })
        );
        runJob("/api/docs/convert", fd, e.currentTarget);
      });
    }
  };

  draw();
}
