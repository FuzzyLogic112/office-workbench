import { apiPostForm, pollRun } from "../api.js";
import { appState, escapeHtml, showToast } from "../state.js";

export function renderTemplateView(root, ctx) {
  let preflight = null;
  let tplType = null;
  const loAvail = Boolean(appState.capabilities?.libreoffice_available);

  root.innerHTML = `
    <div class="page-header">
      <h1>模板批量生成（Excel → Word / PPT）</h1>
      <p>先上传模板与数据表完成占位符扫描预检，核对字段映射后再一键批量套打，零幻觉、不破坏原有公司母版排版。</p>
    </div>

    <div class="panel">
      <div class="panel-title"><span>① 上传模板与数据源</span></div>
      <div class="grid-3">
        <div class="file-drop">
          <label><strong>Word / PPT 模板 *</strong></label>
          <input id="t-template" type="file" accept=".docx,.pptx" />
          <div class="field-hint">支持 <code>{{变量}}</code>、<code>{{img:列}}</code>、<code>{{chart:名}}</code></div>
        </div>
        <div class="file-drop">
          <label><strong>数据源 Excel *</strong></label>
          <input id="t-excel" type="file" accept=".xlsx" />
          <div class="field-hint">读取首行（或指定行）表头并与模板变量自动匹配</div>
        </div>
        <div class="file-drop">
          <label><strong>图片素材（可选）</strong></label>
          <input id="t-assets" type="file" accept=".png,.jpg,.jpeg,.zip" multiple />
          <div class="field-hint">支持多选图片或上传图片 .zip 包（沙箱按文件名匹配）</div>
        </div>
      </div>
      <div class="btn-row">
        <button id="btn-inspect" class="btn btn-primary" type="button">② 扫描模板与字段预检</button>
      </div>
    </div>

    <div id="preflight-host"></div>
    <div id="options-host"></div>
    <div id="tpl-result-host"></div>
  `;

  const preHost = root.querySelector("#preflight-host");
  const optHost = root.querySelector("#options-host");
  const resHost = root.querySelector("#tpl-result-host");

  const renderPreflightAndOptions = () => {
    if (!preflight) return;
    tplType = preflight.template_type;
    const cols = preflight.excel_columns || [];
    const vars = preflight.template_vars || [];
    const missingSet = new Set(preflight.missing_vars || []);
    const emptyEntries = Object.entries(preflight.empty_cell_warnings || {});
    const pptTargets = preflight.ppt_targets;

    preHost.innerHTML = `
      <div class="panel">
        <div class="panel-title">
          <span>② 预检报告（${tplType === "docx" ? "Word 模板" : "PPT 模板"} · 共 ${preflight.total_rows} 行数据）</span>
          <span class="chip ${missingSet.size === 0 ? "ok" : "warn"}">
            ${missingSet.size === 0 ? "全部模板变量已匹配" : `${missingSet.size} 个变量待映射或通过附加字段提供`}
          </span>
        </div>

        ${
          vars.length > 0
            ? `<div class="table-wrap" style="margin-bottom:12px;">
                <table class="data-table">
                  <thead><tr><th>模板变量</th><th>匹配状态</th><th>映射到 Excel 列</th></tr></thead>
                  <tbody>
                    ${vars
                      .map((v) => {
                        const suggested = preflight.suggested_mapping?.[v] || "";
                        const isMissing = missingSet.has(v);
                        return `<tr>
                          <td><code>{{${escapeHtml(v)}}}</code></td>
                          <td><span class="chip ${isMissing ? "warn" : "ok"}">${isMissing ? "未直接匹配" : "已自动匹配"}</span></td>
                          <td>
                            <select class="map-select" data-var="${escapeHtml(v)}">
                              <option value="">（不映射 / 使用附加字段）</option>
                              ${cols
                                .map(
                                  (c) =>
                                    `<option value="${escapeHtml(c)}" ${c === suggested ? "selected" : ""}>${escapeHtml(c)}</option>`
                                )
                                .join("")}
                            </select>
                          </td>
                        </tr>`;
                      })
                      .join("")}
                  </tbody>
                </table>
              </div>`
            : `<div class="field-hint">未检测到文本占位符（如果是纯表格/图表看板刷新请继续配置下方绑定）。</div>`
        }

        ${
          pptTargets
            ? `<div class="file-chips" style="margin-bottom:10px;">
                ${(pptTargets.img_placeholders || []).map((x) => `<span class="chip">图片占位：{{img:${escapeHtml(x)}}}</span>`).join("")}
                ${(pptTargets.chart_placeholders || []).map((x) => `<span class="chip">图表占位：{{chart:${escapeHtml(x)}}}</span>`).join("")}
                ${(pptTargets.native_tables || []).map((t) => `<span class="chip">原生表：第${t.slide_index}页#${t.shape_index} (${t.rows}×${t.cols})</span>`).join("")}
                ${(pptTargets.native_charts || []).map((c) => `<span class="chip">原生图：第${c.slide_index}页#${c.shape_index}</span>`).join("")}
              </div>`
            : ""
        }

        ${
          emptyEntries.length > 0
            ? `<div class="alert alert-warn">
                空值提醒：${emptyEntries.map(([c, rs]) => `列「${escapeHtml(c)}」有 ${rs.length} 行空值`).join("；")}
              </div>`
            : ""
        }
      </div>
    `;

    if (tplType === "docx") {
      optHost.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>③ Word 批量生成配置</span></div>
          <div class="form-grid">
            <div class="field">
              <label>生成模式</label>
              <select id="w-mode">
                <option value="per_row">逐行套打（每行生成 1 份 Word）</option>
                <option value="grouped">分组/主从表汇总（支持 {%tr for r in rows %}）</option>
              </select>
            </div>
            <div class="field">
              <label>分组列（仅 grouped 模式，填 _all_ 表示整表合并为 1 份）</label>
              <input id="w-group" type="text" placeholder="例如：部门 或 _all_" />
            </div>
            <div class="field">
              <label>文件命名模板</label>
              <input id="w-pattern" type="text" value="{_row_index}" placeholder="例如：{部门}_{姓名}_通知书" />
            </div>
            <div class="field">
              <label>空值默认填充字符</label>
              <input id="w-empty" type="text" value="" placeholder="例如：无 或 /" />
            </div>
            <div class="field">
              <label>图片列配置（可选，格式 列名:宽度mm，逗号分隔）</label>
              <input id="w-imgcols" type="text" placeholder="例如：徽章:25, 签名:30" />
            </div>
            <div class="field">
              <label>全局附加字段（可选，每行 键=值）</label>
              <textarea id="w-extra" class="mono" rows="2" placeholder="汇报月份=2026年12月"></textarea>
            </div>
            <div class="field full">
              <label class="checkbox-row">
                <input id="w-pdf" type="checkbox" ${loAvail ? "" : "disabled"} />
                <span>同步导出 PDF${loAvail ? "" : "（需安装本机 LibreOffice）"}</span>
              </label>
              <label class="checkbox-row"><input id="w-zip" type="checkbox" checked /><span>多文件自动打包 ZIP</span></label>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-generate" class="btn btn-primary" type="button">④ 执行 Word 批量生成</button>
          </div>
        </div>
      `;
    } else {
      optHost.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>③ PPT 生成与看板刷新配置</span></div>
          <div class="form-grid">
            <div class="field">
              <label>生成模式</label>
              <select id="p-mode">
                <option value="per_row_files">逐行生成多份独立 PPT</option>
                <option value="per_row_slides">单份多页合集 PPT（如荣誉证书/战报）</option>
                <option value="dashboard_refresh">数据看板/周期汇报刷新（标量+表格+图表）</option>
              </select>
            </div>
            <div class="field">
              <label>合并/看板输出文件名</label>
              <input id="p-outname" type="text" value="generated_deck.pptx" />
            </div>
            <div class="field">
              <label>逐行独立文件命名模板</label>
              <input id="p-pattern" type="text" value="{_row_index}" placeholder="例如：{部门}_{姓名}" />
            </div>
            <div class="field">
              <label>全局附加字段（每行 键=值）</label>
              <textarea id="p-extra" class="mono" rows="2" placeholder="汇报月份=2026年12月"></textarea>
            </div>
            <div class="field">
              <label>看板表格绑定 JSON（dashboard_refresh 可选）</label>
              <textarea id="p-tbind" class="mono" rows="3" placeholder='[{"slide_index":2,"shape_name_or_index":0,"include_header":false}]'>[]</textarea>
            </div>
            <div class="field">
              <label>看板图表绑定 JSON（dashboard_refresh 可选）</label>
              <textarea id="p-cbind" class="mono" rows="3" placeholder='[{"target_type":"placeholder_chart","placeholder_name":"dept_sales","category_column":"部门","series_columns":["销售额"],"chart_type":"bar","title":"各部门销售额"}]'>[]</textarea>
            </div>
            <div class="field full">
              <label class="checkbox-row">
                <input id="p-pdf" type="checkbox" ${loAvail ? "" : "disabled"} />
                <span>联动导出 PDF${loAvail ? "" : "（需安装本机 LibreOffice）"}</span>
              </label>
              <label class="checkbox-row">
                <input id="p-img" type="checkbox" ${loAvail ? "" : "disabled"} />
                <span>联动导出逐页 PNG 图片${loAvail ? "" : "（需安装本机 LibreOffice）"}</span>
              </label>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-generate" class="btn btn-primary" type="button">④ 执行 PPT 批量生成</button>
          </div>
        </div>
      `;
    }

    optHost.querySelector("#btn-generate").addEventListener("click", async (e) => {
      const tplF = root.querySelector("#t-template").files?.[0];
      const xlsF = root.querySelector("#t-excel").files?.[0];
      const assetFiles = root.querySelector("#t-assets").files;
      if (!tplF || !xlsF) return showToast("请保留已选中的模板与 Excel 文件", true);

      const column_mapping = {};
      preHost.querySelectorAll(".map-select").forEach((sel) => {
        if (sel.value) column_mapping[sel.dataset.var] = sel.value;
      });

      const parseExtra = (text) => {
        const obj = {};
        (text || "")
          .split(/\r?\n/)
          .map((l) => l.trim())
          .filter(Boolean)
          .forEach((l) => {
            const idx = l.indexOf("=");
            if (idx > 0) obj[l.slice(0, idx).trim()] = l.slice(idx + 1).trim();
          });
        return obj;
      };

      const fd = new FormData();
      fd.append("template", tplF);
      fd.append("excel", xlsF);
      if (assetFiles) Array.from(assetFiles).forEach((af) => fd.append("assets", af));

      let endpoint = "/api/template/render-word";
      if (tplType === "docx") {
        const imgCols = (optHost.querySelector("#w-imgcols").value || "")
          .split(/[,，]/)
          .map((s) => s.trim())
          .filter(Boolean)
          .map((item) => {
            const [col, w] = item.split(/[:：]/).map((x) => x.trim());
            return { column: col, width_mm: w ? Number(w) : 40 };
          });
        fd.append(
          "params_json",
          JSON.stringify({
            mode: optHost.querySelector("#w-mode").value,
            group_column: optHost.querySelector("#w-group").value.trim() || null,
            filename_pattern: optHost.querySelector("#w-pattern").value.trim() || "{_row_index}",
            empty_value_fallback: optHost.querySelector("#w-empty").value,
            column_mapping,
            extra_context: parseExtra(optHost.querySelector("#w-extra").value),
            image_columns: imgCols,
            export_pdf: optHost.querySelector("#w-pdf").checked,
            bundle_zip: optHost.querySelector("#w-zip").checked,
          })
        );
      } else {
        endpoint = "/api/template/render-ppt";
        let table_bindings = [];
        let chart_bindings = [];
        try {
          table_bindings = JSON.parse(optHost.querySelector("#p-tbind").value || "[]");
          chart_bindings = JSON.parse(optHost.querySelector("#p-cbind").value || "[]");
        } catch (err) {
          return showToast(`看板绑定 JSON 格式错误：${err.message}`, true);
        }
        fd.append(
          "params_json",
          JSON.stringify({
            mode: optHost.querySelector("#p-mode").value,
            output_name: optHost.querySelector("#p-outname").value.trim() || "generated_deck.pptx",
            filename_pattern: optHost.querySelector("#p-pattern").value.trim() || "{_row_index}",
            column_mapping,
            extra_context: parseExtra(optHost.querySelector("#p-extra").value),
            table_bindings,
            chart_bindings,
            export_pdf: optHost.querySelector("#p-pdf").checked,
            export_images: optHost.querySelector("#p-img").checked,
          })
        );
      }

      const btn = e.currentTarget;
      btn.disabled = true;
      btn.textContent = "批量生成中...";
      try {
        const queued = await apiPostForm(endpoint, fd);
        const rep = await pollRun(queued.run_id, (t) => ctx.renderRunResultPanel(resHost, t));
        ctx.renderRunResultPanel(resHost, rep);
        await ctx.refreshGlobals();
        showToast("模板批量生成完成");
      } catch (err) {
        showToast(err.message, true);
      } finally {
        btn.disabled = false;
        btn.textContent = tplType === "docx" ? "④ 执行 Word 批量生成" : "④ 执行 PPT 批量生成";
      }
    });
  };

  root.querySelector("#btn-inspect").addEventListener("click", async (e) => {
    const tplF = root.querySelector("#t-template").files?.[0];
    const xlsF = root.querySelector("#t-excel").files?.[0];
    if (!tplF || !xlsF) return showToast("请同时选择 Word/PPT 模板和 Excel 数据表", true);
    const btn = e.currentTarget;
    btn.disabled = true;
    btn.textContent = "扫描中...";
    try {
      const fd = new FormData();
      fd.append("template", tplF);
      fd.append("excel", xlsF);
      preflight = await apiPostForm("/api/template/inspect", fd);
      renderPreflightAndOptions();
      showToast("模板预检完成，请核对下方字段映射");
    } catch (err) {
      showToast(err.message, true);
    } finally {
      btn.disabled = false;
      btn.textContent = "② 扫描模板与字段预检";
    }
  });
}
