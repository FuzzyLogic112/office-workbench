import { apiPostForm, pollRun } from "../api.js";
import { escapeHtml, showToast } from "../state.js";

const TABS = [
  { id: "merge", label: "多表合并" },
  { id: "split", label: "按列拆表" },
  { id: "clean", label: "规则清洗与校验" },
  { id: "diff", label: "双表差异对比" },
  { id: "aggregate", label: "分组汇总统计" },
];

function splitCsv(text) {
  return (text || "")
    .split(/[,，]/)
    .map((s) => s.trim())
    .filter(Boolean);
}

function renderPreviewTable(host, prev) {
  if (!prev) {
    host.innerHTML = "";
    return;
  }
  const cols = prev.columns || [];
  const rows = prev.sample_rows || [];
  host.innerHTML = `
    <div style="margin-top:12px;">
      <div class="field-hint" style="margin-bottom:6px;">
        工作表：<strong>${escapeHtml(prev.selected_sheet)}</strong>（共 ${escapeHtml(prev.total_rows)} 行，${cols.length} 列）
      </div>
      <div class="file-chips" style="margin-bottom:8px;">
        ${cols.map((c) => `<span class="chip">${escapeHtml(c)}</span>`).join("")}
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr>${cols.map((c) => `<th>${escapeHtml(c)}</th>`).join("")}</tr></thead>
          <tbody>
            ${rows
              .map((r) => `<tr>${cols.map((c) => `<td>${escapeHtml(r[c] ?? "")}</td>`).join("")}</tr>`)
              .join("")}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

export function renderExcelView(root, ctx) {
  let activeTab = "merge";

  const draw = () => {
    root.innerHTML = `
      <div class="page-header">
        <h1>Excel 批处理中心</h1>
        <p>面向月底合表、按部门拆表、规范化清洗校验、新旧账表 Diff 对账与维度汇总统计。</p>
      </div>
      <div class="tab-bar">
        ${TABS.map(
          (t) =>
            `<button class="tab-btn ${t.id === activeTab ? "active" : ""}" data-tab="${t.id}" type="button">${t.label}</button>`
        ).join("")}
      </div>
      <div id="excel-form-host"></div>
      <div id="excel-result-host"></div>
    `;

    root.querySelectorAll(".tab-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        activeTab = btn.dataset.tab;
        draw();
      });
    });

    const host = root.querySelector("#excel-form-host");
    const resultHost = root.querySelector("#excel-result-host");

    const runJob = async (endpoint, fd, btn) => {
      btn.disabled = true;
      const orig = btn.textContent;
      btn.textContent = "处理中...";
      try {
        const queued = await apiPostForm(endpoint, fd);
        const rep = await pollRun(queued.run_id, (t) => ctx.renderRunResultPanel(resultHost, t));
        ctx.renderRunResultPanel(resultHost, rep);
        await ctx.refreshGlobals();
        showToast(rep.status === "failed" ? "任务执行失败，请查看详情" : "Excel 任务已完成", rep.status === "failed");
      } catch (err) {
        showToast(err.message, true);
      } finally {
        btn.disabled = false;
        btn.textContent = orig;
      }
    };

    const bindPreview = (fileInput, previewHost, headerInput) => {
      fileInput.addEventListener("change", async () => {
        const f = fileInput.files?.[0];
        if (!f) return;
        const fd = new FormData();
        fd.append("file", f);
        fd.append("header_row", headerInput?.value || "1");
        try {
          const prev = await apiPostForm("/api/excel/preview", fd);
          renderPreviewTable(previewHost, prev);
        } catch (err) {
          showToast(err.message, true);
        }
      });
    };

    if (activeTab === "merge") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>上传多个 .xlsx 表格进行合并</span></div>
          <div class="file-drop">
            <input id="f-merge" type="file" accept=".xlsx" multiple />
            <div class="field-hint">支持一次选择多个部门/月份表格；单文件损坏自动跳过并提示部分成功。</div>
          </div>
          <div class="form-grid" style="margin-top:14px;">
            <div class="field">
              <label>工作表读取模式</label>
              <select id="p-sheet-mode">
                <option value="first">仅首个工作表 (first)</option>
                <option value="all">全部工作表 (all)</option>
                <option value="named">指定工作表名 (named)</option>
              </select>
            </div>
            <div class="field">
              <label>指定工作表名（仅 named 模式）</label>
              <input id="p-sheet-name" type="text" placeholder="留空表示默认" />
            </div>
            <div class="field">
              <label>表头所在行号（从 1 开始）</label>
              <input id="p-header-row" type="number" min="1" value="1" />
            </div>
            <div class="field">
              <label>列对齐策略</label>
              <select id="p-align">
                <option value="union">并集保留全部列 (union)</option>
                <option value="intersection">交集仅保留公共列 (intersection)</option>
              </select>
            </div>
            <div class="field">
              <label>输出文件名</label>
              <input id="p-out" type="text" value="merged.xlsx" />
            </div>
            <div class="field">
              <label>来源追溯</label>
              <label class="checkbox-row"><input id="p-src" type="checkbox" checked /><span>追加「_来源文件」与「_来源工作表」列</span></label>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">开始合并表格</button>
          </div>
        </div>
      `;
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const files = host.querySelector("#f-merge").files;
        if (!files || files.length === 0) return showToast("请先选择至少 1 个 Excel 文件", true);
        const fd = new FormData();
        Array.from(files).forEach((f) => fd.append("files", f));
        fd.append(
          "params_json",
          JSON.stringify({
            sheet_mode: host.querySelector("#p-sheet-mode").value,
            sheet_name: host.querySelector("#p-sheet-name").value.trim() || null,
            header_row: Number(host.querySelector("#p-header-row").value || 1),
            align: host.querySelector("#p-align").value,
            add_source_cols: host.querySelector("#p-src").checked,
            output_name: host.querySelector("#p-out").value.trim() || "merged.xlsx",
          })
        );
        runJob("/api/excel/merge", fd, e.currentTarget);
      });
    } else if (activeTab === "split") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>按指定列将总表拆分为多个独立表格</span></div>
          <div class="file-drop">
            <input id="f-split" type="file" accept=".xlsx" />
            <div class="field-hint">选择后自动预览列名，拆分时完整保留首行表头样式与列宽。</div>
          </div>
          <div id="split-preview"></div>
          <div class="form-grid" style="margin-top:14px;">
            <div class="field">
              <label>拆分依据列名 *</label>
              <input id="p-col" type="text" placeholder="例如：部门" />
            </div>
            <div class="field">
              <label>表头行号</label>
              <input id="p-hr" type="number" min="1" value="1" />
            </div>
            <div class="field">
              <label>空值分组名称</label>
              <input id="p-empty" type="text" value="未分类" />
            </div>
            <div class="field">
              <label>文件命名模板</label>
              <input id="p-pat" type="text" value="{group}.xlsx" />
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">执行按列拆表</button>
          </div>
        </div>
      `;
      bindPreview(host.querySelector("#f-split"), host.querySelector("#split-preview"), host.querySelector("#p-hr"));
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = host.querySelector("#f-split").files?.[0];
        const col = host.querySelector("#p-col").value.trim();
        if (!f) return showToast("请先上传 Excel 文件", true);
        if (!col) return showToast("请填写拆分依据列名", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append(
          "params_json",
          JSON.stringify({
            split_column: col,
            header_row: Number(host.querySelector("#p-hr").value || 1),
            empty_group_name: host.querySelector("#p-empty").value.trim() || "未分类",
            filename_pattern: host.querySelector("#p-pat").value.trim() || "{group}.xlsx",
            bundle_zip: true,
          })
        );
        runJob("/api/excel/split", fd, e.currentTarget);
      });
    } else if (activeTab === "clean") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>规则清洗与必填校验</span></div>
          <div class="file-drop">
            <input id="f-clean" type="file" accept=".xlsx" />
            <div class="field-hint">输出双 Sheet（清洗后数据 + 校验异常行），无法解析的日期/数值不静默置空。</div>
          </div>
          <div id="clean-preview"></div>
          <div class="form-grid" style="margin-top:14px;">
            <div class="field">
              <label>去重依据列（逗号分隔）</label>
              <input id="p-dedup" type="text" placeholder="例如：工号" />
            </div>
            <div class="field">
              <label>必填非空列（逗号分隔）</label>
              <input id="p-req" type="text" placeholder="例如：姓名, 部门" />
            </div>
            <div class="field">
              <label>日期规范列（逗号分隔）</label>
              <input id="p-date" type="text" placeholder="例如：入职日期" />
            </div>
            <div class="field">
              <label>数值清洗列（逗号分隔）</label>
              <input id="p-num" type="text" placeholder="例如：薪资, 销售额" />
            </div>
            <div class="field">
              <label>目标日期格式</label>
              <input id="p-dfmt" type="text" value="%Y-%m-%d" />
            </div>
            <div class="field">
              <label>清洗选项</label>
              <label class="checkbox-row"><input id="p-trim" type="checkbox" checked /><span>去除首尾及不可见空格</span></label>
              <label class="checkbox-row"><input id="p-drop" type="checkbox" /><span>将异常行隔离移出「清洗后数据」（仅放行合格行）</span></label>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">执行规则清洗</button>
          </div>
        </div>
      `;
      bindPreview(host.querySelector("#f-clean"), host.querySelector("#clean-preview"), null);
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = host.querySelector("#f-clean").files?.[0];
        if (!f) return showToast("请先上传待清洗 Excel", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append(
          "params_json",
          JSON.stringify({
            trim_whitespace: host.querySelector("#p-trim").checked,
            dedup_columns: splitCsv(host.querySelector("#p-dedup").value),
            required_columns: splitCsv(host.querySelector("#p-req").value),
            date_columns: splitCsv(host.querySelector("#p-date").value),
            numeric_columns: splitCsv(host.querySelector("#p-num").value),
            date_format: host.querySelector("#p-dfmt").value.trim() || "%Y-%m-%d",
            drop_invalid_rows: host.querySelector("#p-drop").checked,
          })
        );
        runJob("/api/excel/clean", fd, e.currentTarget);
      });
    } else if (activeTab === "diff") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>双表差异对比（财务对账 / 版本核对）</span></div>
          <div class="grid-2">
            <div class="file-drop">
              <label><strong>旧版 Excel（基准表）*</strong></label>
              <input id="f-old" type="file" accept=".xlsx" />
            </div>
            <div class="file-drop">
              <label><strong>新版 Excel（对比表）*</strong></label>
              <input id="f-new" type="file" accept=".xlsx" />
            </div>
          </div>
          <div class="form-grid" style="margin-top:14px;">
            <div class="field">
              <label>主键列名（逗号分隔，用于唯一行匹配）*</label>
              <input id="p-keys" type="text" placeholder="例如：订单编号 或 部门, 工号" />
            </div>
            <div class="field">
              <label>限定对比列（留空默认对比全部公共列）</label>
              <input id="p-cmp" type="text" placeholder="留空表示全列对比" />
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">生成四页差异报告</button>
          </div>
        </div>
      `;
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const oldF = host.querySelector("#f-old").files?.[0];
        const newF = host.querySelector("#f-new").files?.[0];
        const keys = splitCsv(host.querySelector("#p-keys").value);
        if (!oldF || !newF) return showToast("请同时上传旧版和新版 Excel 文件", true);
        if (keys.length === 0) return showToast("请至少填写一个主键列名", true);
        const fd = new FormData();
        fd.append("old_file", oldF);
        fd.append("new_file", newF);
        fd.append(
          "params_json",
          JSON.stringify({
            key_columns: keys,
            compare_columns: splitCsv(host.querySelector("#p-cmp").value),
          })
        );
        runJob("/api/excel/diff", fd, e.currentTarget);
      });
    } else if (activeTab === "aggregate") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>分组汇总统计</span></div>
          <div class="file-drop">
            <input id="f-agg" type="file" accept=".xlsx" />
            <div class="field-hint">选择后自动预览列名，支持多维分组、总计行和自动插入柱状图。</div>
          </div>
          <div id="agg-preview"></div>
          <div class="form-grid" style="margin-top:14px;">
            <div class="field">
              <label>分组维度列（逗号分隔）*</label>
              <input id="p-grp" type="text" placeholder="例如：部门" />
            </div>
            <div class="field">
              <label>聚合规则（每行一条：列名:sum|mean|count|min|max）*</label>
              <textarea id="p-aggs" class="mono" rows="3" placeholder="销售额:sum&#10;完成率:mean"></textarea>
            </div>
            <div class="field full">
              <label class="checkbox-row"><input id="p-tot" type="checkbox" checked /><span>底部追加加粗总计行</span></label>
              <label class="checkbox-row"><input id="p-chart" type="checkbox" checked /><span>在表格右侧插入原生柱状图</span></label>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">生成分组汇总表</button>
          </div>
        </div>
      `;
      bindPreview(host.querySelector("#f-agg"), host.querySelector("#agg-preview"), null);
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = host.querySelector("#f-agg").files?.[0];
        const groups = splitCsv(host.querySelector("#p-grp").value);
        const aggs = host
          .querySelector("#p-aggs")
          .value.split(/\r?\n/)
          .map((l) => l.trim())
          .filter(Boolean)
          .map((l) => {
            const [column, func = "sum"] = l.split(/[:：]/).map((x) => x.trim());
            return { column, func };
          })
          .filter((x) => x.column);
        if (!f) return showToast("请先上传 Excel 文件", true);
        if (groups.length === 0 || aggs.length === 0) return showToast("请填写分组列和至少一条聚合规则", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append(
          "params_json",
          JSON.stringify({
            group_by: groups,
            aggregations: aggs,
            include_total_row: host.querySelector("#p-tot").checked,
            add_bar_chart: host.querySelector("#p-chart").checked,
          })
        );
        runJob("/api/excel/aggregate", fd, e.currentTarget);
      });
    }
  };

  draw();
}
