from __future__ import annotations

from pathlib import Path

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

from office_workbench import __version__
from office_workbench.config import AppConfig, get_config
from office_workbench.core.action_registry import get_action_schemas
from office_workbench.core.converter import get_capabilities
from office_workbench.core.pipeline_engine import load_builtin_recipe, run_pipeline
from office_workbench.samples import generate_all_samples
from office_workbench.web import api_docs, api_excel, api_pipeline, api_runs, api_template
from office_workbench.web.jobs import JobManager


def create_app(config: AppConfig | None = None) -> FastAPI:
    cfg = config or get_config()
    app = FastAPI(
        title="OfficeWorkbench（织办工作台）",
        version=__version__,
        description="纯本地、零 AI、确定性的 Word / PPT / Excel 办公自动化工作台",
    )
    jm = JobManager(cfg)
    app.state.config = cfg
    app.state.jobs = jm

    app.include_router(api_excel.router)
    app.include_router(api_template.router)
    app.include_router(api_docs.router)
    app.include_router(api_pipeline.router)
    app.include_router(api_runs.router)

    @app.get("/api/system/capabilities")
    def api_capabilities():
        return get_capabilities(cfg)

    @app.get("/api/actions/schema")
    def api_actions_schema():
        return {"actions": get_action_schemas()}

    @app.post("/api/samples/run/{recipe_id}")
    def api_run_sample(recipe_id: str):
        spec = load_builtin_recipe(recipe_id, cfg)
        if spec is None:
            raise HTTPException(status_code=404, detail=f"未找到内置示例配方：{recipe_id}")
        sb = jm.create_sandbox(f"demo.{recipe_id}")
        sample_dir = sb.inputs_dir / "demo_samples"
        samples = generate_all_samples(sample_dir)

        if recipe_id == "monthly_report_flow":
            inputs = {
                "dept_excels": [str(p) for p in samples["monthly_dept_excels"]],
                "word_template": str(samples["monthly_word_template"][0]),
                "ppt_template": str(samples["monthly_ppt_template"][0]),
                "report_month": "2026年12月",
            }
            assets = None
        elif recipe_id == "hr_batch_docs_flow":
            inputs = {
                "roster_excel": str(samples["hr_roster"][0]),
                "notice_template": str(samples["hr_notice_template"][0]),
                "cert_template": str(samples["hr_cert_template"][0]),
            }
            assets = samples["hr_assets_dir"][0]
        elif recipe_id == "form_collect_flow":
            inputs = {"word_forms": [str(p) for p in samples["form_word_files"]]}
            assets = None
        else:
            raise HTTPException(status_code=400, detail="仅支持一键试跑内置 3 套示例配方")

        return jm.submit(
            sb,
            f"pipeline.{recipe_id}",
            lambda: run_pipeline(
                spec,
                inputs,
                sb,
                assets_dir=assets,
                allow_local_image_paths=False,
                restrict_paths_to_sandbox=True,
            ),
        ).model_dump()

    from office_workbench import runtime

    static_dir = Path(__file__).resolve().parent / "static"
    if not static_dir.is_dir():
        alt = runtime.get_bundle_dir() / "office_workbench" / "web" / "static"
        if alt.is_dir():
            static_dir = alt
    if static_dir.is_dir():
        app.mount("/static", StaticFiles(directory=str(static_dir)), name="static")

        @app.get("/")
        def serve_index():
            return FileResponse(str(static_dir / "index.html"))

    return app
