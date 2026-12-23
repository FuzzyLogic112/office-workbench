from __future__ import annotations

from fastapi import APIRouter, HTTPException, Request
from fastapi.responses import FileResponse

from office_workbench.web.jobs import JobManager

router = APIRouter(prefix="/api/runs", tags=["runs"])


@router.get("")
def api_list_runs(request: Request, limit: int = 100):
    jm: JobManager = request.app.state.jobs
    return {"runs": [r.model_dump() for r in jm.list_all(limit=limit)]}


@router.get("/{run_id}")
def api_get_run(request: Request, run_id: str):
    jm: JobManager = request.app.state.jobs
    rep = jm.get(run_id)
    if rep is None:
        raise HTTPException(status_code=404, detail=f"未找到任务记录：{run_id}")
    return rep.model_dump()


@router.get("/{run_id}/download/{filename}")
def api_download_output(request: Request, run_id: str, filename: str):
    jm: JobManager = request.app.state.jobs
    fpath = jm.resolve_output_file(run_id, filename)
    return FileResponse(path=str(fpath), filename=fpath.name)


@router.get("/{run_id}/bundle.zip")
def api_download_bundle(request: Request, run_id: str):
    jm: JobManager = request.app.state.jobs
    bundle = jm.build_bundle_zip(run_id)
    return FileResponse(path=str(bundle), filename=bundle.name, media_type="application/zip")


@router.delete("/{run_id}")
def api_delete_run(request: Request, run_id: str):
    jm: JobManager = request.app.state.jobs
    deleted = jm.delete(run_id)
    if not deleted:
        raise HTTPException(status_code=404, detail="任务记录不存在")
    return {"deleted": True, "run_id": run_id}
