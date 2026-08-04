from __future__ import annotations
from pathlib import Path
import random
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from PIL import Image, ImageDraw

MARK="SYNTHETIC TEST DATA — NOT REAL PROCESS DATA"
CASES=["clean_table","multi_sheet","multi_block","key_value_recipe","step_recipe_long_text","header_measurement","recipe_measurement_regions","ftv_example","vb_example","unknown_example","ftv_vb_mixed","bilingual","merged_cells","multi_level_header","unit_variants","missing_outliers","synonyms","typos","duplicate_fields","recipe_versions","with_image","free_form","versioned_same_name_v1","versioned_same_name_v2","sparse_research"]

def _rows(ws, process="Unknown", count=4):
    ws.append([MARK]); ws.append(["Experiment ID","Process Type","Recipe ID","Gas Flow (sccm)","Pressure (mTorr)","Top CD (nm)"])
    for i in range(count): ws.append([f"SYN-{process}-{i+1}",process,f"FAKE-{random.randint(1,9)}",random.randint(1,99),random.randint(1,99),random.randint(50,250)])

def _standardized_recipe_sample(
    output: Path,
    run_number: int,
    recipe_code: str,
    pressure: float,
    n2_flow: float,
    cd_center: float,
) -> Path:
    """Create one wholly fictional five-sheet run for same-tool Recipe comparison tests."""
    workbook = Workbook()
    main = workbook.active
    main.title = "main"
    main.append(
        [
            "node", "Experiment ID", "lot ID", "wafer ID", "part ID", "stage",
            "layer", "ope_no", "TV#", "RCP code", "purpose of RCP", "POR(start)",
            "POR(end)", "tool brand", "tool model", "tool version", "tool RCP",
            "process start time", "process end time", "tool ID", "chamber", "log", "data",
        ]
    )
    main.append(
        [
            "NODE-SYN", f"SYN-RUN-{run_number:02d}", "LOT-SYN", f"W{run_number:02d}",
            f"PART-{run_number:02d}", "STAGE-SYN", "LAYER-SYN", "OP-SYN", "TV-SYN",
            recipe_code, "FICTIONAL COMPARISON ONLY", None, None, "Synthetic Vendor",
            "Model Z", "Gen-1", "open", f"2026-01-{run_number:02d} 08:00:00",
            f"2026-01-{run_number:02d} 08:10:00", "TOOL-SYN-01", "CH-X", "open", "open",
        ]
    )
    main["Q2"].hyperlink = "#'tool RCP'!A1"
    main["V2"].hyperlink = "#log!A1"
    main["W2"].hyperlink = "#data!A1"

    model = workbook.create_sheet("tool model")
    model.append(["Synthetic model name", "Model Z"])
    model.append(["version", "Gen-1"])
    model.append(["2M Hz power range", "0-100 W"])
    model.append(["pressure range", "0-100 mTorr"])
    model.append(["N2 range", "0-200 sccm"])
    model.append(["pulsing mode", "fictional-mode"])

    recipe = workbook.create_sheet("tool RCP")
    recipe.append(["recipe:", recipe_code])
    recipe.append(
        ["step", "pressure (mTorr)", "RF 2m Hz (W)", "step type", "time (s)", "N2 (sccm)"]
    )
    recipe.append(["stabilize", pressure - 1, 20 + run_number % 3, "stab", 3, n2_flow - 2])
    recipe.append(["fictional main", pressure, 35 + run_number % 4, "time", 8, n2_flow])
    recipe.append(["complete", pressure - 2, 10, "end", 2, 0])

    log = workbook.create_sheet("log")
    log.append([f"SYN-LOG-{run_number:02d}"])
    log.append(["tool chamber", "CH-X"])
    log.append([None, "rule", "t0", "t1", "t2"])
    log.append(["pressure (mTorr)", "fictional range only", pressure - 1, pressure, pressure + 0.5])
    log.append(["temperature (C)", "fictional range only", 10, 11, 12])

    data = workbook.create_sheet("data")
    sample_ids = [f"SYN-S{run_number:02d}-{index}" for index in range(1, 5)]
    data.append([None, *sample_ids])
    data.append(["TRM", *(["SYN-TRM"] * 4)])
    data.append(["TRM RCP", *(["SYN-TRM-RCP"] * 4)])
    data.append(["Note", "x cut", "y cut", "x cut", "y cut"])
    data.append(["site", "center", "center", "edge", "edge"])
    data.append(["dist", 0, 0, 1, 1])
    data.append(["POV", 1, 1, 2, 2])
    data.append(["image no.", 1, 2, 3, 4])
    noise = (-0.6, -0.2, 0.3, 0.7)
    data.append(["WDC BCD (nm)", *[round(cd_center + value, 3) for value in noise]])
    path = output / f"standardized_run_{run_number:02d}.xlsx"
    workbook.save(path)
    return path


def generate_samples(output: Path) -> list[Path]:
    output.mkdir(parents=True,exist_ok=True); random.seed(20260717); made=[]
    for case in CASES:
        wb=Workbook(); ws=wb.active; ws.title="Synthetic Data"
        if case=="multi_sheet":
            _rows(ws); second=wb.create_sheet("Measurements"); _rows(second)
        elif case in {"multi_block","recipe_measurement_regions"}:
            ws.append([MARK]); ws.append(["Recipe ID","FAKE-R1"]); ws.append(["Pressure (mTorr)",22]); ws.append([]); ws.append([]); ws.append(["Experiment ID","Top CD (nm)","Bottom CD (nm)"]); ws.append(["SYN-1",120,140]); ws.append(["SYN-2",125,145])
        elif case=="key_value_recipe":
            for row in [[MARK],["Recipe ID","FAKE-KV"],["Recipe Version","V1"],["Gas Flow (sccm)",33],["Pressure (mTorr)",17]]: ws.append(row)
        elif case=="step_recipe_long_text":
            ws.append(["Fictional Multi-step Experiment"])
            ws.append([MARK])
            ws.append(["Recipe ID","Step","Instruction","Process Time (s)","Fake Gas","Expected Observation"])
            ws.append(["FAKE-STEP-01","Step 1","Confirm the fictional chamber is ready.\nRecord the synthetic indicator state before continuing.",12,"Fake Gas Alpha","Indicator remains blue."])
            ws.append(["FAKE-STEP-01","Step 2","Introduce the fictional input slowly, keep the placeholder valve stable, and wait until the synthetic surface indicator becomes amber.\nDo not interpret this text as a real process instruction.",25,"Fake Gas Beta","Synthetic surface becomes amber without a warning."])
            ws.append(["FAKE-STEP-01","Step 3","Hold the fictional condition, record the observation, then move to the next step only after the local checklist is complete.",18,"Fake Gas Alpha","Observation is recorded for review."])
            ws.append(["FAKE-STEP-01","Step 4","Return every fictional control to its neutral test state.\nWrite the final synthetic conclusion in the review field.",9,"None","Sequence is complete."])
        elif case=="ftv_example": _rows(ws,"FTV")
        elif case=="vb_example": _rows(ws,"VB")
        elif case=="ftv_vb_mixed": _rows(ws,"FTV/VB")
        elif case=="bilingual":
            ws.append([MARK]); ws.append(["實驗編號","Process Type","壓力 (mTorr)","Top CD (nm)"]); ws.append(["SYN-ZH-1","Unknown",12,111])
        elif case=="merged_cells":
            ws.merge_cells("A1:F1"); ws["A1"]=MARK; ws.append(["Experiment ID","Recipe ID","Pressure (mTorr)"]); ws.append(["SYN-M-1","FAKE-M",10])
        elif case=="multi_level_header":
            ws.append([MARK]); ws.append(["ID","Recipe",None,"Measurement",None]); ws.append(["Experiment ID","Gas Flow (sccm)","Pressure (mTorr)","Top CD (nm)","Bottom CD (nm)"]); ws.append(["SYN-L-1",20,30,100,120])
        elif case=="unit_variants":
            ws.append([MARK]); ws.append(["Experiment ID","Depth (nm)","Depth (um)","Time [ms]","Time (s)"]); ws.append(["SYN-U-1",1200,1.2,500,0.5])
        elif case=="missing_outliers":
            ws.append([MARK]); ws.append(["Experiment ID","Top CD (nm)","Pressure (mTorr)"]); ws.append(["SYN-O-1","N/A",10]); ws.append(["SYN-O-2","-",999999])
        elif case=="synonyms":
            ws.append([MARK]); ws.append(["Run ID","Press (mTorr)","RF Power (W)"]); ws.append(["SYN-S-1",20,30])
        elif case=="typos":
            ws.append([MARK]); ws.append(["Experimnt ID","Presure (mTorr)","Measurment"]); ws.append(["SYN-T-1",20,100])
        elif case=="duplicate_fields":
            ws.append([MARK]); ws.append(["Experiment ID","Top CD (nm)","Top CD (nm)"]); ws.append(["SYN-D-1",100,101])
        elif case=="recipe_versions":
            ws.append([MARK]); ws.append(["Recipe ID","Recipe Version","Pressure (mTorr)"]); ws.append(["FAKE-R","V1",10]); ws.append(["FAKE-R","V2",12])
        elif case=="with_image":
            _rows(ws); png=output/"_temp_synthetic.png"; image=Image.new("L",(220,140),30); draw=ImageDraw.Draw(image); draw.ellipse((50,20,170,120),fill=170); draw.text((5,5),"SYNTHETIC",fill=255); image.save(png); ws.add_image(XLImage(png),"H3")
        elif case=="free_form":
            ws.append([MARK]); ws.append(["Random narrative without schema"]); ws.append(["Alpha",17,None,"Unrelated note"]); ws.append([None,"Loose value",99])
        elif case=="sparse_research":
            ws.append([MARK]); ws.append(["Experiment ID","Rare A","Rare B","Top CD (nm)"]); ws.append(["SYN-R-1",1,None,100]); ws.append(["SYN-R-2",None,"x",None])
        else: _rows(ws)
        filename="versioned_same_name.xlsx" if case=="versioned_same_name_v1" else f"{case}.xlsx"
        if case=="versioned_same_name_v2": filename="versioned_same_name_changed.xlsx"
        path=output/filename; wb.save(path); made.append(path)
        if case=="with_image": png.unlink()
    recipes = [
        ("FAKE-RCP-A", 20.0, 40.0, 52.0),
        ("FAKE-RCP-B", 35.0, 65.0, 58.0),
        ("FAKE-RCP-C", 50.0, 90.0, 63.0),
    ]
    for run_number in range(1, 10):
        recipe_code, pressure, n2_flow, cd_center = recipes[(run_number - 1) // 3]
        jitter = (run_number % 3 - 1) * 0.8
        made.append(
            _standardized_recipe_sample(
                output,
                run_number,
                recipe_code,
                pressure + jitter,
                n2_flow + jitter * 2,
                cd_center + jitter * 0.4,
            )
        )
    (output/"corrupted.xlsx").write_text("SYNTHETIC CORRUPTED FILE",encoding="utf-8"); made.append(output/"corrupted.xlsx")
    return made

if __name__=="__main__": generate_samples(Path("sample_data"))
