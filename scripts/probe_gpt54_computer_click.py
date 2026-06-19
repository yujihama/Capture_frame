from __future__ import annotations

import argparse
import base64
import json
import math
import sys
import time
from pathlib import Path
from typing import Any

from dotenv import load_dotenv
from openai import OpenAI


def _output_item_type(item: Any) -> str:
    if isinstance(item, dict):
        return str(item.get("type") or "")
    return str(getattr(item, "type", "") or "")


def _first_computer_call(response: Any) -> Any | None:
    for item in getattr(response, "output", []):
        if _output_item_type(item) == "computer_call":
            return item
    return None


def _extract_clicks(response_payload: dict[str, Any]) -> list[dict[str, Any]]:
    clicks: list[dict[str, Any]] = []
    for item in response_payload.get("output", []):
        if item.get("type") != "computer_call":
            continue
        for action in item.get("actions") or []:
            if action.get("type") == "click":
                clicks.append(action)
        action = item.get("action") or {}
        if action.get("type") == "click":
            clicks.append(action)
    return clicks


def run_probe(
    *,
    image_path: Path,
    target_instruction: str,
    expected_x: int,
    expected_y: int,
    output_dir: Path,
    model: str,
    detail: str,
) -> dict[str, Any]:
    root = Path(__file__).resolve().parents[1]
    load_dotenv(root / ".env.local", override=False)
    load_dotenv(root / ".env", override=False)

    image_path = Path(image_path)
    if not image_path.exists():
        raise FileNotFoundError(image_path)

    output_dir.mkdir(parents=True, exist_ok=True)
    client = OpenAI()

    initial_input = (
        f"{target_instruction} Use the computer tool. "
        "Click the colored target center, not the label text."
    )
    started = time.perf_counter()
    response1 = client.responses.create(
        model=model,
        tools=[{"type": "computer"}],
        input=initial_input,
    )
    (output_dir / "turn1.json").write_text(
        json.dumps(response1.model_dump(mode="json"), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    computer_call = _first_computer_call(response1)
    if computer_call is None:
        raise RuntimeError("The first response did not contain a computer_call.")

    screenshot_b64 = base64.b64encode(image_path.read_bytes()).decode("ascii")
    response2 = client.responses.create(
        model=model,
        tools=[{"type": "computer"}],
        previous_response_id=response1.id,
        input=[
            {
                "type": "computer_call_output",
                "call_id": computer_call.call_id,
                "output": {
                    "type": "computer_screenshot",
                    "image_url": f"data:image/png;base64,{screenshot_b64}",
                    "detail": detail,
                },
            }
        ],
    )
    elapsed_ms = int(round((time.perf_counter() - started) * 1000))
    payload2 = response2.model_dump(mode="json")
    (output_dir / "turn2.json").write_text(
        json.dumps(payload2, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    clicks = _extract_clicks(payload2)
    first_click = clicks[0] if clicks else None
    if first_click:
        dx = int(first_click["x"]) - expected_x
        dy = int(first_click["y"]) - expected_y
        error_px = round(math.hypot(dx, dy), 2)
    else:
        dx = None
        dy = None
        error_px = None

    summary = {
        "model": model,
        "detail": detail,
        "image_path": str(image_path),
        "target_instruction": target_instruction,
        "expected": {"x": expected_x, "y": expected_y},
        "first_click": first_click,
        "click_count": len(clicks),
        "dx": dx,
        "dy": dy,
        "error_px": error_px,
        "elapsed_ms": elapsed_ms,
        "turn1_json": str(output_dir / "turn1.json"),
        "turn2_json": str(output_dir / "turn2.json"),
    }
    (output_dir / "summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="Probe GPT-5.4 Computer use click coordinate accuracy.")
    parser.add_argument(
        "--image",
        type=Path,
        default=Path("data/output/gpt54_coordinate_precision/run_original/plain/coordinate_case_plain.png"),
    )
    parser.add_argument(
        "--target-instruction",
        default="Click the center of the orange circular target labeled T4.",
    )
    parser.add_argument("--expected-x", type=int, default=542)
    parser.add_argument("--expected-y", type=int, default=356)
    parser.add_argument("--output-dir", type=Path, default=Path("data/output/gpt54_coordinate_precision/computer_tool_probe"))
    parser.add_argument("--model", default="gpt-5.4")
    parser.add_argument("--detail", default="original")
    args = parser.parse_args()

    try:
        summary = run_probe(
            image_path=args.image,
            target_instruction=args.target_instruction,
            expected_x=args.expected_x,
            expected_y=args.expected_y,
            output_dir=args.output_dir,
            model=args.model,
            detail=args.detail,
        )
    except Exception as exc:
        args.output_dir.mkdir(parents=True, exist_ok=True)
        (args.output_dir / "error.txt").write_text(f"{type(exc).__name__}: {exc}", encoding="utf-8")
        print(f"ERROR {type(exc).__name__}: {exc}")
        sys.exit(1)

    print(f"SUMMARY {args.output_dir / 'summary.json'}")
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
