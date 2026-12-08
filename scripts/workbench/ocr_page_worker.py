"""Run in the optional Paddle environment, one image only, bounded memory, offline models."""

import sys, os, json
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from workbench.limits import memory_limit


def main():
    if not memory_limit(4096):
        raise RuntimeError("Cannot enforce OCR memory ceiling; OCR stopped")
    image, models, output = sys.argv[1:4]
    os.environ["PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK"] = "True"
    os.environ["OMP_NUM_THREADS"] = "1"
    from paddleocr import PaddleOCR

    engine = PaddleOCR(
        text_detection_model_name="PP-OCRv5_server_det",
        text_detection_model_dir=str(Path(models) / "PP-OCRv5_server_det"),
        text_recognition_model_name="PP-OCRv5_server_rec",
        text_recognition_model_dir=str(Path(models) / "PP-OCRv5_server_rec"),
        use_doc_orientation_classify=False,
        use_doc_unwarping=False,
        use_textline_orientation=False,
        device="cpu",
        enable_mkldnn=False,
        cpu_threads=2,
        text_recognition_batch_size=1,
    )
    result = []
    import numpy as np
    from PIL import Image

    with Image.open(image) as im:
        pixels = np.array(im.convert("RGB"))[:, :, ::-1].copy()
    for page in engine.predict_iter(pixels):
        payload = page.json if hasattr(page, "json") else page
        payload = payload.get("res", payload)
        for i, text in enumerate(payload.get("rec_texts", [])):
            scores = payload.get("rec_scores", [])
            boxes = payload.get("rec_boxes", [])
            box = boxes[i] if i < len(boxes) else None
            if hasattr(box, "tolist"):
                box = box.tolist()
            result.append(
                {
                    "text": text,
                    "confidence": float(scores[i]) if i < len(scores) else None,
                    "bbox": box,
                }
            )
    Path(output).write_text(json.dumps(result, ensure_ascii=False), encoding="utf8")


if __name__ == "__main__":
    main()
