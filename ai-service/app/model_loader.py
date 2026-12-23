
import json
from functools import lru_cache
from pathlib import Path

import onnxruntime as ort
from transformers.models.phobert.tokenization_phobert import (
    PhobertTokenizer,
)


BASE_DIR = Path(__file__).resolve().parent.parent
MODEL_DIR = BASE_DIR / "models" / "vietnamese-correction-int8"


def create_session(model_path: Path) -> ort.InferenceSession:
    if not model_path.is_file():
        raise FileNotFoundError(
            f"Không tìm thấy model: {model_path}"
        )

    options = ort.SessionOptions()
    options.intra_op_num_threads = 2
    options.inter_op_num_threads = 1
    options.execution_mode = ort.ExecutionMode.ORT_SEQUENTIAL
    options.graph_optimization_level = (
        ort.GraphOptimizationLevel.ORT_ENABLE_ALL
    )

    return ort.InferenceSession(
        str(model_path),
        sess_options=options,
        providers=["CPUExecutionProvider"],
    )


@lru_cache(maxsize=1)
def load_model():
    required_files = [
        MODEL_DIR / "runtime.json",
        MODEL_DIR / "vocab.txt",
        MODEL_DIR / "bpe.codes",
        MODEL_DIR / "encoder_model.onnx",
        MODEL_DIR / "decoder_model_merged.onnx",
    ]

    for path in required_files:
        if not path.is_file():
            raise FileNotFoundError(
                f"Thiếu file mô hình: {path}"
            )

    runtime = json.loads(
        (MODEL_DIR / "runtime.json").read_text(
            encoding="utf-8"
        )
    )

    tokenizer = PhobertTokenizer(
        vocab_file=str(MODEL_DIR / "vocab.txt"),
        merges_file=str(MODEL_DIR / "bpe.codes"),
    )

    encoder = create_session(
        MODEL_DIR / "encoder_model.onnx"
    )

    decoder = create_session(
        MODEL_DIR / "decoder_model_merged.onnx"
    )

    if len(tokenizer) != decoder.get_outputs()[0].shape[-1]:
        raise RuntimeError(
            "Kích thước tokenizer không khớp vocabulary ONNX."
        )

    return {
        "tokenizer": tokenizer,
        "encoder": encoder,
        "decoder": decoder,
        "runtime": runtime,
    }
