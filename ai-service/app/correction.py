
import numpy as np

from app.model_loader import load_model


NUM_LAYERS = 12
NUM_HEADS = 16
HEAD_DIM = 64


def generate_corrected_text(
    text: str,
    max_new_tokens: int = 128,
) -> str:
    if not text or not text.strip():
        return text

    model = load_model()

    tokenizer = model["tokenizer"]
    encoder = model["encoder"]
    decoder = model["decoder"]
    runtime = model["runtime"]

    max_length = int(runtime["max_length"])

    encoded = tokenizer(
        text,
        return_tensors="np",
        truncation=True,
        max_length=max_length,
        add_special_tokens=True,
    )

    input_ids = encoded["input_ids"].astype(np.int64)
    attention_mask = encoded["attention_mask"].astype(np.int64)

    encoder_outputs = encoder.run(
        ["last_hidden_state"],
        {
            "input_ids": input_ids,
            "attention_mask": attention_mask,
        },
    )

    encoder_hidden_states = encoder_outputs[0]

    batch_size, encoder_length = input_ids.shape

    decoder_inputs = {
        item.name for item in decoder.get_inputs()
    }

    # Cache rỗng cho lần giải mã đầu tiên.
    empty_cache = np.zeros(
        (batch_size, NUM_HEADS, 0, HEAD_DIM),
        dtype=np.float32,
    )

    past_key_values = {}

    for layer in range(NUM_LAYERS):
        for attention in ("decoder", "encoder"):
            for kind in ("key", "value"):
                name = (
                    f"past_key_values.{layer}."
                    f"{attention}.{kind}"
                )
                past_key_values[name] = empty_cache

    decoder_start_token_id = int(
        runtime["decoder_start_token_id"]
    )
    eos_token_id = int(runtime["eos_token_id"])

    current_input_ids = np.array(
        [[decoder_start_token_id]],
        dtype=np.int64,
    )

    generated_ids = []

    encoder_cache = {}
    decoder_cache = {}

    output_names = [
        item.name for item in decoder.get_outputs()
    ]

    token_limit = min(
        max(1, max_new_tokens),
        max_length,
    )

    for step in range(token_limit):
        use_cache = step > 0

        feeds = {
            "encoder_attention_mask": attention_mask,
            "encoder_hidden_states": encoder_hidden_states,
            "input_ids": current_input_ids,
            "use_cache_branch": np.array(
                [use_cache],
                dtype=np.bool_,
            ),
        }

        if use_cache:
            feeds.update(encoder_cache)
            feeds.update(decoder_cache)
        else:
            feeds.update(past_key_values)

        outputs = decoder.run(output_names, feeds)

        output_map = dict(zip(output_names, outputs))

        logits = output_map["logits"]

        next_token_id = int(
            np.argmax(logits[0, -1, :])
        )

        if next_token_id == eos_token_id:
            break

        generated_ids.append(next_token_id)

        if not use_cache:
            # Chỉ lấy encoder cache từ lần chạy đầu tiên.
            for name, value in output_map.items():
                if name.startswith("present.") and ".encoder." in name:
                    past_name = name.replace(
                        "present.",
                        "past_key_values.",
                        1,
                    )
                    encoder_cache[past_name] = value

        # Cập nhật decoder cache từ lần chạy hiện tại.
        for name, value in output_map.items():
            if name.startswith("present.") and ".decoder." in name:
                past_name = name.replace(
                    "present.",
                    "past_key_values.",
                    1,
                )
                decoder_cache[past_name] = value

        current_input_ids = np.array(
            [[next_token_id]],
            dtype=np.int64,
        )

    return tokenizer.decode(
        generated_ids,
        skip_special_tokens=True,
        clean_up_tokenization_spaces=False,
    ).strip()
