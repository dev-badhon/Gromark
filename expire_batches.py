"""Daily automated task to write off expired active batches and log Stock Adjustments."""

from app import auto_write_off_expired_batches, get_today_date


def main() -> None:
    today = get_today_date()
    processed = auto_write_off_expired_batches(target_date=today)
    if not processed:
        print(f"[{today}] No active expired batches found.")
        return

    print(f"[{today}] Automatically wrote off {len(processed)} expired batch(es):")
    for item in processed:
        print(
            f"  - {item['product_name']} [Batch: {item['batch_number']}] "
            f"(expired {item['expiry_date']}): -{item['deducted_qty']} {item['unit']} -> Reason: Expired"
        )


if __name__ == "__main__":
    main()
