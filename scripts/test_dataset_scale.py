import importlib.util
from pathlib import Path


GENERATOR_PATH = Path(__file__).with_name("generate_heshanyuan_dataset.py")


def load_generator():
    spec = importlib.util.spec_from_file_location("generate_heshanyuan_dataset", GENERATOR_PATH)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def test_order_line_sample_size_is_medium_excel_scale():
    generator = load_generator()

    stores = generator.make_stores()
    menu = generator.make_menu()
    members = generator.make_members(stores)
    campaigns = generator.make_campaigns(stores)
    orders, order_lines = generator.make_sales(stores, menu, members, campaigns)

    assert 30_000 <= len(order_lines) <= 50_000, (
        f"expected 30,000-50,000 order lines, got {len(order_lines)} "
        f"from {len(orders)} orders"
    )


if __name__ == "__main__":
    test_order_line_sample_size_is_medium_excel_scale()
    print("PASS: order line sample size is within 30,000-50,000 rows")
