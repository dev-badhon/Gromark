import sqlite3
from pathlib import Path

DB_PATH = Path(__file__).parent / "inventory.db"

SAMPLE_PRODUCTS = [
    ("Organic Whole Milk (1L)", "Dairy", 2.10, 3.49, 40, "liters"),
    ("Sourdough Bread", "Bakery", 1.80, 3.99, 25, "pieces"),
    ("Honeycrisp Apples (1kg)", "Produce", 2.50, 4.49, 60, "kg"),
    ("Free-Range Eggs (12ct)", "Dairy", 2.80, 4.99, 35, "packs"),
    ("Basmati Rice (2kg)", "Pantry", 3.40, 5.99, 50, "kg"),
    ("Extra Virgin Olive Oil (500ml)", "Pantry", 5.50, 9.49, 20, "liters"),
    ("Chicken Breast (500g)", "Meat", 3.75, 6.49, 30, "kg"),
    ("Fresh Spinach (250g)", "Produce", 1.20, 2.49, 45, "g"),
]


def seed_products(db_path: Path = DB_PATH) -> None:
    """Insert sample grocery products into the products table."""
    with sqlite3.connect(db_path) as conn:
        conn.executemany(
            """
            INSERT INTO products (
                product_name,
                category,
                purchase_price,
                selling_price,
                current_stock,
                unit
            )
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            SAMPLE_PRODUCTS,
        )
        conn.commit()
        rows = conn.execute(
            "SELECT id, product_name, category, purchase_price, selling_price, current_stock, unit FROM products"
        ).fetchall()

    print(f"Inserted {len(SAMPLE_PRODUCTS)} sample products. Total rows in products: {len(rows)}")
    for row in rows:
        print(row)


if __name__ == "__main__":
    seed_products()
