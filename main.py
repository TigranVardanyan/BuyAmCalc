import argparse
import sys

import requests
import pandas as pd


def fetch_order_details(token: str, order_number: str) -> dict:
    """Fetch order details from the API."""
    url = f'https://api.buy.am/user/profile/order/details?orderNumber={order_number}'
    headers = {'Authorization': f'Bearer {token}'}
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    data = resp.json()
    if data.get('code') != 200:
        raise RuntimeError(f"API returned non-200 code: {data.get('code')}")
    return data['data']


def extract_products(order_data: dict) -> list[dict]:
    """Flatten out all products from every supplier into a list of dicts."""
    products = []
    for supplier in order_data.get('suppliers', []):
        for prod in supplier.get('products', []):
            products.append({
                'name': prod.get('name', '') + " ",
                'price': prod.get('price', 0)
            })
    return products


def save_to_excel(products: list[dict], output_path: str) -> None:
    """Save list of products to an Excel file."""
    df = pd.DataFrame(products)
    df.to_excel(output_path, index=False)


def main():
    parser = argparse.ArgumentParser(
        description="Fetch an order's products from buy.am and export to Excel"
    )
    parser.add_argument(
        '--token',
        help="Bearer token for API authorization"
    )
    parser.add_argument(
        '--order-number',
        default='1251565',
        help="Order number to fetch (default: 1251565)"
    )
    parser.add_argument(
        '--output',
        default='products.xlsx',
        help="Output Excel file path (default: products.xlsx)"
    )
    args = parser.parse_args()

    try:
        order_data = fetch_order_details(args.token, args.order_number)
    except Exception as e:
        print(f"Error fetching order: {e}", file=sys.stderr)
        sys.exit(1)

    output = [{
        "name": "Ընդհանուր",
        "price": order_data['amount']
    }, {
        "name": "Առաքում",
        "price": order_data['shippingAmount']
    }, {
        "name": "Բացակա",
        "price": "0"
    }]
    output.extend(extract_products(order_data))

    if not output:
        print("No products found in this order.", file=sys.stderr)
        sys.exit(1)

    save_to_excel(output, args.output)
    print(f"Exported {len(output)} line to '{args.output}'")


if __name__ == '__main__':
    main()


