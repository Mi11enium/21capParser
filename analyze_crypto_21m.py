from __future__ import annotations

import argparse
import concurrent.futures
import logging
import tempfile
import time
from io import StringIO
from pathlib import Path
from urllib.parse import urlparse

import pandas as pd
import requests
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter


DEFAULT_OUTPUT = Path("crypto_analysis_21m.xlsx")
DEFAULT_LIMIT = 100
DEFAULT_DELAY = 1.0
DEFAULT_WORKERS = 6
TWENTY_ONE_MILLION = 21_000_000
COINGECKO_MARKETS_URL = "https://api.coingecko.com/api/v3/coins/markets"
CRYPTO_DATA_DOWNLOAD_BASE_URL = "https://www.cryptodatadownload.com/cdd"
DEFAULT_REQUEST_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9",
}
LOGO_HEADER = "Logo"


def configure_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def fetch_top_cryptos(limit: int) -> list[dict[str, object]]:
    logging.info("Downloading top %d cryptocurrencies from CoinGecko", limit)
    params = {
        "vs_currency": "usd",
        "order": "market_cap_desc",
        "per_page": min(limit, 250),
        "page": 1,
        "price_change_percentage": "1y",
    }
    with requests.Session() as session:
        session.headers.update(DEFAULT_REQUEST_HEADERS)
        response = safe_get(session, COINGECKO_MARKETS_URL, params)
        data = response.json()
    if not isinstance(data, list):
        raise ValueError("CoinGecko markets response is not a list")
    return data[:limit]


def summarize_monthly_volumes(volumes: list[list[float]]) -> tuple[int | None, int | None]:
    if not volumes:
        return None, None

    df = pd.DataFrame(volumes, columns=["timestamp", "volume"])
    df["timestamp"] = pd.to_datetime(df["timestamp"], unit="ms")
    df["month"] = df["timestamp"].dt.to_period("M")
    monthly = df.groupby("month")["volume"].sum().sort_index()
    if monthly.empty:
        return None, None

    last_year = monthly.tail(12)
    last_three_years = monthly.tail(36)

    min_value = int(round(last_year.min())) if not last_year.empty else None
    if last_three_years.empty:
        avg_5_min = None
    else:
        smallest_five = last_three_years.nsmallest(5)
        avg_5_min = int(round(smallest_five.mean())) if not smallest_five.empty else None

    return min_value, avg_5_min


def safe_get(session: requests.Session, url: str, params: dict[str, object]) -> requests.Response:
    retries = 5
    for attempt in range(retries):
        response = session.get(url, params=params, timeout=30)
        if response.status_code == 200:
            return response
        if response.status_code in {429, 401, 502, 503, 504}:
            delay = 5 * (attempt + 1)
            logging.warning(
                "CoinGecko temporary error %s for %s (attempt %d/%d), sleeping %d seconds",
                response.status_code,
                url,
                attempt + 1,
                retries,
                delay,
            )
            time.sleep(delay)
            continue
        response.raise_for_status()
    response.raise_for_status()


def fetch_crypto_volume_history_csv(symbol: str, session: requests.Session) -> list[list[float]]:
    symbol_upper = symbol.upper()
    for suffix in ["USDT", "BUSD"]:
        csv_url = f"{CRYPTO_DATA_DOWNLOAD_BASE_URL}/Binance_{symbol_upper}{suffix}_d.csv"
        try:
            response = session.get(csv_url, timeout=30)
        except requests.RequestException as exc:
            logging.warning("Failed to fetch CSV for %s from %s: %s", symbol_upper, csv_url, exc)
            continue

        if response.status_code != 200:
            logging.debug("CSV not found for %s at %s (%s)", symbol_upper, csv_url, response.status_code)
            continue

        try:
            df = pd.read_csv(StringIO(response.text), skiprows=1)
        except Exception as exc:
            logging.warning("Failed to parse CSV for %s from %s: %s", symbol_upper, csv_url, exc)
            continue

        if "Date" not in df.columns or "Volume USDT" not in df.columns:
            logging.warning("CSV for %s from %s has unexpected columns", symbol_upper, csv_url)
            continue

        df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
        df["Volume USDT"] = pd.to_numeric(df["Volume USDT"], errors="coerce")
        df = df.dropna(subset=["Date", "Volume USDT"])

        if df.empty:
            continue

        df = df.sort_values(by="Date")
        return [[int(date.timestamp()) * 1000, float(volume)] for date, volume in zip(df["Date"], df["Volume USDT"])]

    logging.warning("No open CSV volume source found for %s", symbol_upper)
    return []


def fetch_crypto_market_chart(crypto_symbol: str, session: requests.Session) -> list[list[float]]:
    logging.info("Downloading open CSV volume history for %s", crypto_symbol)
    return fetch_crypto_volume_history_csv(crypto_symbol, session)


def fetch_logo_image(logo_url: str, coin_symbol: str, temp_dir: Path) -> Path | None:
    if not logo_url:
        return None
    try:
        response = requests.get(logo_url, timeout=20)
        response.raise_for_status()
    except Exception as exc:
        logging.warning("Logo download failed for %s: %s", coin_symbol, exc)
        return None

    parsed = urlparse(logo_url)
    extension = Path(parsed.path).suffix.lower() or ".png"
    if extension not in {".png", ".jpg", ".jpeg"}:
        extension = ".png"

    safe_path = temp_dir / f"{coin_symbol}{extension}"
    safe_path.write_bytes(response.content)
    return safe_path


def build_crypto_row(crypto: dict[str, object], monthly_volumes: list[list[float]]) -> dict[str, object | float | None]:
    min_monthly, avg_5_min_monthly = summarize_monthly_volumes(monthly_volumes)
    market_cap = crypto.get("market_cap")
    current_price = crypto.get("current_price")
    price_change_1y = crypto.get("price_change_percentage_1y_in_currency")
    max_supply = crypto.get("max_supply")

    if current_price is not None and max_supply is not None and max_supply > 0:
        price_at_21m = float(current_price) * float(max_supply) / TWENTY_ONE_MILLION
    elif market_cap is not None:
        price_at_21m = float(market_cap) / TWENTY_ONE_MILLION
    else:
        price_at_21m = None

    return {
        LOGO_HEADER: None,
        "Name": crypto.get("name"),
        "Symbol": crypto.get("symbol").upper() if crypto.get("symbol") else None,
        "Price USD": int(round(current_price)) if current_price is not None else None,
        "Market Cap USD": int(round(market_cap)) if market_cap is not None else None,
        "Min Monthly Volume 1Y (USD millions)": int(round(min_monthly / 1_000_000)) if min_monthly is not None else None,
        "Avg 5 Min Monthly Volume 3Y (USD millions)": int(round(avg_5_min_monthly / 1_000_000)) if avg_5_min_monthly is not None else None,
        "1Y Price Change (%)": int(round(price_change_1y)) if price_change_1y is not None else None,
        "Price @ 21M Coins USD": int(round(price_at_21m)) if price_at_21m is not None else None,
        "Logo URL": crypto.get("image"),
    }


def _fetch_crypto_with_delay(crypto: dict[str, object], delay: float, session: requests.Session) -> dict[str, object | float | None]:
    try:
        symbol = crypto.get("symbol", "")
        volumes = fetch_crypto_market_chart(symbol, session)
        return build_crypto_row(crypto, volumes)
    finally:
        if delay > 0:
            time.sleep(delay)


def fetch_crypto_data(
    cryptos: list[dict[str, object]],
    delay: float,
    workers: int,
    temp_logo_dir: Path,
) -> tuple[pd.DataFrame, dict[int, Path]]:
    rows: list[dict[str, object | float | None]] = []
    logo_paths: dict[int, Path] = {}

    logging.info("Fetching crypto data with %d workers", workers)
    with requests.Session() as session:
        session.headers.update(DEFAULT_REQUEST_HEADERS)
        with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as executor:
            future_to_symbol = {
                executor.submit(_fetch_crypto_with_delay, crypto, delay, session): crypto.get("symbol", "unknown")
                for crypto in cryptos
            }
            for count, future in enumerate(concurrent.futures.as_completed(future_to_symbol), start=1):
                symbol = future_to_symbol[future]
                try:
                    row = future.result()
                    rows.append(row)
                    logging.info("Finished %s (%d/%d)", symbol, count, len(cryptos))
                except Exception as exc:
                    logging.warning("Skipping %s due to error: %s", symbol, exc)

    df_all = pd.DataFrame(rows)
    if not df_all.empty and "Avg 5 Min Monthly Volume 3Y (USD millions)" in df_all.columns:
        df_all = df_all.sort_values(by=["Avg 5 Min Monthly Volume 3Y (USD millions)"], ascending=False, na_position="last")
        df_all.reset_index(drop=True, inplace=True)

    if df_all.empty:
        return df_all, logo_paths

    logging.info("Downloading crypto logos with %d workers", workers)
    with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as executor:
        future_to_index: dict[concurrent.futures.Future[Path | None], int] = {}
        for idx, row in df_all.iterrows():
            logo_url = row.get("Logo URL")
            if logo_url:
                future = executor.submit(fetch_logo_image, str(logo_url), row["Symbol"], temp_logo_dir)
                future_to_index[future] = idx + 2

        for future in concurrent.futures.as_completed(future_to_index):
            row_idx = future_to_index[future]
            try:
                logo_path = future.result()
                if logo_path:
                    logo_paths[row_idx] = logo_path
            except Exception as exc:
                logging.warning("Skipping logo at row %d due to error: %s", row_idx, exc)

    return df_all, logo_paths


def _apply_number_formats(worksheet, df: pd.DataFrame, column_formats: dict[str, str]) -> None:
    last_row = len(df) + 1
    for column_name, number_format in column_formats.items():
        if column_name not in df.columns:
            continue
        col_letter = get_column_letter(df.columns.get_loc(column_name) + 1)
        for row in worksheet[f"{col_letter}2:{col_letter}{last_row}"]:
            if row[0].value is not None:
                row[0].number_format = number_format


def save_to_excel(df: pd.DataFrame, output_path: Path, logo_positions: dict[int, Path]) -> None:
    output_path = output_path.expanduser().resolve()
    sheet_name = "Crypto Analysis"

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        workbook = writer.book
        worksheet = writer.sheets[sheet_name]

        for col_idx, column in enumerate(df.columns, 1):
            column_letter = get_column_letter(col_idx)
            max_length = max(
                df[column].astype(str).map(len).max() if not df[column].isnull().all() else 0,
                len(column),
            )
            worksheet.column_dimensions[column_letter].width = min(max_length + 4, 50)

        logo_supported = True
        for row_idx in range(2, len(df) + 2):
            if row_idx in logo_positions and logo_supported:
                image_path = logo_positions[row_idx]
                try:
                    image = XLImage(str(image_path))
                except ImportError:
                    logging.warning("Pillow is not installed; skipping logo insertion.")
                    logo_supported = False
                    continue
                image.width = 32
                image.height = 32
                worksheet.add_image(image, f"A{row_idx}")
                worksheet.row_dimensions[row_idx].height = 28

        _apply_number_formats(
            worksheet,
            df,
            {
                "Price USD": "#,##0.00",
                "Market Cap USD": "#,##0",
                "Min Monthly Volume 1Y (USD millions)": "#,##0",
                "Avg 5 Min Monthly Volume 3Y (USD millions)": "#,##0",
                "1Y Price Change (%)": "#,##0.00\\%",
                "Price @ 21M Coins USD": "#,##0.00",
            },
        )

    logging.info("Saved crypto analysis to %s", output_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Analyze top cryptocurrencies and calculate a hypothetical price with 21 million coins outstanding."
    )
    parser.add_argument("--limit", type=int, default=DEFAULT_LIMIT, help="Number of top cryptocurrencies to process.")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="Output Excel file path.")
    parser.add_argument("--delay", type=float, default=DEFAULT_DELAY, help="Seconds to wait between market chart requests per worker.")
    parser.add_argument("--workers", type=int, default=DEFAULT_WORKERS, help="Number of parallel worker threads for market chart and logo requests.")
    return parser.parse_args()


def main() -> None:
    configure_logging()
    args = parse_args()

    if args.limit < 1 or args.limit > 250:
        raise ValueError("Limit should be between 1 and 250.")
    if args.workers < 1 or args.workers > 32:
        raise ValueError("Workers should be between 1 and 32.")

    cryptos = fetch_top_cryptos(args.limit)
    with tempfile.TemporaryDirectory(prefix="crypto_logos_") as logo_dir_name:
        temp_logo_dir = Path(logo_dir_name)
        df, logo_positions = fetch_crypto_data(cryptos, args.delay, args.workers, temp_logo_dir)
        save_to_excel(df, args.output, logo_positions)


if __name__ == "__main__":
    main()
