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
import yfinance as yf
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter

DEFAULT_OUTPUT = Path("smallcap1000_analysis_21m.xlsx")
DEFAULT_LIMIT = 1000
DEFAULT_DELAY = 1.0
DEFAULT_WORKERS = 25
TWENTY_ONE_MILLION = 21_000_000
WIKI_SP1000_URLS = [
    "https://en.wikipedia.org/wiki/List_of_S%26P_400_companies",
    "https://en.wikipedia.org/wiki/List_of_S%26P_600_companies",
]
LOGO_HEADER = "Logo"


def configure_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def normalize_ticker(symbol: str) -> str:
    return symbol.replace(".", "-").upper()


def fetch_sp1000_tickers(limit: int) -> list[str]:
    logging.info("Downloading S&P 1000 component lists from Wikipedia")
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9",
    }

    symbol_set: set[str] = set()
    tickers: list[str] = []

    for url in WIKI_SP1000_URLS:
        response = requests.get(url, headers=headers, timeout=30)
        response.raise_for_status()

        html_io = StringIO(response.text)
        tables = pd.read_html(html_io)
        if not tables:
            raise ValueError(f"Unable to parse table from {url}")

        table = next((table for table in tables if "Symbol" in table.columns), None)
        if table is None:
            raise ValueError(f"Expected a 'Symbol' column in the Wikipedia table at {url}")

        for symbol in table["Symbol"].tolist():
            normalized = normalize_ticker(str(symbol))
            if normalized not in symbol_set:
                symbol_set.add(normalized)
                tickers.append(normalized)

    return tickers[:limit]


def get_operating_cash_flow_average(ticker: yf.Ticker) -> float | None:
    cashflow = ticker.cashflow
    if cashflow is None or cashflow.empty:
        return None

    normalized_index = [str(idx).lower() for idx in cashflow.index]
    candidates = [idx for idx in normalized_index if "operating" in idx and "cash" in idx]
    if not candidates:
        return None

    cash_row = cashflow.iloc[normalized_index.index(candidates[0])]
    values = cash_row.dropna().astype(float)
    if values.empty:
        return None

    return float(values.head(5).mean())


def get_price_change_one_year(ticker: yf.Ticker) -> float | None:
    history = ticker.history(period="1y", interval="1d", auto_adjust=False)
    if history is None or history.shape[0] < 2:
        return None

    closes = history["Close"].dropna()
    if closes.shape[0] < 2 or closes.iloc[0] == 0:
        return None

    return float((closes.iloc[-1] - closes.iloc[0]) / closes.iloc[0] * 100)


def fetch_logo_image(logo_url: str, ticker_symbol: str, temp_dir: Path) -> Path | None:
    if not logo_url:
        return None

    try:
        response = requests.get(logo_url, timeout=20)
        response.raise_for_status()
    except Exception as exc:
        logging.warning("Logo download failed for %s: %s", ticker_symbol, exc)
        return None

    content_type = response.headers.get("Content-Type", "").lower()
    if "svg" in content_type:
        logging.debug("Skipping unsupported SVG logo for %s", ticker_symbol)
        return None

    parsed = urlparse(logo_url)
    extension = Path(parsed.path).suffix.lower()
    if extension not in {".png", ".jpg", ".jpeg"}:
        if "png" in content_type:
            extension = ".png"
        elif "jpeg" in content_type or "jpg" in content_type:
            extension = ".jpg"
        else:
            extension = ".png"

    safe_path = temp_dir / f"{ticker_symbol}{extension}"
    safe_path.write_bytes(response.content)
    return safe_path


def build_company_row(ticker_symbol: str) -> dict[str, object | float | None]:
    ticker = yf.Ticker(ticker_symbol)
    info = ticker.get_info()

    market_cap = info.get("marketCap")
    current_price = info.get("currentPrice") or info.get("regularMarketPrice")
    if market_cap is None and current_price is not None:
        shares = info.get("sharesOutstanding")
        if shares:
            market_cap = float(current_price) * float(shares)

    avg_op_cash_flow = get_operating_cash_flow_average(ticker)
    price_change_1y_pct = get_price_change_one_year(ticker)
    price_at_21m = float(market_cap) / TWENTY_ONE_MILLION if market_cap else None

    shares_outstanding = info.get("sharesOutstanding")
    cash_flow_share_coefficient = None
    if avg_op_cash_flow is not None and shares_outstanding:
        try:
            cash_flow_share_coefficient = float(avg_op_cash_flow) / float(shares_outstanding)
        except (ValueError, TypeError):
            cash_flow_share_coefficient = None

    return {
        LOGO_HEADER: None,
        "Company": info.get("longName") or info.get("shortName") or ticker_symbol,
        "Ticker": ticker_symbol,
        "Price USD": float(current_price) if current_price is not None else None,
        "Market Cap USD": float(market_cap) if market_cap is not None else None,
        "Avg Op. Cash Flow 5Y (USD millions)": float(avg_op_cash_flow) / 1_000_000 if avg_op_cash_flow is not None else None,
        "Cash Flow / Share Coefficient": float(cash_flow_share_coefficient) if cash_flow_share_coefficient is not None else None,
        "1Y Price Change (%)": float(price_change_1y_pct) if price_change_1y_pct is not None else None,
        "Price @ 21M Shares USD": float(price_at_21m) if price_at_21m is not None else None,
        "Logo URL": info.get("logo_url"),
    }


def _fetch_row_with_delay(ticker_symbol: str, delay: float) -> dict[str, object | float | None]:
    try:
        return build_company_row(ticker_symbol)
    finally:
        if delay > 0:
            time.sleep(delay)


def fetch_companies_data(
    tickers: list[str],
    delay: float,
    workers: int,
    temp_logo_dir: Path,
) -> tuple[pd.DataFrame, dict[int, Path]]:
    rows: list[dict[str, object | float | None]] = []
    logo_paths: dict[int, Path] = {}

    logging.info("Fetching company data with %d workers", workers)
    with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as executor:
        future_to_ticker = {
            executor.submit(_fetch_row_with_delay, ticker_symbol, delay): ticker_symbol
            for ticker_symbol in tickers
        }
        for count, future in enumerate(concurrent.futures.as_completed(future_to_ticker), start=1):
            ticker_symbol = future_to_ticker[future]
            try:
                row = future.result()
                rows.append(row)
                logging.info("Finished %s (%d/%d)", ticker_symbol, count, len(tickers))
            except Exception as exc:
                logging.warning("Skipping %s due to error: %s", ticker_symbol, exc)

    df_all = pd.DataFrame(rows)
    df_all = df_all.sort_values(by=["Avg Op. Cash Flow 5Y (USD millions)"], ascending=False, na_position="last")
    df_all.reset_index(drop=True, inplace=True)

    if rows:
        logging.info("Downloading logos with %d workers", workers)
        with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as executor:
            future_to_index: dict[concurrent.futures.Future[Path | None], int] = {}
            for idx, row in df_all.iterrows():
                logo_url = row.get("Logo URL")
                if logo_url:
                    future = executor.submit(fetch_logo_image, str(logo_url), row["Ticker"], temp_logo_dir)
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
    sheet_name = "Stock Analysis"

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

        for row_idx in range(2, len(df) + 2):
            if row_idx in logo_positions:
                image_path = logo_positions[row_idx]
                image = XLImage(str(image_path))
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
                "Avg Op. Cash Flow 5Y (USD millions)": "#,##0.00",
                "Cash Flow / Share Coefficient": "#,##0.000000",
                "1Y Price Change (%)": "#,##0.00\\%",
                "Price @ 21M Shares USD": "#,##0.00",
            },
        )

    logging.info("Saved analysis to %s", output_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Analyze US mid/small-cap stocks from the S&P 1000 index and calculate the hypothetical price with 21 million shares outstanding."
    )
    parser.add_argument("--limit", type=int, default=DEFAULT_LIMIT, help="Number of top tickers to process (100-1000 recommended).")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="Output Excel file path.")
    parser.add_argument("--delay", type=float, default=DEFAULT_DELAY, help="Seconds to wait between requests per worker.")
    parser.add_argument("--workers", type=int, default=DEFAULT_WORKERS, help="Number of parallel worker threads for ticker fetching and logo downloads.")
    return parser.parse_args()


def main() -> None:
    configure_logging()
    args = parse_args()

    if args.limit < 1 or args.limit > 1000:
        raise ValueError("Limit should be between 1 and 1000.")
    if args.workers < 1 or args.workers > 32:
        raise ValueError("Workers should be between 1 and 32.")

    tickers = fetch_sp1000_tickers(args.limit)
    with tempfile.TemporaryDirectory(prefix="stock_logos_") as logo_dir_name:
        temp_logo_dir = Path(logo_dir_name)
        df, logo_positions = fetch_companies_data(tickers, args.delay, args.workers, temp_logo_dir)
        save_to_excel(df, args.output, logo_positions)


if __name__ == "__main__":
    main()
