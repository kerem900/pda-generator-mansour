"""Fetch EUR/USD and USD/TRY from the Turkish Central Bank (TCMB) archive."""
import urllib.request
import xml.etree.ElementTree as ET
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP


def _dec(text):
    if text is None or str(text).strip() == "":
        return None
    return Decimal(str(text).strip().replace(",", "."))


def fetch_tcmb_rates(reference_date=None, max_lookback_days=10):
    start = (reference_date or date.today()) - timedelta(days=1)
    last_error = None
    for offset in range(max_lookback_days + 1):
        rate_date = start - timedelta(days=offset)
        url = f"https://www.tcmb.gov.tr/kurlar/{rate_date:%Y%m}/{rate_date:%d%m%Y}.xml"
        try:
            with urllib.request.urlopen(url, timeout=10) as response:
                xml_data = response.read()
            root = ET.fromstring(xml_data)
            currencies = {node.attrib.get("CurrencyCode"): node for node in root.findall("Currency")}
            usd = currencies.get("USD")
            eur = currencies.get("EUR")
            if usd is None or eur is None:
                raise ValueError("USD/EUR kuru XML icinde bulunamadi.")

            usd_try = _dec(usd.findtext("ForexBuying")) or _dec(usd.findtext("ForexSelling"))
            eur_try = _dec(eur.findtext("ForexBuying")) or _dec(eur.findtext("ForexSelling"))
            eur_usd = _dec(eur.findtext("CrossRateOther"))
            if eur_usd is None and usd_try and eur_try:
                eur_usd = eur_try / usd_try
            if usd_try is None or eur_usd is None:
                raise ValueError("TCMB XML icinden gerekli kur degerleri okunamadi.")

            return {
                "date": rate_date,
                "usd_try": usd_try.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP),
                "eur_usd": eur_usd.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP),
            }
        except Exception as exc:
            last_error = exc
    raise RuntimeError(f"TCMB kuru alinamadi: {last_error}")
