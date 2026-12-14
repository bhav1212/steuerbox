import io
from pathlib import Path

import pytest
from openpyxl import load_workbook

import steuerbox as s

CONF = s.rules(Path(__file__).parents[1] / "config/2026.json")


def test_real_pdf_review_dedupe_and_exports(tmp_path):
    p = s.propose(s.example_pdf(), CONF)
    db = s.Ledger(tmp_path)
    assert (p.category, p.cents, p.day) == ("Fortbildung", 11900, "2026-09-08")
    assert db.add(p) and not db.add(p)
    csv, xlsx, md = s.exports(db.rows(), CONF)
    assert "119.00" not in csv and "Review date" in md
    db.confirm(p.key, p.day, "118,99", p.category, False, CONF)
    csv, xlsx, md = s.exports(s.Ledger(tmp_path).rows(), CONF)
    assert "Anlage N,Fortbildung,118.99" in csv and "professional connection" in md
    assert load_workbook(io.BytesIO(xlsx))["Gross amounts"]["C2"].value == 118.99


def test_ambiguous_receipt_not_silently_counted(monkeypatch, tmp_path):
    monkeypatch.setattr(
        s,
        "extract",
        lambda _: "Monitor und Seminar. Gesamtbetrag: 41,00 EUR. Zu zahlen: 19,00 EUR.",
    )
    p = s.propose(b"demo", CONF)
    assert p.day == "" and p.cents is None and p.category == "Unclassified"
    db = s.Ledger(tmp_path)
    db.add(p)
    with pytest.raises(ValueError):
        db.confirm(p.key, "2025-01-01", "1,00", "Fortbildung", True, CONF)
    assert not db.rows()[0]["confirmed"]


def test_refunds_and_year_boundaries(tmp_path):
    db = s.Ledger(tmp_path)
    for yr, cents in [(2025, 200), (2026, -199)]:
        db.add(s.Proposal(str(yr), f"{yr}-01-01", cents, "Fortbildung", "fixture"))
        db.confirm(
            str(yr),
            f"{yr}-01-01",
            ("2,00" if yr == 2025 else "-1,99"),
            "Fortbildung",
            True,
            {**CONF, "year": yr},
        )
    assert (
        "-1.99" in s.exports(db.rows(), CONF)[0]
        and "2.00" not in s.exports(db.rows(), CONF)[0]
    )


def test_model_never_receives_text_without_hosted_opt_ins(monkeypatch):
    monkeypatch.setenv("TAX_MODEL", "openai/example")
    monkeypatch.delenv("TAX_ALLOW_HOSTED", raising=False)
    with pytest.raises(ValueError, match="opt-ins"):
        s.suggest_model("invented", CONF, True)


def test_duplicate_hint_preserves_distinct_receipts(tmp_path):
    from dataclasses import replace

    db = s.Ledger(tmp_path)
    original = s.propose(s.example_pdf(), CONF)
    assert db.add(original)
    assert not s.possible_duplicates(db.rows())
    assert db.add(replace(original, key="b" * 64))
    rows = db.rows()
    assert s.possible_duplicates(rows) == {original.key, "b" * 64}
    assert len(db.rows()) == 2


def test_duplicate_hint_needs_both_fields_and_distinct_ids():
    rows = [
        dict(id=str(i), day=day, cents=cents)
        for i, (day, cents) in enumerate(
            [
                ("", 20),
                ("", 20),
                ("2026-01-01", None),
                ("2026-01-01", None),
                ("2026-01-01", 20),
                ("2026-01-02", 20),
                ("2026-01-02", 21),
            ]
        )
    ]
    assert not s.possible_duplicates(rows + rows)
