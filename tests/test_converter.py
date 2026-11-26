"""converter.py va bot.py yordamchi funksiyalari uchun unit-testlar."""

from __future__ import annotations

import asyncio
from pathlib import Path

import pytest
from aiogram import Bot, Dispatcher
from aiohttp.test_utils import TestClient, TestServer
from docx import Document
from docx.shared import Pt

from bot import (
    build_output_filename,
    build_webhook_url,
    create_webhook_app,
    normalize_webhook_path,
    normalize_webhook_secret,
    split_message,
)
from converter import convert_docx, convert_text


class TestConvertText:
    """Oddiy matn konvertatsiyasi testlari."""

    @pytest.mark.parametrize(
        ("source", "expected"),
        [
            ("Shahar", "Şahar"),
            ("shahar", "şahar"),
            ("SHAHAR", "ŞAHAR"),
            ("SH", "Ş"),
            ("Chiroyli", "Çiroyli"),
            ("chiroyli", "çiroyli"),
            ("CHIROYLI", "ÇIROYLI"),
            ("CH", "Ç"),
            ("O'zbekiston", "Özbekiston"),
            ("o'zbek", "özbek"),
            ("G'alla", "Ğalla"),
            ("g'alaba", "ğalaba"),
            ("O‘zbekiston Respublikasi", "Özbekiston Respublikasi"),
            ("G‘olib va o‘g‘il", "Ğolib va öğil"),
        ],
    )
    def test_basic_replacements(self, source: str, expected: str) -> None:
        assert convert_text(source) == expected

    @pytest.mark.parametrize(
        "apostrophe",
        [
            "'",       # U+0027
            "’",       # U+2019
            "‘",       # U+2018
            "`",       # U+0060
            "ʻ",       # U+02BB
            "ʼ",       # U+02BC
            "´",       # U+00B4
            "ʹ",       # U+02B9
            "′",       # U+2032
        ],
    )
    def test_all_apostrophe_variants(self, apostrophe: str) -> None:
        source = f"O{apostrophe}zbekiston, o{apostrophe}g{apostrophe}il, G{apostrophe}urur, g{apostrophe}azna"
        expected = "Özbekiston, öğil, Ğurur, ğazna"
        assert convert_text(source) == expected

    def test_combined_digraphs_and_glottal_stop_preserved(self) -> None:
        source = (
            "O‘sh shahridagi bog‘chada choy ichdik. "
            "Ma'no, a'lo, san'at va Is'hoq so‘zlaridagi tutuq belgisi saqlansin!"
        )
        expected = (
            "Öş şahridagi boğçada çoy içdik. "
            "Ma'no, a'lo, san'at va Is'hoq sözlaridagi tutuq belgisi saqlansin!"
        )
        assert convert_text(source) == expected

    def test_empty_and_plain_text(self) -> None:
        assert convert_text("") == ""
        assert convert_text("Salom dunyo 123!") == "Salom dunyo 123!"

    def test_idempotency(self) -> None:
        converted = convert_text("O‘zbekiston, G‘alla, Shahar, Chiroyli")
        assert convert_text(converted) == converted


class TestConvertDocx:
    """Word (.docx) hujjat konvertatsiyasi testlari."""

    def test_paragraphs_tables_headers_and_formatting_preserved(self, tmp_path: Path) -> None:
        src = tmp_path / "input.docx"
        dst = tmp_path / "output.docx"

        doc = Document()

        # Formatlangan paragraf va bir nechta run orasiga bo‘lingan harf birikmalari
        p1 = doc.add_paragraph()
        r1 = p1.add_run("O")
        r1.bold = True
        r1.font.size = Pt(14)
        r2 = p1.add_run("‘zbekiston ")
        r2.italic = True
        r3 = p1.add_run("S")
        r3.bold = True
        r4 = p1.add_run("h")
        r5 = p1.add_run("ahri va ")
        r6 = p1.add_run("C")
        r6.underline = True
        r7 = p1.add_run("h")
        r8 = p1.add_run("o‘l g‘unchasi")

        # Jadval va ichki (nested) jadval
        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Shahar"
        table.cell(0, 1).text = "G‘alla"
        table.cell(1, 0).text = "Choyxona"
        nested = table.cell(1, 1).add_table(rows=1, cols=1)
        nested.cell(0, 0).text = "O'quvchi"

        # Sarlavha (header) va pastki kolontitul (footer)
        section = doc.sections[0]
        section.header.is_linked_to_previous = False
        section.header.paragraphs[0].text = "O‘zbek tili darsligi"
        section.footer.is_linked_to_previous = False
        section.footer.paragraphs[0].text = "Toshkent shahri"

        doc.save(src)

        convert_docx(src, dst)
        assert dst.exists()

        out_doc = Document(dst)
        out_p1 = out_doc.paragraphs[0]
        assert out_p1.text == "Özbekiston Şahri va Çöl ğunçasi"

        # Formatlash saqlanganligini tekshirish
        assert out_p1.runs[0].text == "Ö"
        assert out_p1.runs[0].bold is True
        assert out_p1.runs[0].font.size == Pt(14)
        assert out_p1.runs[1].text == "zbekiston "
        assert out_p1.runs[1].italic is True
        assert out_p1.runs[2].text == "Ş"
        assert out_p1.runs[2].bold is True
        assert out_p1.runs[3].text == ""
        assert out_p1.runs[5].text == "Ç"
        assert out_p1.runs[5].underline is True
        assert out_p1.runs[6].text == ""

        # Jadval va ichki jadval tekshiruvi
        out_table = out_doc.tables[0]
        assert out_table.cell(0, 0).text == "Şahar"
        assert out_table.cell(0, 1).text == "Ğalla"
        assert out_table.cell(1, 0).text == "Çoyxona"
        assert out_table.cell(1, 1).tables[0].cell(0, 0).text == "Öquvçi"

        # Header va footer tekshiruvi
        out_section = out_doc.sections[0]
        assert out_section.header.paragraphs[0].text == "Özbek tili darsligi"
        assert out_section.footer.paragraphs[0].text == "Toşkent şahri"

    def test_split_across_empty_intermediate_run(self, tmp_path: Path) -> None:
        src = tmp_path / "empty_run.docx"
        dst = tmp_path / "empty_run_out.docx"

        doc = Document()
        p = doc.add_paragraph()
        p.add_run("G")
        p.add_run("")
        p.add_run("’olib")
        doc.save(src)

        convert_docx(src, dst)
        out_doc = Document(dst)
        assert out_doc.paragraphs[0].text == "Ğolib"


class TestBotHelpers:
    """Bot yordamchi funksiyalari testlari."""

    def test_split_message_respects_limit(self) -> None:
        long_text = ("Özbekiston şaharlari chiroyli. " * 250).strip()
        chunks = split_message(long_text, max_length=500)
        assert len(chunks) > 1
        assert all(len(c) <= 500 for c in chunks)
        assert " ".join(chunks) == long_text

    def test_build_output_filename(self) -> None:
        assert build_output_filename("hisobot.docx") == "hisobot_yangi.docx"
        assert (
            build_output_filename("O‘zbekiston_shaharlari_G'alla_Choyxona.docx")
            == "Özbekiston_şaharlari_Ğalla_Çoyxona_yangi.docx"
        )
        assert build_output_filename(None) == "natija_yangi.docx"

    def test_webhook_url_and_secret_helpers(self) -> None:
        assert normalize_webhook_path(None) == "/webhook"
        assert normalize_webhook_path("tg-hook") == "/tg-hook"
        assert build_webhook_url("https://demo.onrender.com/", "webhook") == (
            "https://demo.onrender.com/webhook"
        )

        assert normalize_webhook_secret(None) is None
        assert normalize_webhook_secret("  ") is None
        assert normalize_webhook_secret("my_secret-123") == "my_secret-123"
        hashed = normalize_webhook_secret("bad/chars+here=")
        assert hashed is not None
        assert len(hashed) == 64

    def test_webhook_app_health_and_secret_check(self, monkeypatch: pytest.MonkeyPatch) -> None:
        from unittest.mock import AsyncMock

        async def run_test() -> None:
            bot = Bot(token="123456:ABC-DEF1234ghIkl-zyx57W2v1u123ew11")
            dp = Dispatcher()
            mock_set_webhook = AsyncMock(return_value=True)
            monkeypatch.setattr(bot, "set_webhook", mock_set_webhook)

            app = create_webhook_app(
                bot=bot,
                dp=dp,
                webhook_url="https://demo.onrender.com/webhook",
                webhook_path="/webhook",
                secret_token="top_secret-1",
            )

            async with TestClient(TestServer(app)) as client:
                mock_set_webhook.assert_awaited_once()

                health_resp = await client.get("/health")
                assert health_resp.status == 200
                assert await health_resp.json() == {"status": "ok"}

                root_resp = await client.get("/")
                assert root_resp.status == 200

                unauthorized_resp = await client.post(
                    "/webhook",
                    json={"update_id": 1},
                    headers={"X-Telegram-Bot-Api-Secret-Token": "wrong"},
                )
                assert unauthorized_resp.status == 401

        asyncio.run(run_test())

    def test_handle_document_cleans_up_temp_files_immediately(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        from types import SimpleNamespace
        from unittest.mock import AsyncMock

        from bot import handle_document

        sample_docx = tmp_path / "sample.docx"
        doc = Document()
        doc.add_paragraph("O‘zbekiston shahri")
        doc.save(sample_docx)

        isolated_tmp = tmp_path / "isolated_tmp"
        isolated_tmp.mkdir()
        monkeypatch.setattr("tempfile.tempdir", str(isolated_tmp))

        async def fake_download(_document: object, destination: Path) -> None:
            destination.write_bytes(sample_docx.read_bytes())

        observed_during_upload: dict[str, bool] = {}

        async def fake_answer_document(*, document: object, caption: str) -> None:
            file_path = Path(getattr(document, "path"))
            observed_during_upload["output_exists"] = file_path.exists()
            observed_during_upload["input_exists"] = (file_path.parent / "input.docx").exists()

        status_msg = SimpleNamespace(
            edit_text=AsyncMock(),
            delete=AsyncMock(),
        )
        message = SimpleNamespace(
            document=SimpleNamespace(file_name="O‘zbek.docx", file_size=sample_docx.stat().st_size),
            chat=SimpleNamespace(id=1),
            answer=AsyncMock(return_value=status_msg),
            answer_document=AsyncMock(side_effect=fake_answer_document),
        )
        bot = SimpleNamespace(
            download=AsyncMock(side_effect=fake_download),
            send_chat_action=AsyncMock(),
        )

        asyncio.run(handle_document(message, bot))

        assert observed_during_upload == {"output_exists": True, "input_exists": False}
        assert list(isolated_tmp.iterdir()) == []
        status_msg.delete.assert_awaited_once()

    def test_handle_document_cleans_up_on_invalid_docx(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        from types import SimpleNamespace
        from unittest.mock import AsyncMock

        from bot import handle_document

        isolated_tmp = tmp_path / "isolated_tmp_err"
        isolated_tmp.mkdir()
        monkeypatch.setattr("tempfile.tempdir", str(isolated_tmp))

        async def fake_download(_document: object, destination: Path) -> None:
            destination.write_bytes(b"not-a-valid-docx-zip")

        status_msg = SimpleNamespace(
            edit_text=AsyncMock(),
            delete=AsyncMock(),
        )
        message = SimpleNamespace(
            document=SimpleNamespace(file_name="broken.docx", file_size=20),
            chat=SimpleNamespace(id=1),
            answer=AsyncMock(return_value=status_msg),
            answer_document=AsyncMock(),
        )
        bot = SimpleNamespace(
            download=AsyncMock(side_effect=fake_download),
            send_chat_action=AsyncMock(),
        )

        asyncio.run(handle_document(message, bot))

        assert list(isolated_tmp.iterdir()) == []
        status_msg.edit_text.assert_awaited_once()
