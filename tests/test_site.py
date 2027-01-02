"""Run: python3 -m unittest discover -s tests   (the page builders; no network, nothing is written)"""
import datetime as dt
import io
import json
import pathlib
import re
import sys
import unittest
from contextlib import redirect_stdout

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import build, conferences, forms, lunch, tours  # noqa: E402


def week(start="2027-01-11", menu=(("Monday", "Tacos"), ("Friday", "Pizza")), **more):
    return {"week_start": start, "menu": [{"day": d, "meal": m} for d, m in menu], **more}


def menu(*weeks, today="2027-01-05", **more):
    return lunch.menu_data({"weeks": list(weeks), **more}, dt.date.fromisoformat(today))


class Lunch(unittest.TestCase):
    def test_week_start_typed_as_any_day_means_its_school_week(self):
        for typed, monday in [("2027-01-12", "2027-01-11"), ("2027-01-10", "2027-01-11"), ("2027-01-09", "2027-01-11")]:
            self.assertEqual(menu(week(typed))["week_start"], monday)

    def test_usual_deadline_is_friday_9am_eastern_summer_and_winter(self):
        self.assertEqual(menu(week())["deadline"], "2027-01-08T14:00:00+00:00")
        self.assertEqual(menu(week("2027-04-12"))["deadline"], "2027-04-09T13:00:00+00:00")

    def test_deadline_moves_back_when_that_friday_is_marked_off(self):
        m = menu(week("2027-01-04", no_school=["Friday"]), week(), today="2027-01-05")
        self.assertEqual(m["weeks"][1]["deadline_label"], "Thursday, January 7 at 9:00 AM")

    def test_no_school_days_cannot_be_ordered(self):
        m = menu(week(menu=(("Monday", "NO SCHOOL"), ("Tuesday", "Tacos"), ("Friday", "Pizza")), no_school=["Friday"]))
        self.assertEqual([d["key"] for d in m["days"]], ["tue"])
        self.assertEqual([d["day"] for d in m["no_school"]], ["Monday", "Friday"])

    def test_past_weeks_drop_off_and_special_prices_fill_in_the_usual_ones(self):
        w = week()
        w["menu"][1]["special_prices"] = {"regular": 12}
        m = menu(week("2026-12-14"), w)
        self.assertEqual(len(m["weeks"]), 1)
        self.assertEqual(m["days"][1]["prices"], {"regular": 12, "preschool": 5, "staff": 4})
        self.assertNotIn("prices", m["days"][0])

    def test_menu_text_is_escaped(self):
        page = lunch.lunch_block({"weeks": [week(menu=(("Monday", "<script>x</script>"),))]}, "", "https://api.test", dt.date(2027, 1, 5))
        self.assertNotIn("<script>x", page)


class Times(unittest.TestCase):
    def test_typed_times(self):
        for typed, minutes in [("9:00 AM", 540), ("1 PM", 780), ("13:00", 780), ("12:30 pm", 750), ("12:00 AM", 0),
                               ("1:00", 780), ("9:00", 540), ("25:00", None), ("noon", None), ("", None)]:
            self.assertEqual(conferences._time(typed), minutes, typed)

    def test_conference_and_tour_files_build_from_the_real_content(self):
        for module, name in [(conferences, "conferences"), (tours, "tours")]:
            json.loads(module.schedule_file(json.loads((ROOT / "content" / f"{name}.json").read_text())))


class Forms(unittest.TestCase):
    def spec(self, **form):
        with redirect_stdout(io.StringIO()):
            return forms.spec({"title": "T", "form": {"name": "Trip", "questions": [{"label": "Bus?", "type": "Short answer"}], **form}})

    def test_a_form_never_takes_one_of_the_workbooks_own_tabs(self):
        for name in ["Orders", "days off (9)", "Days Off (HRLY)"]:
            self.assertTrue(forms.sheet_name(name).lower().endswith(" form"), name)
        ours = re.search(r"export const ORDER = (\[.*?\]);", (ROOT / "worker/src/guide.js").read_text(), re.S)
        self.assertEqual(json.loads(ours.group(1)), forms.TABS)  # the two lists stay the same

    def test_last_day_is_open_all_day_eastern(self):
        s = self.spec(closes="2027-06-01")
        self.assertFalse(forms.closed_now(s, dt.date(2027, 6, 1)))
        self.assertTrue(forms.closed_now(s, dt.date(2027, 6, 2)))
        self.assertIsInstance(forms.closed_now(s), bool)

    def test_changing_a_question_changes_the_version_and_headings_are_unique(self):
        q = [{"label": "Bus?"}, {"label": "Bus?"}, {"label": "Email"}]
        s = self.spec(questions=q)
        self.assertEqual([x["label"] for x in s["questions"]], ["Bus?", "Bus? (2)", "Email (2)"])
        self.assertNotEqual(s["version"], self.spec()["version"])


class Pages(unittest.TestCase):
    def test_office_text_is_cleaned(self):
        out = build.clean_html('<p onclick="x()">Hi <a href="javascript:x()">a</a><script>x()</script> <img src=x></p>')
        self.assertEqual(out, "<p>Hi <a>a</a> </p>")

    def test_bold_saved_as_markdown_shows_as_bold(self):
        self.assertEqual(build.clean_html("**Academy:** a fee"), "<strong>Academy:</strong> a fee")
        self.assertEqual(build.clean_html("This *required* form"), "This <em>required</em> form")
        for plain in ["2 ** 3 ** 4", "2*3*4", "* one * two"]:
            self.assertEqual(build.clean_html(plain), plain)
        self.assertNotIn("<i>", build.clean_html("**&lt;i&gt;**"))

    def test_file_links_work_with_any_file_name(self):
        self.assertEqual(build.public_file("../")('Form #2 50%.pdf'), "../files/Form%20%232%2050%25.pdf")

    def test_every_uploaded_file_and_page_link_exists(self):
        site = ROOT / "site"
        missing = []
        for page in site.rglob("*.html"):
            for link in re.findall(r'(?:href|src)="([^"#?]+)', page.read_text()):
                if re.match(r"[a-z]+:|//", link) or "{{" in link:
                    continue
                target = (site / link.lstrip("/")) if link.startswith("/") else (page.parent / link)
                target = pathlib.Path(build.urllib.parse.unquote(str(target)))
                if not (target.is_file() or (target / "index.html").is_file()):
                    missing.append(f"{page.relative_to(site)}: {link}")
        self.assertEqual(missing, [])


if __name__ == "__main__":
    unittest.main()
