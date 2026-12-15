"""Create illustrative, synthetic inputs and a two-slide plan. No official data."""
import argparse
import json
from pathlib import Path
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches


def demo(folder):
    folder.mkdir(parents=True, exist_ok=False)
    paper = ("Synthetic example only\n"
             "§1. Do the counters agree? One run per counter under the same nominal setting.\n"
             "§2. Figure 1. Events in 1 min: A = 12, B = 13. No replicate runs.\n")
    (folder / "note.txt").write_text(paper, encoding="utf-8")
    target = Presentation()
    target.slide_layouts[3].name = "Evidence and interpretation"
    example = target.slides.add_slide(target.slide_layouts[1])
    example.shapes.title.text = "Sample template content to remove"
    target.save(str(folder / "target.pptx"))
    original = Presentation()
    slide = original.slides.add_slide(original.slide_layouts[5])
    slide.shapes.title.text = "Synthetic counts"
    data = CategoryChartData()
    data.categories = ["A", "B"]
    data.add_series("Events in 1 min", [12, 13])
    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2),
                                   Inches(5), Inches(4), data)
    chart.chart.value_axis.minimum_scale = 0
    chart.chart.value_axis.major_unit = 3
    original.save(str(folder / "start.pptx"))
    plan = {
        "case_id": "synthetic-demo", "audience": "lab meeting", "duration_seconds": 60,
        "slide_count": 2, "template": "target.pptx", "materials": ["note.txt"],
        "source_deck": "start.pptx", "title": "Synthetic counter comparison",
        "styles": {"title": {"pt": 32}, "body": {"pt": 20}, "caption": {"pt": 14}},
        "slides": [
            {"layout": "0:0", "title": "Do the counters agree?", "role": "question",
             "body": "A one-minute comparison  |  Synthetic example",
             "claim": "The two counters ran once each.", "seconds": 15,
             "notes": "Both counters ran at the same nominal setting. What can one run tell us?",
             "sources": [{"file": "note.txt", "locator": "§1", "evidence": "One run per counter",
                          "quote": "One run per counter under the same nominal setting."}],
             "uncertainty": ["Nominal settings alone do not establish equivalence."],
             "from_slides": [1], "changes": "Introduce the question on the target cover."},
            {"layout": "0:3", "role": "result and limit", "title": "The counts differed by one event",
             "claim": "13 − 12 = 1 event. No repeatability estimate is possible.",
             "blocks": [{"ph": 1, "copy": [1, chart.shape_id], "alt": "Counts A 12 and B 13",
                         "caption": "Figure 1. Events in one minute"},
                        {"ph": 2, "text": ["A recorded 12 events.", "B recorded 13 events.",
                                            "Repeat runs would be needed to assess agreement."]}],
             "notes": "Read A and B from Figure 1. A one-event difference in a single run cannot establish a systematic bias.",
             "seconds": 45, "sources": [{"file": "note.txt", "locator": "§2, Fig. 1",
             "evidence": "Counts and lack of replication", "quote": "A = 12, B = 13. No replicate runs."}],
             "from_slides": [1], "changes": "Retain the original editable chart and add the inference limit.",
             "uncertainty": ["No replicate runs."]}]}
    (folder / "plan.json").write_text(json.dumps(plan, indent=2, ensure_ascii=False), encoding="utf-8")
    print(folder / "plan.json")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("new_folder", type=Path)
    demo(parser.parse_args().new_folder)
