---
name: rsm-pptx
description: "Create RSM-branded PowerPoint presentations using the official RSM TDM 2025 template. Handles both CPE course decks (with full compliance scaffolding — check-in, attendance, EoE summaries, polling questions, evaluation, checkout) and non-CPE presentations (general RSM decks for meetings, leadership, proposals). Use this skill whenever the user mentions RSM presentations, RSM slides, RSM decks, CPE courses, training decks, RSM PowerPoint, or wants to create any presentation that follows RSM branding guidelines. Also trigger when the user references course development, polling questions, elements of engagement, VILT/ILT delivery, or CPE credits in the context of a presentation. This skill should be used INSTEAD of the generic pptx skill whenever RSM-branded output is needed."
---

# RSM Presentation Skill

Create professional RSM-branded presentations using the official RSM TDM 2025 template. This skill handles two types of presentations with different requirements.

## Before You Start

1. Read the **pptx skill's editing workflow**: `cat /mnt/skills/public/pptx/editing.md`
   — You will follow that unpack → edit → clean → pack workflow throughout.
2. Consult `references/layouts.md` in this skill's directory for the complete layout catalog with placeholder indices.

## Quick Reference

| Presentation Type | Structure | Key Differences |
|---|---|---|
| **CPE Course** | Full compliance scaffolding + content | Check-in, attendance, EoE tables, polling, evaluation, checkout |
| **Non-CPE** | Streamlined professional deck | No compliance slides, "Presenter" not "Instructor" |

---

## Step 1: Determine Presentation Type

Ask the user (if not already clear):
- **CPE course?** → Follow [CPE Course Structure](#cpe-course-structure)
- **Non-CPE presentation?** → Follow [Non-CPE Structure](#non-cpe-structure)

### Information to Gather

**For CPE courses, you need:**
- Course title and course number
- Number of credit hours (or agenda with minutes — you'll calculate credits)
- Instructor name(s)
- Learning objectives
- Agenda topics with time allocations
- Delivery mode: VILT (default) or ILT
- Content for each section
- Field(s) of study (if applicable)

**For non-CPE presentations, you need:**
- Presentation title
- Presenter name(s)
- Agenda / topic outline
- Content for each section

---

## Step 2: Set Up the Template

The RSM template is bundled at: `assets/RSM_Template.pptx` (relative to this skill's directory).

```bash
# Copy template to working directory
cp <skill-dir>/assets/RSM_Template.pptx /home/claude/template.pptx

# Unpack using the pptx skill's scripts
python /mnt/skills/public/pptx/scripts/office/unpack.py /home/claude/template.pptx /home/claude/unpacked/
```

The template contains 30 example slides. You will **delete all existing slides** and build fresh using Master 3 layouts (RSM TDM 2025, layouts 107–166).

### Delete All Existing Slides

In `ppt/presentation.xml`, find `<p:sldIdLst>` and remove ALL `<p:sldId>` entries within it, leaving an empty `<p:sldIdLst/>`. Then run clean.py to remove the orphaned slide files:

```bash
python /mnt/skills/public/pptx/scripts/clean.py /home/claude/unpacked/
```

### Add Slides from Layouts

Use `add_slide.py` to create each slide from the correct Master 3 layout:

```bash
python /mnt/skills/public/pptx/scripts/add_slide.py /home/claude/unpacked/ slideLayout{N}.xml
```

This prints a `<p:sldId>` element. Insert these into `<p:sldIdLst>` in the order you want the slides to appear.

**Important**: Complete ALL structural changes (adding, ordering slides) BEFORE editing content.

---

## CPE Course Structure

### Required Slide Order

Build slides in this exact sequence using Master 3 layouts:

| Order | Slide | Layout # | Layout Name |
|---|---|---|---|
| 1 | Check-In | 138 | Polling Check-In (VILT) and Check-Out |
| 2 | Attendance Requirements | 115 | Title and Content |
| 3 | Title Slide | 107 | Title Slide |
| 4 | Credits & Sponsor | 124 | Title Only |
| 5 | Instructor(s) | 153 | Instructor (generic) |
| 6 | Objectives | 115 | Title and Content |
| 7 | Agenda | 114 | Agenda |
| 8 | EoE Summary – ILT (hidden) | 116 | Title and Table |
| 9 | EoE Summary – VILT (hidden) | 116 | Title and Table |
| 10+ | [Content sections — see below] | varies | varies |
| N-5 | Questions | 162 | Questions |
| N-4 | Thank You | 163 | Thank You |
| N-3 | Evaluation | 164 | Evaluation Prompt |
| N-2 | Checkout | 138 | Polling Check-In (VILT) and Check-Out |
| N-1 | Closing Script | 108 | Section Break |
| N | Disclaimer | 165 | Back Disclaimer Slide |

**If delivery mode is ILT** (user specifies in-person):
- Slide 1: Use layout **137** (Polling Check-In ILT) instead of 138
- Slide N-2: Use layout **138** for checkout (still uses VILT/Check-Out layout for checkout)

### ILT vs VILT Differences

| Element | VILT (default) | ILT (in-person) |
|---|---|---|
| Check-In slide | Layout 138 | Layout 137 (with QR code) |
| Polling questions required | 4 per credit hour | N/A |
| Elements of Engagement | Polling questions count | 1 per credit hour (discussion, activity, etc.) |
| Attendance tracking | Conferences i/o | QR code check-in |
| Checkout slide | Layout 138 | Layout 138 |

### Content Section Slides

Between the EoE summaries and the Questions slide, build the actual course content. For each major section:

1. **Section Break** (layout 108) — with section number and title
2. **Content slides** — choose from layouts 115–123 based on content type
3. **Engagement elements** — intersperse polling questions (139), discussions (147), activities (144) as needed
4. **Breaks** (layout 113) — insert between sections as appropriate for timing

Use **varied layouts** across content slides. Don't repeat the same layout for every slide. Mix Title+Content (115), Two Content (117), Three Content (121), quotes (127-132), and other layouts to keep the presentation visually engaging.

### Credit Calculation

Calculate CPE credits from total agenda minutes:
- **Formula**: credits = floor(total_minutes / 50 × 2) / 2
- This gives credits in 0.5 increments (50 min = 1.0, 75 min = 1.5, 100 min = 2.0, etc.)
- Present the calculated value to the user and let them override if needed

### EoE Table Generation

Always include BOTH EoE summary tables as **hidden slides** (add `show="0"` to their `<p:sldId>` entries in presentation.xml).

**ILT EoE Table** — 1 engagement element per credit hour:

| Credit Hour | Slide # or Agenda Topic | Elements of Engagement (EoE) |
|---|---|---|
| Credit 1 | [to be filled] | [to be filled] |
| Credit 2 | [to be filled] | [to be filled] |
| ... | ... | ... |

**VILT EoE Table** — 4 polling questions per credit hour:

| Credit Hour | Polling Question # | Slide # or Agenda Topic |
|---|---|---|
| Credit 1 | PQ 1 | [to be filled] |
| Credit 1 | PQ 2 | [to be filled] |
| Credit 1 | PQ 3 | [to be filled] |
| Credit 1 | PQ 4 | [to be filled] |
| Credit 2 | PQ 5 | [to be filled] |
| ... | ... | ... |

Generate the correct number of rows based on the credit count. For example, 2.0 credits → 2 ILT rows, 8 VILT rows.

### Attendance Requirements Slide

Use layout 115 (Title and Content). Set the title to "ATTENDANCE REQUIREMENTS" and the content to:

> To receive Participant credit you must answer at least 3 polls per credit hour OR 75% of the total polls offered, whichever is higher, and you must be logged in the full duration of the training session.

### Credits & Sponsor Slide

Use layout 124 (Title Only). The content should include:
- Title: Course title
- Body text (added manually as text boxes or in the open area):
  - "Credits: X.X"
  - "Sponsored by:" with CPE sponsor logo reference
  - "© 2025 RSM US LLP. All Rights Reserved." + reproduction notice

### Check-In Slide (VILT default)

Use layout 138. Set:
- Title: "Check in for this session"
- Content: Check-in instructions for virtual delivery

### Checkout Slide

Use layout 138. Set:
- Title: "Attendance tracking: Don't forget to check out!"
- Content: Checkout instructions

### Closing Script Slide

Use layout 108 (Section Break). Set:
- Section Title: "CLOSING SCRIPT"
- Additional Information: "Thank you for attending today's training. If you have maintained connection to the training for the entire session and submitted at least 75% of the polling questions, your completed status will appear on your transcript. Due to an increased amount of trainings being delivered, your course credit may be delayed."

### Evaluation Slide

Use layout 164. Set:
- Title: "Course evaluation"
- Evaluation Prompt: "Our Promise to You\nIf you provide honest, thoughtful feedback on this course, we promise to listen and improve."

---

## Non-CPE Structure

### Required Slide Order

| Order | Slide | Layout # | Layout Name |
|---|---|---|---|
| 1 | Title Slide | 107 | Title Slide |
| 2 | Presenter(s) | 153 | Instructor (generic) |
| 3 | Agenda | 114 | Agenda |
| 4+ | [Content sections] | varies | varies |
| N-2 | Questions | 162 | Questions |
| N-1 | Thank You | 163 | Thank You |
| N | Disclaimer | 165 | Back Disclaimer Slide |

### Terminology

For non-CPE presentations, use **"Presenter"** instead of "Instructor" throughout:
- Layout 153 title → "About your presenter(s)" (not "About your instructors")
- Speaker notes → refer to "presenter" not "instructor"

### Non-CPE Title Slide

Use layout 107 but:
- Leave Course # (idx 13) empty or remove it
- Use Course Title (idx 14) for the presentation title
- Use Subtitle (idx 1) for subtitle/date/event info

---

## Speaker Notes

### Three-Section Template

Pre-populate speaker notes on **every slide** using this structure:

```
Leader Instructional Notes
[Context-appropriate guidance for this slide]

Supplemental Information

Leader Preparation Notes
```

The "Leader Instructional Notes" section should contain guidance appropriate to the slide type:

| Slide Type | Default Note |
|---|---|
| Check-In | "Your check-in will allow you to receive credit for attending this session.\n[Virtual session only] Participation in polling questions must be completed through Conferences i/o." |
| Attendance | "Briefly review the attendance requirements with participants." |
| Title | "This is the course title slide." |
| Credits | "This slide details the credit for this course." |
| Instructor/Presenter | "Tell participants a little about yourself/yourselves." |
| Objectives | "Briefly go over the course objectives." |
| Agenda | "Briefly go over the course agenda." |
| Section Break | "Introduce the section.\nObjective: [section objective]\nTime: [X] minutes" |
| Content slides | "[Describe key points to cover]" |
| Polling Question | "Read the question and allow participants time to respond." |
| Discussion | "Facilitate the discussion. Allow [X] minutes." |
| Activity | "Explain the activity instructions. Allow [X] minutes." |
| Break | "Tell participants when they should return from the break.\nFor virtual sessions: remind participants to ensure that their microphones are muted and their cameras are covered or turned off for the break." |
| Questions | "Ask if there are any questions." |
| Thank You | "Thank participants for their time and attention." |
| Evaluation | "Use this slide to impress upon participants the importance of feedback." |
| Checkout | "Remind participants to check out from Conferences i/o for attendance tracking purposes." |

### Adding Notes to Slide XML

Speaker notes are stored in `ppt/notesSlides/notesSlideN.xml`. When creating slides from layouts using `add_slide.py`, notes slides may be created automatically. Edit the notes XML to insert the three-section template.

Notes content is in `<a:t>` elements within the notes slide's `<p:sp>` body placeholder. Structure each section as a separate `<a:p>` paragraph block.

---

## Step 3: Edit Content

Follow the pptx skill's editing workflow:

1. After all slides are added and ordered, edit each slide's XML
2. Use the **Edit tool** (str_replace), not sed or Python scripts
3. Replace placeholder text with actual content
4. Add speaker notes to each slide
5. For tables (agenda, EoE), build proper `<a:tbl>` XML structures

### Formatting Reminders

- **Bold all titles and headers** — use `b="1"` on `<a:rPr>`
- **Sentence case for titles** — per RSM style guide (not ALL CAPS, except for specific slides like "ATTENDANCE REQUIREMENTS" and "SOLUTION")
- **Don't use unicode bullets** — use proper `<a:buChar>` formatting
- **Separate paragraphs for each list item** — never concatenate into one `<a:t>`
- **Smart quotes** — use XML entities: `&#x201C;` `&#x201D;` `&#x2018;` `&#x2019;`

### Hidden Slides

To mark EoE summary slides as hidden, add `show="0"` to their `<p:sldId>` entry in `ppt/presentation.xml`:

```xml
<p:sldId id="259" r:id="rId5" show="0"/>
```

Note: The `show` attribute goes on the `<p:sld>` element in the individual slide XML, not on `<p:sldId>`. To hide a slide, open its `ppt/slides/slideN.xml` and add `show="0"` to the root `<p:sld>` element:

```xml
<p:sld show="0" xmlns:p="...">
```

---

## Step 4: Finalize

```bash
# Clean orphaned files
python /mnt/skills/public/pptx/scripts/clean.py /home/claude/unpacked/

# Pack into final PPTX
python /mnt/skills/public/pptx/scripts/office/pack.py /home/claude/unpacked/ /home/claude/output.pptx --original /home/claude/template.pptx

# Copy to outputs
cp /home/claude/output.pptx /mnt/user-data/outputs/
```

## Step 5: QA

Follow the pptx skill's QA process:

```bash
# Text content check
python -m markitdown /home/claude/output.pptx

# Check for leftover placeholder text
python -m markitdown /home/claude/output.pptx | grep -iE "xxxx|lorem|ipsum|click to edit|sentence case|additional information, if needed|Full Course Name|Course #####"

# Visual check
python /mnt/skills/public/pptx/scripts/office/soffice.py --headless --convert-to pdf /home/claude/output.pptx
pdftoppm -jpeg -r 150 /home/claude/output.pdf slide
```

Inspect slide images for layout issues. Fix and re-verify.

---

## Layout Quick-Reference

See `references/layouts.md` for the complete catalog. Key layouts:

| Layout | # | Use For |
|---|---|---|
| Title Slide | 107 | Opening slide |
| Section Break | 108 | Major section dividers |
| Sub-Section Break | 109 | Sub-section dividers |
| Break | 113 | Break time |
| Agenda | 114 | Timed agenda table |
| Title and Content | 115 | General content |
| Title and Table | 116 | Table-heavy content, EoE summaries |
| Two Content | 117 | Side-by-side comparison |
| Three Content | 121 | Three parallel concepts |
| Title Only | 124 | Credits slide, custom content |
| Quotes | 127-132 | Quotes (pick by length/style) |
| Engagement | 133-136 | CPE engagement activities |
| Check-In ILT | 137 | In-person check-in (with QR) |
| Check-In VILT / Checkout | 138 | Virtual check-in and checkout |
| Polling Question | 139 | VILT polling questions |
| Polling Solution | 140 | Polling answer reveals |
| Activity | 144 | Structured activities |
| Discussion | 147 | Discussion prompts |
| Solution | 150 | Solution reveals |
| Instructor | 153 | Instructor/presenter bios |
| Questions | 162 | "Questions?" closing |
| Thank You | 163 | "Thank you" closing |
| Evaluation | 164 | Course evaluation prompt |
| Disclaimer | 165 | Back disclaimer (final slide) |
