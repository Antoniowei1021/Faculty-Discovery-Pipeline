# University Faculty Discovery Pipeline

**Eric Wei · Data Research Intern · EWA Publishing · June–September 2026**

I built this Python workflow to help editorial researchers find faculty profiles across Chinese university websites. A university might list departments under 院系设置 or 教学单位, and each department can use a different layout for its faculty directory. The pipeline ranks likely links and keeps the source page alongside each match so reviewers can trace it back.

The repository includes synthetic examples only. Original workbooks and request caches remain private.

## Try it offline

Use Python 3.11 in a virtual environment.

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python demo.py
python -m unittest -v
```

The [demo](demo.py) supplies a fictional homepage and HTML snippets, then passes temporary Excel files through the five stages. The same profile appears twice on the sample page. The extractor returns one row.

```text
示范大学 计算机科学学院 陈明远 https://demo.example.edu/info/1012/1234.htm
```

## How it works

| Stage | Decision | Output |
| --- | --- | --- |
| [1. University](stage1_discover_school_urls.py) | Score candidate homepages using school names, domains and page content | schools.xlsx |
| [2. Directory](stage2_find_yuanxi_entry.py) | Rank navigation labels and URL patterns for academic units | Updated schools.xlsx |
| [3. Departments](stage3_extract_college_links.py) | Pair college names with links and filter unrelated navigation | departments.xlsx |
| [4. Faculty](stage4_find_faculty_links.py) | Score likely faculty pages within each department | faculty.xlsx |
| [5. Profiles](stage5_extract_teacher_profile_links.py) | Match names to links, follow pagination and remove repeated matches | profiles.xlsx |

## Run a small live batch

Use only sites you have permission to access. Check site rules and request limits first. Stage 1 may send school names to search engines. Use a fresh working directory or separate caches for each dataset.

Create `seed.xlsx` with a first-sheet column named `school` and an optional `学院链接` column for known department URLs. Run one command at a time and inspect each workbook before continuing.

```bash
python stage1_discover_school_urls.py seed.xlsx --limit 1 --concurrency 1 --search-concurrency 1
python stage2_find_yuanxi_entry.py --concurrency 1
python stage3_extract_college_links.py --concurrency 1
python stage4_find_faculty_links.py --concurrency 1 --limit 3
python stage5_extract_teacher_profile_links.py --concurrency 1 --limit 3
```

Stage 2 backs up and edits the **学校官网临时表** sheet in schools.xlsx. To skip homepage search, provide schools.xlsx with `school` and `school_url` as the first two columns of the active sheet. Each script accepts `--help`. JSON checkpoints support resuming work. Use `--overwrite` to refresh stale results.

## Review and limitations

A match score reflects dictionary rules. It does not estimate the probability of a correct match. Check ambiguous names, unexpected domains and low scores against the source page. JavaScript-rendered lists, timeouts and inaccessible pages can leave gaps. A missing link alone tells reviewers little about whether a department has faculty.

This portfolio version uses relative paths and certificate verification for HTTPS. Keep real exports, caches and backups out of version control.
