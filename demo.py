"""Run the five stages against synthetic HTML and temporary workbooks."""
from pathlib import Path
from tempfile import TemporaryDirectory

import pandas as pd
import stage1_discover_school_urls as schools
import stage2_find_yuanxi_entry as directories
import stage3_extract_college_links as colleges
import stage4_find_faculty_links as faculty
import stage5_extract_teacher_profile_links as profiles

HOME = "https://demo.example.edu/"


def discover(folder):
    seed, book, departments, listings, output = [
        folder / f"{name}.xlsx"
        for name in ("seed", "schools", "departments", "faculty", "profiles")
    ]
    school = schools.normalize_school_name(" 示范大学 ")
    pd.DataFrame({"school": [school]}).to_excel(seed, index=False)
    result = schools.SchoolResult(school, HOME, status="found")
    table = schools.results_to_school_table({school: result}, [school])
    schools.write_output_excel(seed, book, table, "学校官网临时表")

    rows, wb, ws = directories.read_school_homepages(book, 1, 2)
    name, home = rows[0]
    link, label, note = directories.extract_yuanxi_link(
        '<a href="/yxsz/">院系设置</a>', home
    )
    entry = directories.YuanxiResult(name, home, link, "found", label, home, note)
    columns = directories.get_or_create_output_columns(ws)
    directories.write_results(book, wb, ws, {name: entry}, 1, columns)

    inputs = colleges.read_inputs(book, None)
    matches = colleges.extract_college_links(
        '<a href="/cs/">计算机科学学院</a>', inputs[0].yuanxi_url
    )
    for row in matches:
        row.school, row.homepage, row.yuanxi_url = name, home, link
    colleges.write_output(departments, inputs, {name: matches}, 10)

    sheets, units = faculty.read_inputs(departments, None)
    unit = units[0]
    _, text, url = faculty.extract_faculty_candidates(
        '<a href="/cs/szdw/">师资队伍</a>', unit.college_url
    )[0]
    listing = faculty.FacultyRow(unit.source_sheet, name, unit.college_name,
                                 unit.college_url, url, "found", text)
    faculty.write_output(listings, [listing], sheets)

    pages = profiles.read_inputs(listings, None)
    page = pages[0]
    people = profiles.extract_teacher_links_from_html(
        '<a href="/info/1012/1234.htm">陈明远</a>' * 2, page.faculty_url
    )
    key = (page.source_sheet, page.school, page.college, page.faculty_url)
    for person in people:
        person.source_sheet, person.school, person.college, person.faculty_url = key
    profiles.write_output(output, pages, {key: people})
    return people


if __name__ == "__main__":
    with TemporaryDirectory() as folder:
        for person in discover(Path(folder)):
            print(person.school, person.college, person.teacher_name, person.teacher_url)
