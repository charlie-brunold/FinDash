from html import escape

from flask import Flask, render_template, request

from findash import create_client, get_completion, run_mvp

app = Flask(__name__)


def format_table(client, differences):
    prompt = f"""Format the rows as one HTML table.
Use the headers Period and line item, Income Statement, and Management Summary.
Copy each cell exactly. Use only table, thead, tbody, tr, th, and td tags.
Return the table without attributes or Markdown.
Rows: {differences}"""
    html = get_completion(client, prompt)
    html = html.removeprefix("```html").removeprefix("```").removesuffix("```").strip()

    # escape the model reply and restore the plain tags that make up a table
    table = escape(html)
    for tag in ("table", "thead", "tbody", "tr", "th", "td"):
        table = table.replace(f"&lt;{tag}&gt;", f"<{tag}>")
        table = table.replace(f"&lt;/{tag}&gt;", f"</{tag}>")
    return table


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "GET":
        return render_template("index.html")

    client = create_client()
    label_map, blanks, differences, labels_to_review = run_mvp(client)
    table = format_table(client, differences) if differences else ""
    return render_template(
        "index.html",
        label_map=label_map,
        blanks=blanks,
        differences=differences,
        labels_to_review=labels_to_review,
        table=table,
    )


if __name__ == "__main__":
    app.run()
