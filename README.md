# Application Packet Workflow

Build a tailored resume and cover letter from a job description, verified career context, research notes, and editable Word templates. The included example uses a [fictional applicant](examples/sample-career-context.md) and [fictional role research](examples/sample-role-research.md).

1. Install the Python dependencies from `requirements-packet-workflow.txt`.
2. Review the [packet procedure](application_packet_procedure.md) for evidence gathering, drafting, and both content reviews.
3. Run the sample:

```powershell
python .\packet_workflow.py doctor
python .\packet_workflow.py build
python .\packet_workflow.py export --combine
```

Native PDF export requires Microsoft Word on Windows. Draft generation uses Python and runs separately from export. The sample's PDFs and page images go under `generated/`.

See [CLI and spec instructions](PACKET_WORKFLOW.md) to use your own templates, and the [research template](internet_research_template.md) to capture current company evidence. Store real specs, templates, background files, and prior examples under the ignored `private/` directory.
