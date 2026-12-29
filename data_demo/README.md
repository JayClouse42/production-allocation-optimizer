# Demo data

The large pre-baked demo graph is intentionally **not committed** here (it exceeds
GitHub's file-size limit, and it's regenerable). The optimizer builds its own
anonymized, synthetic test plant on demand — no real company data is ever used.

To generate a dataset locally:

```bash
cd ../unified_viewer
python offline_jde_stub.py        # writes offline_data.xlsx (synthetic JDE-shaped tables)
```

Then launch the app in **OFFLINE** mode (see the top-level README). The run writes an
`optimizer_graph.json` under `unified_viewer/OP output/`, which the interactive viewer
(`graph_viewer.html`) loads.
