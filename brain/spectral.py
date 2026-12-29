"""Spectral graph methods on the competition/scarcity graph.

The graph Laplacian's low eigenvectors describe the "vibrational modes" of the network:
  * algebraic connectivity (Fiedler value, lambda_2) — how hard the bottleneck network
    is to split; small => a natural cleavage exists.
  * the Fiedler vector — the principal two-way split of the whole competition network.
  * a spectral embedding (first non-trivial eigenvectors as coordinates) — a global,
    smooth 2-D layout where products that compete land near each other. This is the
    connectomics "diffusion/spectral embedding" and drives a spectral LAYOUT in the viewer.
"""
import numpy as np
import networkx as nx
from scipy.sparse.linalg import eigsh


def spectral(C, k=6):
    if C.number_of_nodes() < 4 or C.number_of_edges() == 0:
        return {"error": "graph too small for spectral analysis"}

    comps = sorted(nx.connected_components(C), key=len, reverse=True)
    Cc = C.subgraph(comps[0]).copy()          # spectral layout needs a connected graph
    nodes = list(Cc.nodes())
    n = len(nodes)
    L = nx.normalized_laplacian_matrix(Cc, nodelist=nodes, weight="weight").astype(float).tocsc()
    kk = min(max(3, k), n - 2)

    try:                                       # shift-invert just below 0 = smallest eigenvalues
        vals, vecs = eigsh(L, k=kk, sigma=-1e-6, which="LM")
    except Exception:
        vals, vecs = eigsh(L, k=kk, which="SM")

    order = np.argsort(vals)
    vals, vecs = vals[order], vecs[:, order]
    nontrivial = [i for i in range(len(vals)) if vals[i] > 1e-8] or [min(1, kk - 1)]
    f1 = nontrivial[0]
    f2 = nontrivial[1] if len(nontrivial) > 1 else min(f1 + 1, kk - 1)

    lam2 = float(vals[f1])
    e1, e2, fvec = vecs[:, f1], vecs[:, f2], vecs[:, f1]

    def _norm(a):
        lo, hi = float(a.min()), float(a.max())
        return (a - lo) / (hi - lo) if hi > lo else a * 0.0
    nx1, nx2 = _norm(e1), _norm(e2)

    coords = {nodes[i]: [round(float(nx1[i]), 4), round(float(nx2[i]), 4)] for i in range(n)}
    side = {nodes[i]: (1 if fvec[i] >= 0 else 0) for i in range(n)}
    a = sum(1 for v in side.values() if v == 1)

    return {
        "component_size": n,
        "num_components": len(comps),
        "algebraic_connectivity": round(lam2, 6),
        "eigenvalues": [round(float(v), 6) for v in vals[:kk]],
        "coords": coords,                      # 0..1 spectral layout, per node
        "bisection": side,                     # Fiedler two-way split (1 / 0)
        "bisection_split": [a, n - a],
    }
