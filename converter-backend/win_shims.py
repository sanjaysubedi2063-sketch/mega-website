import sys, types
import numpy as np

def _install_appcontrol_shims():
    try:
        import scipy.optimize._lsap  # noqa: F401
    except Exception:
        mod = types.ModuleType("scipy.optimize._lsap")
        def linear_sum_assignment(cost_matrix, maximize=False):
            cost = np.asarray(cost_matrix, dtype=float)
            if cost.ndim != 2:
                raise ValueError("expected a 2-D array")
            if maximize:
                cost = -cost
            nr, nc = cost.shape
            if nr == 0 or nc == 0:
                return np.array([], dtype=np.intp), np.array([], dtype=np.intp)
            transposed = False
            if nr > nc:
                cost = cost.T
                nr, nc = nc, nr
                transposed = True
            u = np.zeros(nr + 1)
            v = np.zeros(nc + 1)
            p = np.zeros(nc + 1, dtype=int)
            way = np.zeros(nc + 1, dtype=int)
            for i in range(1, nr + 1):
                p[0] = i
                j0 = 0
                minv = np.full(nc + 1, np.inf)
                used = np.zeros(nc + 1, dtype=bool)
                while True:
                    used[j0] = True
                    i0 = p[j0]
                    delta = np.inf
                    j1 = 0
                    for j in range(1, nc + 1):
                        if not used[j]:
                            cur = cost[i0 - 1, j - 1] - u[i0] - v[j]
                            if cur < minv[j]:
                                minv[j] = cur
                                way[j] = j0
                            if minv[j] < delta:
                                delta = minv[j]
                                j1 = j
                    for j in range(nc + 1):
                        if used[j]:
                            u[p[j]] += delta
                            v[j] -= delta
                        else:
                            minv[j] -= delta
                    j0 = j1
                    if p[j0] == 0:
                        break
                while True:
                    j1 = way[j0]
                    p[j0] = p[j1]
                    j0 = j1
                    if j0 == 0:
                        break
            row_ind = np.empty(nr, dtype=np.intp)
            col_ind = np.empty(nr, dtype=np.intp)
            for j in range(1, nc + 1):
                if p[j] > 0:
                    row_ind[p[j] - 1] = p[j] - 1
                    col_ind[p[j] - 1] = j - 1
            if transposed:
                return col_ind, row_ind
            return row_ind, col_ind
        mod.linear_sum_assignment = linear_sum_assignment
        sys.modules["scipy.optimize._lsap"] = mod

_install_appcontrol_shims()
