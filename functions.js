/* ContourLookup custom function for Excel on the web.
 * Formula:
 * =ENGINE.CONTOURLOOKUP(Xq,Yq,XRange,YRange,ZRange)
 *
 * XRange, YRange and ZRange must be equally sized, single-column or
 * single-row ranges containing scattered (X,Y,Z) records.
 * The function performs bilinear interpolation on the nearest enclosing
 * rectangular cell. It does not extrapolate.
 */

function contourLookup(xq, yq, xValues, yValues, zValues) {
  const TOL = 1e-9;

  const xqNum = Number(xq);
  const yqNum = Number(yq);

  if (!Number.isFinite(xqNum) || !Number.isFinite(yqNum)) {
    throw new CustomFunctions.Error(CustomFunctions.ErrorCode.invalidValue);
  }

  const xs = flattenRange(xValues);
  const ys = flattenRange(yValues);
  const zs = flattenRange(zValues);

  if (xs.length === 0 || xs.length !== ys.length || xs.length !== zs.length) {
    throw new CustomFunctions.Error(CustomFunctions.ErrorCode.invalidValue);
  }

  const points = [];
  for (let i = 0; i < xs.length; i++) {
    const x = Number(xs[i]);
    const y = Number(ys[i]);
    const z = Number(zs[i]);

    // Ignore blank or non-numeric rows.
    if (xs[i] === "" || ys[i] === "" || zs[i] === "" ||
        xs[i] === null || ys[i] === null || zs[i] === null ||
        !Number.isFinite(x) || !Number.isFinite(y) || !Number.isFinite(z)) {
      continue;
    }
    points.push({ x, y, z });
  }

  if (points.length === 0) {
    throw new CustomFunctions.Error(CustomFunctions.ErrorCode.notAvailable);
  }

  const uniqueX = [...new Set(points.map(p => p.x))].sort((a, b) => a - b);
  const uniqueY = [...new Set(points.map(p => p.y))].sort((a, b) => a - b);

  const xBounds = findBounds(uniqueX, xqNum, TOL);
  const yBounds = findBounds(uniqueY, yqNum, TOL);

  if (!xBounds || !yBounds) {
    throw new CustomFunctions.Error(CustomFunctions.ErrorCode.notAvailable);
  }

  const [x1, x2] = xBounds;
  const [y1, y2] = yBounds;

  const z11 = findZ(points, x1, y1, TOL);
  const z21 = findZ(points, x2, y1, TOL);
  const z12 = findZ(points, x1, y2, TOL);
  const z22 = findZ(points, x2, y2, TOL);

  if ([z11, z21, z12, z22].some(v => v === null)) {
    throw new CustomFunctions.Error(CustomFunctions.ErrorCode.notAvailable);
  }

  const tx = Math.abs(x2 - x1) <= TOL ? 0 : (xqNum - x1) / (x2 - x1);
  const ty = Math.abs(y2 - y1) <= TOL ? 0 : (yqNum - y1) / (y2 - y1);

  return z11 * (1 - tx) * (1 - ty) +
         z21 * tx * (1 - ty) +
         z12 * (1 - tx) * ty +
         z22 * tx * ty;
}

function flattenRange(value) {
  if (!Array.isArray(value)) return [value];
  const result = [];
  for (const row of value) {
    if (Array.isArray(row)) {
      for (const cell of row) result.push(cell);
    } else {
      result.push(row);
    }
  }
  return result;
}

function findBounds(values, q, tol) {
  let lower = null;
  let upper = null;

  for (const value of values) {
    if (Math.abs(value - q) <= tol) return [value, value];
    if (value < q && (lower === null || value > lower)) lower = value;
    if (value > q && (upper === null || value < upper)) upper = value;
  }

  if (lower === null || upper === null) return null; // no extrapolation
  return [lower, upper];
}

function findZ(points, x, y, tol) {
  const matches = points.filter(p => Math.abs(p.x - x) <= tol &&
                                     Math.abs(p.y - y) <= tol);
  if (matches.length === 0) return null;
  // Duplicate coordinate pairs are ambiguous: reject rather than silently
  // choosing an arbitrary measurement.
  if (matches.length > 1) return null;
  return matches[0].z;
}

CustomFunctions.associate("CONTOURLOOKUP", contourLookup);
