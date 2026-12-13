using System;
using System.Collections.Generic;
using System.Windows;

namespace PPTService.Next.Overlay.Services
{
    /// <summary>
    /// C# 移植自 steveruizok/perfect-freehand（MIT）。
    /// 输入原始轨迹点，输出一圈闭合轮廓点；用 Path/StreamGeometry 填充即可，
    /// 不再依赖 WPF 原生 Stroke 的节点渲染。
    /// </summary>
    internal static class PerfectFreehand
    {
        private const double FixedPi = Math.PI + 0.0001;
        private const double RateOfPressureChange = 0.275;
        private const int StartCapSegments = 13;
        private const int EndCapSegments = 29;
        private const int CornerCapSegments = 13;
        private const double EndNoiseThreshold = 3;
        private const double MinStreamlineT = 0.15;
        private const double StreamlineTRange = 0.85;
        private const double MinRadius = 0.01;
        private const double DefaultFirstPressure = 0.25;
        private const double DefaultPressure = 0.5;

        internal sealed class Options
        {
            public double Size = 16;
            public double Thinning = 0.5;
            public double Smoothing = 0.5;
            public double Streamline = 0.5;
            public bool SimulatePressure = true;
            /// <summary>模拟压力的上限；0.5 表示慢笔最多保持基准粗细，不会越写越粗。</summary>
            public double SimulatedPressureMax = 1.0;
            public bool Last;
            public bool StartCap = true;
            public bool EndCap = true;
            public double StartTaper;
            public double EndTaper;
            /// <summary>起笔 taper 的曲线指数：1=线性；小于 1 时笔尖更快展开，粗笔不会像被削尖。</summary>
            public double StartTaperExponent = 1.0;
            /// <summary>拐角用斜接(miter)补角，直角不再被“咬掉”一块；中文默认关闭以保持原有毛笔感。</summary>
            public bool Miter;
            /// <summary>斜接长度上限（相对笔宽半径），超过则退化成斜切角，避免锐角出长尖刺。</summary>
            public double MiterLimit = 2.0;
            /// <summary>是否丢弃“累计长度不足一个笔宽”的起笔点（上游默认行为）。</summary>
            public bool SkipLeadingLength = true;

            /// <summary>笔锋最细保留的半径比例：0=收到尖点；大于 0 时收成一个圆润的笔尖。</summary>
            public double TaperFloor;
        }

        internal struct InputPoint
        {
            public double X;
            public double Y;
            public double Pressure;

            public InputPoint(double x, double y, double pressure)
            {
                X = x;
                Y = y;
                Pressure = pressure;
            }
        }

        private struct Vec
        {
            public double X;
            public double Y;

            public Vec(double x, double y)
            {
                X = x;
                Y = y;
            }

            public static Vec operator +(Vec a, Vec b) { return new Vec(a.X + b.X, a.Y + b.Y); }
            public static Vec operator -(Vec a, Vec b) { return new Vec(a.X - b.X, a.Y - b.Y); }
            public static Vec operator -(Vec a) { return new Vec(-a.X, -a.Y); }
            public static Vec operator *(Vec a, double n) { return new Vec(a.X * n, a.Y * n); }
            public static Vec operator /(Vec a, double n) { return new Vec(a.X / n, a.Y / n); }

            public static double Dot(Vec a, Vec b) { return a.X * b.X + a.Y * b.Y; }
            public static double Cross(Vec a, Vec b) { return a.X * b.Y - a.Y * b.X; }
            public static double Dist2(Vec a, Vec b) { double dx = a.X - b.X, dy = a.Y - b.Y; return dx * dx + dy * dy; }
            public static double Dist(Vec a, Vec b) { return Math.Sqrt(Dist2(a, b)); }
            public static Vec Per(Vec a) { return new Vec(a.Y, -a.X); }
            public static Vec Unit(Vec a) { double len = Math.Sqrt(a.X * a.X + a.Y * a.Y); return len == 0 ? new Vec(0, 0) : a / len; }
            public static Vec Lerp(Vec a, Vec b, double t) { return a + (b - a) * t; }
            public static Vec Project(Vec a, Vec direction, double distance) { return a + direction * distance; }

            public static Vec RotateAround(Vec point, Vec center, double radians)
            {
                double s = Math.Sin(radians);
                double c = Math.Cos(radians);
                double px = point.X - center.X;
                double py = point.Y - center.Y;
                return new Vec(px * c - py * s + center.X, px * s + py * c + center.Y);
            }

            public Point ToPoint() { return new Point(X, Y); }
        }

        private sealed class StrokePoint
        {
            public Vec Point;
            public double Pressure;
            public Vec Vector;
            public double Distance;
            public double RunningLength;
        }

        internal static List<Point> GetStroke(IList<InputPoint> input, Options options)
        {
            return GetOutline(GetStrokePoints(input, options), options);
        }

        private static bool IsValidPressure(double pressure)
        {
            return !double.IsNaN(pressure) && pressure >= 0;
        }

        private static List<StrokePoint> GetStrokePoints(IList<InputPoint> input, Options options)
        {
            var result = new List<StrokePoint>();
            if (input == null || input.Count == 0) return result;

            double t = MinStreamlineT + (1 - options.Streamline) * StreamlineTRange;
            var pts = new List<InputPoint>(input);

            if (pts.Count == 2)
            {
                InputPoint last = pts[1];
                pts.RemoveAt(1);
                for (int i = 1; i < 5; i++)
                {
                    pts.Add(new InputPoint(
                        pts[0].X + (last.X - pts[0].X) * i / 4.0,
                        pts[0].Y + (last.Y - pts[0].Y) * i / 4.0,
                        pts[0].Pressure));
                }
            }

            if (pts.Count == 1)
            {
                pts.Add(new InputPoint(pts[0].X + 1, pts[0].Y + 1, pts[0].Pressure));
            }

            // 很短的一笔（例如快速写的逗号）总长度不到一个笔宽，
            // 原算法会把前面的采样点全部丢掉，导致整笔几乎看不见；短笔不走该过滤。
            double inputLength = 0;
            for (int i = 1; i < pts.Count; i++)
            {
                double dx = pts[i].X - pts[i - 1].X;
                double dy = pts[i].Y - pts[i - 1].Y;
                inputLength += Math.Sqrt(dx * dx + dy * dy);
            }
            bool shortStroke = inputLength < options.Size * 1.5;

            var first = new StrokePoint
            {
                Point = new Vec(pts[0].X, pts[0].Y),
                Pressure = IsValidPressure(pts[0].Pressure) ? pts[0].Pressure : DefaultFirstPressure,
                Vector = new Vec(1, 1),
                Distance = 0,
                RunningLength = 0
            };
            result.Add(first);

            bool reachedMinimumLength = false;
            double runningLength = 0;
            StrokePoint prev = first;
            int max = pts.Count - 1;

            for (int i = 1; i < pts.Count; i++)
            {
                Vec point = options.Last && i == max
                    ? new Vec(pts[i].X, pts[i].Y)
                    : Vec.Lerp(prev.Point, new Vec(pts[i].X, pts[i].Y), t);

                if (point.X == prev.Point.X && point.Y == prev.Point.Y) continue;

                double distance = Vec.Dist(point, prev.Point);
                runningLength += distance;

                if (i < max && !reachedMinimumLength && !shortStroke && options.SkipLeadingLength)
                {
                    if (runningLength < options.Size) continue;
                    reachedMinimumLength = true;
                }

                var current = new StrokePoint
                {
                    Point = point,
                    Pressure = IsValidPressure(pts[i].Pressure) ? pts[i].Pressure : DefaultPressure,
                    Vector = Vec.Unit(prev.Point - point),
                    Distance = distance,
                    RunningLength = runningLength
                };
                result.Add(current);
                prev = current;
            }

            if (result.Count > 1)
                result[0].Vector = result[1].Vector;
            else
                result[0].Vector = new Vec(0, 0);

            return result;
        }

        private static double GetStrokeRadius(double size, double thinning, double pressure)
        {
            return size * (0.5 - thinning * (0.5 - pressure));
        }

        private static double SimulatePressure(double prevPressure, double distance, double size, double maxPressure)
        {
            double sp = Math.Min(1, distance / size);
            double rp = Math.Min(1, 1 - sp);
            double pressure = prevPressure + (rp - prevPressure) * (sp * RateOfPressureChange);
            return Math.Min(maxPressure, Math.Min(1, pressure));
        }

        private static double ComputeTaperDistance(double taper, double size, double totalLength)
        {
            if (taper <= 0) return 0;
            if (double.IsInfinity(taper)) return Math.Max(size, totalLength);
            return taper;
        }

        private static double ComputeInitialPressure(List<StrokePoint> points, bool simulate, double size, double maxPressure)
        {
            double acc = points[0].Pressure;
            int count = Math.Min(10, points.Count);
            for (int i = 0; i < count; i++)
            {
                double pressure = points[i].Pressure;
                if (simulate) pressure = SimulatePressure(acc, points[i].Distance, size, maxPressure);
                acc = (acc + pressure) / 2;
            }
            return acc;
        }

        private static List<Point> GetOutline(List<StrokePoint> points, Options options)
        {
            var output = new List<Point>();
            if (points.Count == 0 || options.Size <= 0) return output;

            double size = options.Size;
            double smoothing = options.Smoothing;
            double thinning = options.Thinning;
            double totalLength = points[points.Count - 1].RunningLength;
            double taperStart = ComputeTaperDistance(options.StartTaper, size, totalLength);
            double taperEnd = ComputeTaperDistance(options.EndTaper, size, totalLength);

            // 轮廓点用 Vec 计算，最后一次性转成 Point。
            var leftPts = new List<Vec>();
            var rightPts = new List<Vec>();

            double prevPressure = ComputeInitialPressure(points, options.SimulatePressure, size, options.SimulatedPressureMax);
            double radius = GetStrokeRadius(size, thinning, points[points.Count - 1].Pressure);
            double? firstRadius = null;

            Vec prevVector = points[0].Vector;
            Vec prevLeftPoint = points[0].Point;
            Vec prevRightPoint = prevLeftPoint;
            bool isPrevPointSharpCorner = false;

            for (int i = 0; i < points.Count; i++)
            {
                StrokePoint sp = points[i];
                double pressure = sp.Pressure;
                Vec point = sp.Point;
                Vec vector = sp.Vector;
                double distance = sp.Distance;
                double runningLength = sp.RunningLength;
                bool isLastPoint = i == points.Count - 1;

                if (!isLastPoint && totalLength - runningLength < EndNoiseThreshold) continue;

                if (thinning > 0)
                {
                    if (options.SimulatePressure)
                        pressure = SimulatePressure(prevPressure, distance, size, options.SimulatedPressureMax);
                    radius = GetStrokeRadius(size, thinning, pressure);
                }
                else
                {
                    radius = size / 2.0;
                }

                if (!firstRadius.HasValue) firstRadius = radius;

                double taperStartStrength = runningLength < taperStart
                    ? TaperStartEase(runningLength / taperStart, options.StartTaperExponent)
                    : 1;
                double taperEndStrength = totalLength - runningLength < taperEnd
                    ? TaperEndEase((totalLength - runningLength) / taperEnd)
                    : 1;

                // 笔锋最细保留 TaperFloor 的半径，收成一个圆润的笔尖而不是尖刺。
                double taperStrength = Math.Min(taperStartStrength, taperEndStrength);
                if (taperStrength < 1 && options.TaperFloor > 0)
                    taperStrength = options.TaperFloor + (1 - options.TaperFloor) * taperStrength;

                radius = Math.Max(MinRadius, radius * taperStrength);

                Vec nextVector = !isLastPoint ? points[i + 1].Vector : vector;
                double nextDpr = !isLastPoint ? Vec.Dot(vector, nextVector) : 1.0;
                double prevDpr = Vec.Dot(vector, prevVector);

                bool isPointSharpCorner = prevDpr < 0 && !isPrevPointSharpCorner;
                bool isNextPointSharpCorner = nextDpr < 0;

                // 直角/折角：原算法只对接近 180° 的反向做楔形补角，90° 折角会被两侧
                // 平均法线“咬掉”一块（英文 E/L/T/H 最明显）。这里优先用斜接补角，
                // 超过上限则退化成斜切角；接近原路折返的笔画仍交给下面的楔形分支。
                bool canMiter = options.Miter && !isLastPoint
                    && Math.Min(prevDpr, nextDpr) < 0.92
                    && prevDpr > -0.9 && nextDpr > -0.9;

                if (canMiter)
                {
                    isPrevPointSharpCorner = false;

                    Vec nIn = Vec.Per(vector) * radius;
                    Vec nOut = Vec.Per(nextVector) * radius;
                    Vec dirIn = -vector;
                    Vec dirOut = -nextVector;

                    leftPts.Add(point - nIn);
                    Vec miterLeft;
                    if (TryMiterPoint(point, -nIn, -nOut, dirIn, dirOut, radius, options.MiterLimit, out miterLeft))
                        leftPts.Add(miterLeft);
                    leftPts.Add(point - nOut);

                    rightPts.Add(point + nIn);
                    Vec miterRight;
                    if (TryMiterPoint(point, nIn, nOut, dirIn, dirOut, radius, options.MiterLimit, out miterRight))
                        rightPts.Add(miterRight);
                    rightPts.Add(point + nOut);

                    prevLeftPoint = leftPts[leftPts.Count - 1];
                    prevRightPoint = rightPts[rightPts.Count - 1];
                    prevPressure = pressure;
                    prevVector = vector;
                    continue;
                }

                if (isPointSharpCorner || isNextPointSharpCorner)
                {
                    Vec offset = Vec.Per(prevVector) * radius;
                    Vec tempLeft = point;
                    Vec tempRight = point;

                    for (int s = 0; s <= CornerCapSegments; s++)
                    {
                        double tt = (double)s / CornerCapSegments;
                        tempLeft = Vec.RotateAround(point - offset, point, FixedPi * tt);
                        tempRight = Vec.RotateAround(point + offset, point, FixedPi * -tt);
                        leftPts.Add(tempLeft);
                        rightPts.Add(tempRight);
                    }

                    prevLeftPoint = tempLeft;
                    prevRightPoint = tempRight;

                    if (isNextPointSharpCorner) isPrevPointSharpCorner = true;
                    continue;
                }

                isPrevPointSharpCorner = false;

                if (isLastPoint)
                {
                    Vec offset = Vec.Per(vector) * radius;
                    leftPts.Add(point - offset);
                    rightPts.Add(point + offset);
                    continue;
                }

                Vec normal = Vec.Per(Vec.Lerp(nextVector, vector, nextDpr)) * radius;

                Vec tempLeftPoint = point - normal;
                if (i <= 1 || Vec.Dist2(prevLeftPoint, tempLeftPoint) > size * smoothing * (size * smoothing))
                {
                    leftPts.Add(tempLeftPoint);
                    prevLeftPoint = tempLeftPoint;
                }

                Vec tempRightPoint = point + normal;
                if (i <= 1 || Vec.Dist2(prevRightPoint, tempRightPoint) > size * smoothing * (size * smoothing))
                {
                    rightPts.Add(tempRightPoint);
                    prevRightPoint = tempRightPoint;
                }

                prevPressure = pressure;
                prevVector = vector;
            }

            Vec firstPoint = points[0].Point;
            Vec lastPoint = points.Count > 1
                ? points[points.Count - 1].Point
                : points[0].Point + new Vec(1, 1);

            var startCap = new List<Vec>();
            var endCap = new List<Vec>();

            if (points.Count == 1)
            {
                if ((taperStart <= 0 && taperEnd <= 0) || options.Last)
                {
                    double dotRadius = firstRadius.HasValue ? firstRadius.Value : radius;
                    return DrawDot(firstPoint, dotRadius);
                }
            }
            else
            {
                if (taperStart <= 0)
                {
                    if (options.StartCap && rightPts.Count > 0)
                        startCap.AddRange(DrawRoundStartCap(firstPoint, rightPts[0], StartCapSegments));
                    else if (leftPts.Count > 0 && rightPts.Count > 0)
                        startCap.AddRange(DrawFlatStartCap(firstPoint, leftPts[0], rightPts[0]));
                }
                else if (options.TaperFloor > 0 && options.StartCap && rightPts.Count > 0)
                {
                    // 笔锋保留了最小半径：补一个圆头，起笔不会变成平切口。
                    startCap.AddRange(DrawRoundStartCap(firstPoint, rightPts[0], StartCapSegments));
                }

                Vec direction = Vec.Per(-points[points.Count - 1].Vector);
                if (taperEnd > 0)
                {
                    if (options.TaperFloor > 0 && options.EndCap)
                        endCap.AddRange(DrawRoundEndCap(lastPoint, direction, radius, EndCapSegments));
                    else
                        endCap.Add(lastPoint);
                }
                else if (options.EndCap)
                {
                    endCap.AddRange(DrawRoundEndCap(lastPoint, direction, radius, EndCapSegments));
                }
                else
                {
                    endCap.AddRange(DrawFlatEndCap(lastPoint, direction, radius));
                }
            }

            for (int i = 0; i < leftPts.Count; i++) output.Add(leftPts[i].ToPoint());
            for (int i = 0; i < endCap.Count; i++) output.Add(endCap[i].ToPoint());
            for (int i = rightPts.Count - 1; i >= 0; i--) output.Add(rightPts[i].ToPoint());
            for (int i = 0; i < startCap.Count; i++) output.Add(startCap[i].ToPoint());
            return output;
        }

        /// <summary>
        /// 求两条偏移线的交点，用作斜接拐角。长度超过 limit × 半径时返回 false，
        /// 调用方退化为斜切角（比原地“咬掉”更接近硬笔直角）。
        /// </summary>
        private static bool TryMiterPoint(Vec corner, Vec offsetIn, Vec offsetOut,
            Vec dirIn, Vec dirOut, double radius, double limit, out Vec point)
        {
            point = corner;
            double denom = Vec.Cross(dirIn, dirOut);
            if (Math.Abs(denom) < 1e-6) return false;

            Vec start = corner + offsetIn;
            Vec delta = (corner + offsetOut) - start;
            double a = Vec.Cross(delta, dirOut) / denom;
            point = start + dirIn * a;

            double ratio = Vec.Dist(point, corner) / Math.Max(0.001, radius);
            return ratio <= limit && !double.IsNaN(point.X) && !double.IsNaN(point.Y);
        }

        private static double TaperStartEase(double t, double exponent)
        {
            if (t <= 0) return 0;
            if (t >= 1) return 1;
            // 指数 < 1 时前段更快变粗：起笔是短而圆的笔锋，不是细长尖刺。
            return exponent == 1 ? t : Math.Pow(t, exponent);
        }

        private static double TaperEndEase(double t)
        {
            // t: 1 = 收笔区起点，0 = 笔尖；平滑收到 0 才形成真正的笔锋。
            return t * t * (3 - 2 * t);
        }

        private static List<Point> DrawDot(Vec center, double radius)
        {
            var points = new List<Point>();
            Vec offsetPoint = center + new Vec(1, 1);
            Vec start = Vec.Project(center, Vec.Unit(Vec.Per(center - offsetPoint)), -radius);
            double step = 1.0 / StartCapSegments;
            for (double t = step; t <= 1.0 + 1e-9; t += step)
                points.Add(Vec.RotateAround(start, center, FixedPi * 2 * t).ToPoint());
            return points;
        }

        private static List<Vec> DrawRoundStartCap(Vec center, Vec rightPoint, int segments)
        {
            var cap = new List<Vec>();
            double step = 1.0 / segments;
            for (double t = step; t <= 1.0 + 1e-9; t += step)
                cap.Add(Vec.RotateAround(rightPoint, center, FixedPi * t));
            return cap;
        }

        private static List<Vec> DrawRoundEndCap(Vec center, Vec direction, double radius, int segments)
        {
            var cap = new List<Vec>();
            Vec start = Vec.Project(center, direction, radius);
            double step = 1.0 / segments;
            for (double t = step; t < 1.0; t += step)
                cap.Add(Vec.RotateAround(start, center, FixedPi * 3 * t));
            return cap;
        }

        private static List<Vec> DrawFlatStartCap(Vec center, Vec leftPoint, Vec rightPoint)
        {
            Vec corners = leftPoint - rightPoint;
            Vec offsetA = corners * 0.5;
            Vec offsetB = corners * 0.51;
            return new List<Vec>
            {
                center - offsetA,
                center - offsetB,
                center + offsetB,
                center + offsetA
            };
        }

        private static List<Vec> DrawFlatEndCap(Vec center, Vec direction, double radius)
        {
            return new List<Vec>
            {
                center + direction * radius,
                center + direction * (radius * 0.99),
                center - direction * (radius * 0.99),
                center - direction * radius
            };
        }
    }
}
