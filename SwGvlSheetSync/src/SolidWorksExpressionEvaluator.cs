using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace SwGvlSheetSync
{
    /// <summary>
    /// Unidades lineares suportadas para exibicao na coluna 'Evaluates to'.
    /// Internamente, o avaliador normaliza todo comprimento para milimetros (mm) e todo angulo para graus (deg).
    /// </summary>
    public enum SwLinearUnit
    {
        Millimeters,
        Centimeters,
        Meters,
        Inches,
        Feet,
        Microns
    }

    /// <summary>
    /// Grandeza fisica avaliada com rastreamento dimensional exato.
    /// - LengthPower = 1 -> Comprimento (mm), LengthPower = 2 -> Area (mm^2), etc.
    /// - AnglePower = 1 -> Angulo (deg).
    /// - Ambos 0 -> Adimensional (contagens, fatores, razoes).
    ///
    /// Rastrear potencias dimensionais permite avaliar corretamente formulas como Pitagoras:
    /// sqr(30mm^2 + 40mm^2) -> sqr(2500 mm^2) -> 50mm (LengthPower cai de 2 para 1).
    /// </summary>
    public struct SwQuantity
    {
        public double Value;
        public int LengthPower;
        public int AnglePower;

        public SwQuantity(double value, int lengthPower, int anglePower)
        {
            Value = value;
            LengthPower = lengthPower;
            AnglePower = anglePower;
        }

        public bool IsDimensionless { get { return LengthPower == 0 && AnglePower == 0; } }
        public bool IsLength { get { return LengthPower == 1 && AnglePower == 0; } }
        public bool IsAngle { get { return LengthPower == 0 && AnglePower == 1; } }

        /// <summary>Formata o valor na unidade linear alvo do documento SOLIDWORKS.</summary>
        public string Format(SwLinearUnit targetLinearUnit)
        {
            if (double.IsNaN(Value) || double.IsInfinity(Value))
                return "#ERRO";

            if (IsLength)
            {
                double converted = SolidWorksExpressionEvaluator.FromMillimeters(Value, targetLinearUnit);
                string suffix = SolidWorksExpressionEvaluator.GetUnitSuffix(targetLinearUnit);
                return FormatNumber(converted) + suffix;
            }

            if (IsAngle)
            {
                return FormatNumber(Value) + "deg";
            }

            if (LengthPower != 0 && AnglePower == 0)
            {
                double factor = SolidWorksExpressionEvaluator.FromMillimeters(1.0, targetLinearUnit);
                double converted = Value * Math.Pow(factor, LengthPower);
                string suffix = SolidWorksExpressionEvaluator.GetUnitSuffix(targetLinearUnit);
                return FormatNumber(converted) + suffix + "^" + LengthPower;
            }

            return FormatNumber(Value);
        }

        private static string FormatNumber(double v)
        {
            if (Math.Abs(v) < 1e-12) v = 0.0;
            double rounded = Math.Round(v, 6, MidpointRounding.AwayFromZero);
            return rounded.ToString("0.######", CultureInfo.InvariantCulture);
        }
    }

    /// <summary>
    /// Representa uma linha de variavel ja extraida da planilha e avaliada para exibicao em 'Evaluates to'.
    /// </summary>
    public class EvaluatedVariableRow
    {
        public int RowNumber { get; set; }
        public string VarName { get; set; }
        public string RawExpression { get; set; }
        public string EvaluatesTo { get; set; }
        public string Comment { get; set; }
        public bool HasError { get; set; }
        public string ErrorMessage { get; set; }
    }

    /// <summary>
    /// Avaliador proprio de expressoes do SOLIDWORKS Equations com conversao automatica de unidades.
    /// Suporta:
    /// - Unidades: mm, cm, m, um, in, ft, deg, rad
    /// - Referencias a variaveis entre aspas em qualquer ordem (com deteccao de ciclo)
    /// - Operadores: +, -, *, /, ^, parenteses, comparacoes (=, <>, !=, <, <=, >, >=)
    /// - Funcoes: sqr/sqrt, abs, int, round, sgn, sin, cos, tan, asin, acos, atan/atn, min, max, iif/if, pi
    /// </summary>
    public static class SolidWorksExpressionEvaluator
    {
        public static double ToMillimetersFactor(SwLinearUnit unit)
        {
            switch (unit)
            {
                case SwLinearUnit.Millimeters: return 1.0;
                case SwLinearUnit.Centimeters: return 10.0;
                case SwLinearUnit.Meters: return 1000.0;
                case SwLinearUnit.Inches: return 25.4;
                case SwLinearUnit.Feet: return 304.8;
                case SwLinearUnit.Microns: return 0.001;
                default: return 1.0;
            }
        }

        public static double FromMillimeters(double mmValue, SwLinearUnit targetUnit)
        {
            return mmValue / ToMillimetersFactor(targetUnit);
        }

        public static string GetUnitSuffix(SwLinearUnit unit)
        {
            switch (unit)
            {
                case SwLinearUnit.Millimeters: return "mm";
                case SwLinearUnit.Centimeters: return "cm";
                case SwLinearUnit.Meters: return "m";
                case SwLinearUnit.Inches: return "in";
                case SwLinearUnit.Feet: return "ft";
                case SwLinearUnit.Microns: return "um";
                default: return "mm";
            }
        }

        /// <summary>
        /// Avalia todas as variaveis de uma aba resolvendo dependencias entre elas e preenchendo EvaluatesTo.
        /// </summary>
        public static List<EvaluatedVariableRow> EvaluateAll(List<EvaluatedVariableRow> rows, SwLinearUnit targetUnit)
        {
            var exprMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var r in rows)
            {
                if (!string.IsNullOrWhiteSpace(r.VarName) && !exprMap.ContainsKey(r.VarName))
                    exprMap[r.VarName] = r.RawExpression ?? "";
            }

            var cache = new Dictionary<string, SwQuantity>(StringComparer.OrdinalIgnoreCase);
            var errCache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var visiting = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var r in rows)
            {
                if (string.IsNullOrWhiteSpace(r.VarName))
                    continue;

                try
                {
                    SwQuantity q = ResolveVariable(r.VarName, exprMap, cache, errCache, visiting, targetUnit);
                    r.EvaluatesTo = q.Format(targetUnit);
                    r.HasError = false;
                    r.ErrorMessage = "";
                }
                catch (Exception ex)
                {
                    r.HasError = true;
                    r.ErrorMessage = ex.Message;
                    r.EvaluatesTo = "#ERRO: " + ex.Message;
                }
            }

            return rows;
        }

        private static SwQuantity ResolveVariable(
            string varName,
            Dictionary<string, string> exprMap,
            Dictionary<string, SwQuantity> cache,
            Dictionary<string, string> errCache,
            HashSet<string> visiting,
            SwLinearUnit targetUnit)
        {
            SwQuantity cached;
            if (cache.TryGetValue(varName, out cached))
                return cached;

            string prevErr;
            if (errCache.TryGetValue(varName, out prevErr))
                throw new InvalidOperationException(prevErr);

            string expr;
            if (!exprMap.TryGetValue(varName, out expr))
                throw new InvalidOperationException("Variavel nao encontrada: \"" + varName + "\"");

            if (!visiting.Add(varName))
                throw new InvalidOperationException("Referencia circular em \"" + varName + "\"");

            try
            {
                var parser = new ExprParser(expr, targetUnit, name =>
                    ResolveVariable(name, exprMap, cache, errCache, visiting, targetUnit));
                SwQuantity result = parser.Parse();
                cache[varName] = result;
                return result;
            }
            catch (Exception ex)
            {
                errCache[varName] = ex.Message;
                throw;
            }
            finally
            {
                visiting.Remove(varName);
            }
        }

        private enum TokenType
        {
            Number,
            Variable,
            Identifier,
            Plus,
            Minus,
            Star,
            Slash,
            Caret,
            LParen,
            RParen,
            Comma,
            Eq,
            NotEq,
            Lt,
            LtEq,
            Gt,
            GtEq,
            End
        }

        private struct Token
        {
            public TokenType Type;
            public string Text;
            public double NumericValue;
            public string UnitSuffix;
        }

        /// <summary>
        /// Parser descendente recursivo com precedencia padrao:
        /// Comparison -> AddSub -> MulDiv -> Unary -> Power -> Primary
        /// </summary>
        private class ExprParser
        {
            private readonly List<Token> _tokens;
            private int _pos;
            private readonly SwLinearUnit _targetUnit;
            private readonly Func<string, SwQuantity> _varResolver;

            public ExprParser(string expression, SwLinearUnit targetUnit, Func<string, SwQuantity> varResolver)
            {
                _targetUnit = targetUnit;
                _varResolver = varResolver;
                _tokens = Tokenize(expression ?? "");
                _pos = 0;
            }

            public SwQuantity Parse()
            {
                if (_tokens.Count == 0 || Current.Type == TokenType.End)
                    throw new InvalidOperationException("Expressao vazia");

                SwQuantity val = ParseComparison();
                if (Current.Type != TokenType.End)
                    throw new InvalidOperationException("Token inesperado: '" + Current.Text + "'");

                return val;
            }

            private Token Current { get { return _pos < _tokens.Count ? _tokens[_pos] : new Token { Type = TokenType.End, Text = "" }; } }

            private Token Consume()
            {
                Token t = Current;
                _pos++;
                return t;
            }

            private SwQuantity ParseComparison()
            {
                SwQuantity left = ParseAddSub();
                while (Current.Type == TokenType.Eq || Current.Type == TokenType.NotEq ||
                       Current.Type == TokenType.Lt || Current.Type == TokenType.LtEq ||
                       Current.Type == TokenType.Gt || Current.Type == TokenType.GtEq)
                {
                    TokenType op = Consume().Type;
                    SwQuantity right = ParseAddSub();
                    AlignForAddOrCompare(ref left, ref right);

                    bool res = false;
                    const double eps = 1e-9;
                    switch (op)
                    {
                        case TokenType.Eq: res = Math.Abs(left.Value - right.Value) <= eps; break;
                        case TokenType.NotEq: res = Math.Abs(left.Value - right.Value) > eps; break;
                        case TokenType.Lt: res = left.Value < right.Value - eps; break;
                        case TokenType.LtEq: res = left.Value <= right.Value + eps; break;
                        case TokenType.Gt: res = left.Value > right.Value + eps; break;
                        case TokenType.GtEq: res = left.Value >= right.Value - eps; break;
                    }
                    left = new SwQuantity(res ? 1.0 : 0.0, 0, 0);
                }
                return left;
            }

            private SwQuantity ParseAddSub()
            {
                SwQuantity left = ParseMulDiv();
                while (Current.Type == TokenType.Plus || Current.Type == TokenType.Minus)
                {
                    TokenType op = Consume().Type;
                    SwQuantity right = ParseMulDiv();
                    AlignForAddOrCompare(ref left, ref right);

                    double v = op == TokenType.Plus ? (left.Value + right.Value) : (left.Value - right.Value);
                    left = new SwQuantity(v, left.LengthPower, left.AnglePower);
                }
                return left;
            }

            /// <summary>
            /// Garante compatibilidade dimensional em somas/subtracoes/comparacoes.
            /// Seguindo o comportamento do SOLIDWORKS, um numero sem unidade somado a um comprimento
            /// assume a unidade linear do documento (ex: "Largura" - 20 com doc em mm = "Largura" - 20mm).
            /// </summary>
            private void AlignForAddOrCompare(ref SwQuantity left, ref SwQuantity right)
            {
                if (left.LengthPower == right.LengthPower && left.AnglePower == right.AnglePower)
                    return;

                if (left.IsLength && right.IsDimensionless)
                {
                    right = new SwQuantity(right.Value * ToMillimetersFactor(_targetUnit), 1, 0);
                    return;
                }
                if (right.IsLength && left.IsDimensionless)
                {
                    left = new SwQuantity(left.Value * ToMillimetersFactor(_targetUnit), 1, 0);
                    return;
                }
                if (left.IsAngle && right.IsDimensionless)
                {
                    right = new SwQuantity(right.Value, 0, 1);
                    return;
                }
                if (right.IsAngle && left.IsDimensionless)
                {
                    left = new SwQuantity(left.Value, 0, 1);
                    return;
                }

                throw new InvalidOperationException("Unidades incompativeis na soma/comparacao");
            }

            private SwQuantity ParseMulDiv()
            {
                SwQuantity left = ParseUnary();
                while (Current.Type == TokenType.Star || Current.Type == TokenType.Slash)
                {
                    TokenType op = Consume().Type;
                    SwQuantity right = ParseUnary();
                    if (op == TokenType.Star)
                    {
                        left = new SwQuantity(
                            left.Value * right.Value,
                            left.LengthPower + right.LengthPower,
                            left.AnglePower + right.AnglePower);
                    }
                    else
                    {
                        if (Math.Abs(right.Value) < 1e-15)
                            throw new InvalidOperationException("Divisao por zero");
                        left = new SwQuantity(
                            left.Value / right.Value,
                            left.LengthPower - right.LengthPower,
                            left.AnglePower - right.AnglePower);
                    }
                }
                return left;
            }

            private SwQuantity ParseUnary()
            {
                if (Current.Type == TokenType.Plus)
                {
                    Consume();
                    return ParseUnary();
                }
                if (Current.Type == TokenType.Minus)
                {
                    Consume();
                    SwQuantity q = ParseUnary();
                    return new SwQuantity(-q.Value, q.LengthPower, q.AnglePower);
                }
                return ParsePower();
            }

            private SwQuantity ParsePower()
            {
                SwQuantity baseVal = ParsePrimary();
                if (Current.Type == TokenType.Caret)
                {
                    Consume();
                    SwQuantity expVal = ParseUnary();
                    if (!expVal.IsDimensionless)
                        throw new InvalidOperationException("Expoente deve ser adimensional");

                    int intExp = (int)Math.Round(expVal.Value);
                    bool isIntExp = Math.Abs(expVal.Value - intExp) < 1e-9;

                    double v = Math.Pow(baseVal.Value, expVal.Value);
                    if (baseVal.IsDimensionless)
                        return new SwQuantity(v, 0, 0);

                    if (isIntExp)
                        return new SwQuantity(v, baseVal.LengthPower * intExp, baseVal.AnglePower * intExp);

                    return new SwQuantity(v, 0, 0);
                }
                return baseVal;
            }

            private SwQuantity ParsePrimary()
            {
                Token t = Current;
                if (t.Type == TokenType.Number)
                {
                    Consume();
                    return MakeQuantityFromLiteral(t.NumericValue, t.UnitSuffix);
                }

                if (t.Type == TokenType.Variable)
                {
                    Consume();
                    return _varResolver(t.Text);
                }

                if (t.Type == TokenType.LParen)
                {
                    Consume();
                    SwQuantity inner = ParseComparison();
                    if (Current.Type != TokenType.RParen)
                        throw new InvalidOperationException("Faltou fechar parentese ')'");
                    Consume();

                    // Permite unidade colada apos parentese, ex: (1/4)in ou (10 + 5)mm
                    if (Current.Type == TokenType.Identifier && IsKnownUnit(Current.Text) && inner.IsDimensionless)
                    {
                        string u = Consume().Text;
                        return MakeQuantityFromLiteral(inner.Value, u);
                    }
                    return inner;
                }

                if (t.Type == TokenType.Identifier)
                {
                    string ident = Consume().Text.ToLowerInvariant();
                    if (ident == "pi")
                        return new SwQuantity(Math.PI, 0, 0);

                    if (Current.Type != TokenType.LParen)
                        throw new InvalidOperationException("Identificador desconhecido: '" + t.Text + "' (use aspas para variaveis)");

                    Consume(); // '('
                    var args = new List<SwQuantity>();
                    if (Current.Type != TokenType.RParen)
                    {
                        args.Add(ParseComparison());
                        while (Current.Type == TokenType.Comma)
                        {
                            Consume();
                            args.Add(ParseComparison());
                        }
                    }
                    if (Current.Type != TokenType.RParen)
                        throw new InvalidOperationException("Faltou ')' na funcao " + ident);
                    Consume();

                    return EvalFunction(ident, args);
                }

                throw new InvalidOperationException("Expressao invalida proximo a '" + t.Text + "'");
            }

            private SwQuantity EvalFunction(string fn, List<SwQuantity> args)
            {
                switch (fn)
                {
                    case "sqr":
                    case "sqrt":
                        RequireArgs(fn, args, 1);
                        if (args[0].Value < 0) throw new InvalidOperationException("Raiz quadrada de numero negativo");
                        int lp = (args[0].LengthPower % 2 == 0) ? (args[0].LengthPower / 2) : 0;
                        int ap = (args[0].AnglePower % 2 == 0) ? (args[0].AnglePower / 2) : 0;
                        return new SwQuantity(Math.Sqrt(args[0].Value), lp, ap);

                    case "abs":
                        RequireArgs(fn, args, 1);
                        return new SwQuantity(Math.Abs(args[0].Value), args[0].LengthPower, args[0].AnglePower);

                    case "int":
                        RequireArgs(fn, args, 1);
                        return new SwQuantity(Math.Floor(args[0].Value), args[0].LengthPower, args[0].AnglePower);

                    case "round":
                        RequireArgs(fn, args, 1);
                        return new SwQuantity(Math.Round(args[0].Value, MidpointRounding.AwayFromZero), args[0].LengthPower, args[0].AnglePower);

                    case "sgn":
                        RequireArgs(fn, args, 1);
                        return new SwQuantity(Math.Sign(args[0].Value), 0, 0);

                    case "sin":
                        RequireArgs(fn, args, 1);
                        return new SwQuantity(Math.Sin(ToRadians(args[0])), 0, 0);

                    case "cos":
                        RequireArgs(fn, args, 1);
                        return new SwQuantity(Math.Cos(ToRadians(args[0])), 0, 0);

                    case "tan":
                        RequireArgs(fn, args, 1);
                        return new SwQuantity(Math.Tan(ToRadians(args[0])), 0, 0);

                    case "asin":
                        RequireArgs(fn, args, 1);
                        return new SwQuantity(Math.Asin(args[0].Value) * 180.0 / Math.PI, 0, 1);

                    case "acos":
                        RequireArgs(fn, args, 1);
                        return new SwQuantity(Math.Acos(args[0].Value) * 180.0 / Math.PI, 0, 1);

                    case "atan":
                    case "atn":
                        RequireArgs(fn, args, 1);
                        return new SwQuantity(Math.Atan(args[0].Value) * 180.0 / Math.PI, 0, 1);

                    case "min":
                        if (args.Count < 2) throw new InvalidOperationException("min() precisa de pelo menos 2 argumentos");
                        SwQuantity minQ = args[0];
                        for (int i = 1; i < args.Count; i++)
                        {
                            SwQuantity cand = args[i];
                            AlignForAddOrCompare(ref minQ, ref cand);
                            if (cand.Value < minQ.Value) minQ = cand;
                        }
                        return minQ;

                    case "max":
                        if (args.Count < 2) throw new InvalidOperationException("max() precisa de pelo menos 2 argumentos");
                        SwQuantity maxQ = args[0];
                        for (int i = 1; i < args.Count; i++)
                        {
                            SwQuantity cand = args[i];
                            AlignForAddOrCompare(ref maxQ, ref cand);
                            if (cand.Value > maxQ.Value) maxQ = cand;
                        }
                        return maxQ;

                    case "iif":
                    case "if":
                        RequireArgs(fn, args, 3);
                        return Math.Abs(args[0].Value) > 1e-12 ? args[1] : args[2];

                    default:
                        throw new InvalidOperationException("Funcao nao suportada: " + fn);
                }
            }

            private static void RequireArgs(string fn, List<SwQuantity> args, int expected)
            {
                if (args.Count != expected)
                    throw new InvalidOperationException(string.Format("{0}() espera {1} argumento(s)", fn, expected));
            }

            private static double ToRadians(SwQuantity q)
            {
                // Valores com AnglePower=1 estao internamente em graus; valores adimensionais ja sao radianos
                return q.IsAngle ? (q.Value * Math.PI / 180.0) : q.Value;
            }

            private static bool IsKnownUnit(string text)
            {
                switch ((text ?? "").ToLowerInvariant())
                {
                    case "mm":
                    case "cm":
                    case "m":
                    case "um":
                    case "\u00B5m":
                    case "in":
                    case "ft":
                    case "deg":
                    case "\u00B0":
                    case "rad":
                        return true;
                    default:
                        return false;
                }
            }

            private static SwQuantity MakeQuantityFromLiteral(double val, string unit)
            {
                switch ((unit ?? "").ToLowerInvariant())
                {
                    case "": return new SwQuantity(val, 0, 0);
                    case "mm": return new SwQuantity(val, 1, 0);
                    case "cm": return new SwQuantity(val * 10.0, 1, 0);
                    case "m": return new SwQuantity(val * 1000.0, 1, 0);
                    case "um":
                    case "\u00B5m": return new SwQuantity(val * 0.001, 1, 0);
                    case "in": return new SwQuantity(val * 25.4, 1, 0);
                    case "ft": return new SwQuantity(val * 304.8, 1, 0);
                    case "deg":
                    case "\u00B0": return new SwQuantity(val, 0, 1);
                    case "rad": return new SwQuantity(val * 180.0 / Math.PI, 0, 1);
                    default:
                        throw new InvalidOperationException("Unidade desconhecida: '" + unit + "'");
                }
            }

            private static List<Token> Tokenize(string s)
            {
                var list = new List<Token>();
                int i = 0;
                int n = s.Length;

                while (i < n)
                {
                    char c = s[i];
                    if (char.IsWhiteSpace(c)) { i++; continue; }

                    // Referencia a variavel global entre aspas duplas: "Largura_Base"
                    if (c == '"')
                    {
                        i++;
                        var sb = new StringBuilder();
                        while (i < n && s[i] != '"')
                        {
                            sb.Append(s[i]);
                            i++;
                        }
                        if (i >= n) throw new InvalidOperationException("Aspas nao fechadas na expressao");
                        i++;
                        list.Add(new Token { Type = TokenType.Variable, Text = sb.ToString().Trim() });
                        continue;
                    }

                    // Literal numerico + unidade opcional (ex: 250mm, 0.25in, 12,5mm, 45deg)
                    if (char.IsDigit(c) || (c == '.' && i + 1 < n && char.IsDigit(s[i + 1])))
                    {
                        int start = i;
                        bool hasDotOrComma = false;
                        while (i < n)
                        {
                            if (char.IsDigit(s[i])) { i++; continue; }
                            if ((s[i] == '.' || s[i] == ',') && !hasDotOrComma && i + 1 < n && char.IsDigit(s[i + 1]))
                            {
                                // Evita confundir virgula separadora de argumentos em iif(a>600,6,4) com decimal
                                if (s[i] == ',' && list.Count > 0 && IsInsideFunctionArgCommaHint(s, i))
                                    break;
                                hasDotOrComma = true;
                                i++;
                                continue;
                            }
                            if ((s[i] == 'e' || s[i] == 'E') && i + 1 < n &&
                                (char.IsDigit(s[i + 1]) || ((s[i + 1] == '+' || s[i + 1] == '-') && i + 2 < n && char.IsDigit(s[i + 2]))))
                            {
                                i++;
                                if (s[i] == '+' || s[i] == '-') i++;
                                continue;
                            }
                            break;
                        }

                        string numText = s.Substring(start, i - start).Replace(',', '.');
                        double parsedNum;
                        if (!double.TryParse(numText, NumberStyles.Float, CultureInfo.InvariantCulture, out parsedNum))
                            throw new InvalidOperationException("Numero invalido: " + numText);

                        int savePos = i;
                        while (i < n && s[i] == ' ') i++;
                        int uStart = i;
                        if (i < n && s[i] == '\u00B0')
                            i++;
                        else
                            while (i < n && (char.IsLetter(s[i]) || s[i] == '\u00B5')) i++;

                        string unitCand = s.Substring(uStart, i - uStart);
                        if (!string.IsNullOrEmpty(unitCand) && IsKnownUnit(unitCand))
                        {
                            list.Add(new Token { Type = TokenType.Number, Text = numText + unitCand, NumericValue = parsedNum, UnitSuffix = unitCand });
                        }
                        else
                        {
                            i = savePos;
                            list.Add(new Token { Type = TokenType.Number, Text = numText, NumericValue = parsedNum, UnitSuffix = "" });
                        }
                        continue;
                    }

                    // Identificador (funcao matematica ou constante pi)
                    if (char.IsLetter(c) || c == '_')
                    {
                        int start = i;
                        while (i < n && (char.IsLetterOrDigit(s[i]) || s[i] == '_')) i++;
                        list.Add(new Token { Type = TokenType.Identifier, Text = s.Substring(start, i - start) });
                        continue;
                    }

                    // Operadores relacionais de 2 caracteres
                    if (i + 1 < n)
                    {
                        string two = s.Substring(i, 2);
                        if (two == "<>") { list.Add(new Token { Type = TokenType.NotEq, Text = two }); i += 2; continue; }
                        if (two == "!=") { list.Add(new Token { Type = TokenType.NotEq, Text = two }); i += 2; continue; }
                        if (two == "<=") { list.Add(new Token { Type = TokenType.LtEq, Text = two }); i += 2; continue; }
                        if (two == ">=") { list.Add(new Token { Type = TokenType.GtEq, Text = two }); i += 2; continue; }
                    }

                    switch (c)
                    {
                        case '+': list.Add(new Token { Type = TokenType.Plus, Text = "+" }); break;
                        case '-': list.Add(new Token { Type = TokenType.Minus, Text = "-" }); break;
                        case '*': list.Add(new Token { Type = TokenType.Star, Text = "*" }); break;
                        case '/': list.Add(new Token { Type = TokenType.Slash, Text = "/" }); break;
                        case '^': list.Add(new Token { Type = TokenType.Caret, Text = "^" }); break;
                        case '(': list.Add(new Token { Type = TokenType.LParen, Text = "(" }); break;
                        case ')': list.Add(new Token { Type = TokenType.RParen, Text = ")" }); break;
                        case ',': list.Add(new Token { Type = TokenType.Comma, Text = "," }); break;
                        case ';': list.Add(new Token { Type = TokenType.Comma, Text = ";" }); break;
                        case '=': list.Add(new Token { Type = TokenType.Eq, Text = "=" }); break;
                        case '<': list.Add(new Token { Type = TokenType.Lt, Text = "<" }); break;
                        case '>': list.Add(new Token { Type = TokenType.Gt, Text = ">" }); break;
                        default:
                            throw new InvalidOperationException("Caractere inesperado: '" + c + "'");
                    }
                    i++;
                }

                list.Add(new Token { Type = TokenType.End, Text = "" });
                return list;
            }

            private static bool IsInsideFunctionArgCommaHint(string s, int commaIdx)
            {
                int depth = 0;
                for (int k = commaIdx - 1; k >= 0; k--)
                {
                    if (s[k] == ')') depth++;
                    else if (s[k] == '(')
                    {
                        if (depth == 0)
                        {
                            int p = k - 1;
                            while (p >= 0 && char.IsWhiteSpace(s[p])) p--;
                            return p >= 0 && char.IsLetter(s[p]);
                        }
                        depth--;
                    }
                }
                return false;
            }
        }
    }
}
