using System;
using System.CodeDom;
using System.Collections.Generic;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Compilation;
using System.Web.WebPages.Razor;

namespace MvcScope {
    internal static class SharedWrites {
        private static readonly ConditionalWeakTable<RazorBuildProvider,CodeCompileUnit> Pending =
            new ConditionalWeakTable<RazorBuildProvider,CodeCompileUnit>();
        private static readonly ConditionalWeakTable<AssemblyBuilder,Pool> Batches =
            new ConditionalWeakTable<AssemblyBuilder,Pool>();

        internal static void Install() {
            RazorBuildProvider.CodeGenerationCompleted += (sender, args) => {
                var provider = (RazorBuildProvider)sender;
                if (provider.AssemblyBuilder == null) Pending.Add(provider, args.GeneratedCode);
                else Rewrite(provider.AssemblyBuilder, args.GeneratedCode);
            };
            RazorBuildProvider.CodeGenerationStarted += (sender, args) => {
                var provider = (RazorBuildProvider)sender;
                CodeCompileUnit unit;
                if (Pending.TryGetValue(provider, out unit)) {
                    Pending.Remove(provider);
                    Rewrite(provider.AssemblyBuilder, unit);
                }
            };
        }

        private sealed class Pool {
            internal readonly Dictionary<string,string> Methods = new Dictionary<string,string>(StringComparer.Ordinal);
        }

        private const int MinimumCalls = 32;
        private static readonly Regex PageType = new Regex(
            @"\ASystem\.Web\.Mvc\.WebViewPage<[A-Za-z_]\w*(?:\.[A-Za-z_]\w*)+>\z", RegexOptions.Compiled);
        private static readonly Regex SimpleRead = new Regex(
            @"\AWrite\(\s*(Model\.[A-Za-z_]\w*(?:\s*[+*-]\s*[0-9]+)?)\s*\);\z", RegexOptions.Compiled);
        private static readonly Regex UnsafePrefix = new Regex(
            @"(?:\b(?:checked|unchecked|unsafe)\b|#\s*(?:if|else|elif|endif|define|undef|pragma)\b|\\[uU]|(?:\b(?!in\b)[A-Za-z_]\w*|[>\]])\s+@?(?:Model|Write|WriteLiteral)\b|\b(?:Model|Write|WriteLiteral)\s*=>|/\*)",
            RegexOptions.Compiled);
        private static readonly Regex Literal = new Regex(
            @"\AWriteLiteral\(""(?:[^""\\\r\n]|\\.)*""\);\z", RegexOptions.Compiled);

        private static string Qualify(CodeStatement item) {
            var snippet = item as CodeSnippetStatement;
            if (snippet == null || item.StartDirectives.Count != 0 || item.EndDirectives.Count != 0) return null;
            string value = snippet.Value.Trim();
            if (value.StartsWith("WriteLiteral(", StringComparison.Ordinal))
                return snippet.LinePragma == null && Literal.IsMatch(value) ? "page." + value : null;
            if (!value.StartsWith("Write(", StringComparison.Ordinal)) return null;
            var read = SimpleRead.Match(value);
            return read.Success ? "page.Write(page." + read.Groups[1].Value + ");" : null;
        }

        internal static void Rewrite(AssemblyBuilder batch, CodeCompileUnit unit) {
            if (batch == null || unit.Namespaces.Count != 1) return;
            var ns = unit.Namespaces[0];
            if (ns.Name != "ASP" || ns.Types.Count != 1) return;
            var type = ns.Types[0];
            if (type.BaseTypes.Count != 1 || !PageType.IsMatch(type.BaseTypes[0].BaseType)) return;
            CodeMemberMethod execute = null;
            foreach (CodeTypeMember member in type.Members) {
                if (member is CodeConstructor || (member is CodeMemberProperty && member.Name == "ApplicationInstance")) continue;
                var directive = member as CodeSnippetTypeMember;
                if (directive != null && directive.Text == "#line hidden") continue;
                if (member.Name != "Execute" || !(member is CodeMemberMethod) || execute != null) return;
                execute = (CodeMemberMethod)member;
            }
            if (execute == null || execute.Statements.Count < MinimumCalls) return;
            var statements = execute.Statements;
            var reverse = new List<string>(statements.Count);
            for (int i = statements.Count - 1; i >= 0; i--) {
                string call = Qualify(statements[i]);
                if (call == null) break;
                reverse.Add(call);
            }
            if (reverse.Count < MinimumCalls) return;
            int first = statements.Count - reverse.Count;
            for (int i = 0; i < first; i++) {
                var s = statements[i] as CodeSnippetStatement;
                if (s == null || UnsafePrefix.IsMatch(s.Value)) return;
            }
            var key = new StringBuilder(type.BaseTypes[0].BaseType);
            foreach (CodeNamespaceImport import in ns.Imports) key.Append('\0').Append(import.Namespace);
            key.Append('\0');
            for (int i = reverse.Count - 1; i >= 0; i--) key.Append('\0').Append(reverse[i]);
            var pool = Batches.GetValue(batch, ignored => new Pool());
            string identity = key.ToString();
            string method;
            lock (pool) {
                if (!pool.Methods.TryGetValue(identity, out method)) {
                    var helper = new CodeMemberMethod {
                        Name = "__MvcSharedWrites",
                        Attributes = MemberAttributes.Assembly | MemberAttributes.Static
                    };
                    helper.Parameters.Add(new CodeParameterDeclarationExpression(type.BaseTypes[0], "page"));
                    for (int i = first; i < statements.Count; i++) {
                        helper.Statements.Add(new CodeSnippetStatement(reverse[statements.Count - i - 1]) {
                            LinePragma = statements[i].LinePragma
                        });
                    }
                    type.Members.Add(helper);
                    method = "global::ASP." + type.Name + "." + helper.Name;
                    pool.Methods.Add(identity, method);
                }
            }
            var location = statements[first].LinePragma;
            for (int i = statements.Count - 1; i >= first; i--) statements.RemoveAt(i);
            statements.Add(new CodeSnippetStatement(method + "(this);") { LinePragma = location });
        }
    }
}
