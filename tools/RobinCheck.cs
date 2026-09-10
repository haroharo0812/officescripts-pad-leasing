using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using Microsoft.Flow.RPA.Desktop.Robin.Language.Parsing;

class RobinCheck {
  static int Main(string[] args) {
    try { return Run(args); }
    catch (Exception ex) { var x = ex; while (x != null) { Console.WriteLine("EXC: " + x.GetType().FullName + ": " + x.Message); x = x.InnerException; } return 3; }
  }
  static int Run(string[] args) {
    Console.OutputEncoding = new UTF8Encoding(false);
    if (args.Length < 2) { Console.WriteLine("usage: RobinCheck parse <file> | dump <dll> | probe <dll>"); return 2; }
    if (args[0] == "parse") return Parse(args[1]);
    if (args[0] == "dump") return Dump(args[1]);
    if (args[0] == "probe") return Probe(args[1]);
    if (args[0] == "selectors") return Selectors(args[1]);
    if (args[0] == "sel2") return Selectors2(args[1]);
    if (args[0] == "sel3") return Sel3(args[1], args[2]);
    if (args[0] == "catalog") return Catalog(args[1]);
    if (args[0] == "ids") return Ids(args[1]);
    if (args[0] == "meta") return Meta(args[1]);
    return 2;
  }
  static string OneLine(string s) { return s.Replace("\r", " ").Replace("\n", " "); }
  static int Parse(string file) {
    var text = File.ReadAllText(file);
    var lp = new LangParser(true);
    System.Collections.ICollection stmts;
    try { stmts = (System.Collections.ICollection)(object)lp.GetStatements(text, true); }
    catch (ParseException pe) { Console.WriteLine("FILE={0} PARSE-ERROR: {1}", Path.GetFileName(file), OneLine(pe.Message)); return 1; }
    Console.WriteLine("FILE={0} statements={1} errors={2}", Path.GetFileName(file), stmts.Count, lp.Errors.Count);
    foreach (var e in lp.Errors) Console.WriteLine("  ERR: " + OneLine(e.Message));
    return lp.Errors.Count == 0 ? 0 : 1;
  }
  static Type[] LoadTypes(string dll) {
    var asm = Assembly.LoadFrom(dll);
    try { return asm.GetTypes(); }
    catch (ReflectionTypeLoadException ex) { Console.WriteLine("LOADER: " + string.Join(" | ", ex.LoaderExceptions.Take(2).Select(l => l.Message))); return ex.Types.Where(t => t != null).ToArray(); }
  }
  static int Probe(string dll) {
    var types = LoadTypes(dll);
    Console.WriteLine("types=" + types.Length);
    int shown = 0;
    foreach (var t in types) {
      if (t.IsAbstract || t.Name.Contains("<")) continue;
      IList<CustomAttributeData> ad; try { ad = t.GetCustomAttributesData(); } catch (Exception e) { Console.WriteLine(t.FullName + " attrs-err " + e.Message); continue; }
      if (ad.Count == 0) continue;
      Console.WriteLine(t.FullName + " base=" + (t.BaseType == null ? "" : t.BaseType.Name) + " attrs=" + string.Join(",", ad.Select(a => a.AttributeType.Name)));
      foreach (var pr in t.GetProperties().Take(8)) { try { Console.WriteLine("   prop " + pr.Name + " : " + pr.PropertyType.Name + " attrs=" + string.Join(",", pr.GetCustomAttributesData().Select(a => a.AttributeType.Name))); } catch {} }
      if (++shown >= 8) break;
    }
    return 0;
  }
  static string AttrArg(CustomAttributeData a, string name) {
    foreach (var na in a.NamedArguments) if (na.MemberName == name) return Convert.ToString(na.TypedValue.Value);
    return null;
  }
  static int Selectors(string dll) {
    var types = LoadTypes(dll);
    foreach (var t in types) {
      IList<CustomAttributeData> ad; try { ad = t.GetCustomAttributesData(); } catch { continue; }
      var sel = ad.Where(a => a.AttributeType.Name.Contains("Selector")).ToList();
      if (sel.Count == 0) continue;
      var args = string.Join(" ; ", sel.Select(a => a.AttributeType.Name + "(" + string.Join(",", a.ConstructorArguments.Select(c => Convert.ToString(c.Value))) + " " + string.Join(",", a.NamedArguments.Select(n => n.MemberName + "=" + Convert.ToString(n.TypedValue.Value))) + ")"));
      Console.WriteLine(t.FullName.Replace("Microsoft.Flow.RPA.Desktop.Modules.", "") + " base=" + (t.BaseType == null ? "" : t.BaseType.Name) + " | " + args);
    }
    return 0;
  }
  static int Selectors2(string dll) {
    var types = LoadTypes(dll);
    bool shownMembers = false;
    foreach (var t in types) {
      Type b = t.BaseType; bool isSel = false;
      while (b != null) { if (b.Name.StartsWith("ActionSelector")) { isSel = true; break; } b = b.BaseType; }
      if (!isSel) continue;
      if (!shownMembers) { Console.WriteLine("SELECTOR-BASE-MEMBERS: " + string.Join(",", b.GetProperties().Select(pp => pp.Name))); shownMembers = true; }
      string name = "?";
      try {
        var inst = Activator.CreateInstance(t);
        var np = b.GetProperty("Name") ?? b.GetProperty("SelectorName");
        if (np != null) name = Convert.ToString(np.GetValue(inst, null));
      } catch (Exception e) { name = "ERR:" + (e.InnerException ?? e).Message; }
      Console.WriteLine(t.FullName.Replace("Microsoft.Flow.RPA.Desktop.Modules.", "") + " => " + name + "   (for " + (b.IsGenericType ? b.GetGenericArguments()[0].Name : "") + ")");
    }
    return 0;
  }
  static int Sel3(string dll, string filter) {
    var types = LoadTypes(dll);
    foreach (var t in types) {
      if (!t.Name.Contains(filter)) continue;
      Type b = t.BaseType; bool isSel = false;
      while (b != null) { if (b.Name.StartsWith("ActionSelector")) { isSel = true; break; } b = b.BaseType; }
      if (!isSel) continue;
      object inst; try { inst = Activator.CreateInstance(t); } catch (Exception e) { Console.WriteLine(t.Name + " ERR " + (e.InnerException ?? e).Message); continue; }
      Console.WriteLine("== " + t.Name);
      foreach (var pp in b.GetProperties(BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance)) {
        object v = null; try { v = pp.GetValue(inst, null); } catch (Exception e) { v = "ERR " + e.Message; }
        string vs = v == null ? "null" : (v is System.Collections.IEnumerable && !(v is string) ? string.Join(",", ((System.Collections.IEnumerable)v).Cast<object>().Select(o => Describe(o))) : Convert.ToString(v));
        Console.WriteLine("   " + pp.Name + " = " + vs);
      }
      foreach (var f in b.GetFields(BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance)) {
        object v = null; try { v = f.GetValue(inst); } catch (Exception e) { v = "ERR " + e.Message; }
        string vs = v == null ? "null" : (v is System.Collections.IEnumerable && !(v is string) ? string.Join(",", ((System.Collections.IEnumerable)v).Cast<object>().Select(o => Describe(o))) : Convert.ToString(v));
        Console.WriteLine("   field " + f.Name + " = " + vs);
      }
    }
    return 0;
  }
  static string Describe(object o) {
    if (o == null) return "null";
    var t = o.GetType();
    var parts = t.GetProperties().Select(p => { try { return p.Name + ":" + Convert.ToString(p.GetValue(o, null)); } catch { return p.Name + ":?"; } });
    return "{" + string.Join(" ", parts) + "}";
  }
  static int Catalog(string dll) {
    var types = LoadTypes(dll);
    string module = Path.GetFileName(dll).Replace("Microsoft.Flow.RPA.Desktop.Modules.", "").Replace(".Actions.dll", "");
    var withSel = new HashSet<string>();
    foreach (var t in types) {
      Type b = t.BaseType; bool isSel = false;
      while (b != null) { if (b.Name.StartsWith("ActionSelector")) { isSel = true; break; } b = b.BaseType; }
      if (!isSel) continue;
      object inst; try { inst = Activator.CreateInstance(t); } catch { continue; }
      string actionType = b.IsGenericType ? b.GetGenericArguments()[0].Name : "?";
      withSel.Add(actionType);
      string name = Convert.ToString(b.GetProperty("ActionName").GetValue(inst, null));
      var argsv = b.GetProperty("Arguments").GetValue(inst, null) as System.Collections.IEnumerable;
      var argl = argsv == null ? "" : string.Join(" ", argsv.Cast<object>().Select(o => Convert.ToString(o)));
      var cons = b.GetProperty("Constraints").GetValue(inst, null) as System.Collections.IEnumerable;
      var conl = "";
      if (cons != null) foreach (var kv in cons) { var kt = kv.GetType(); var k = kt.GetProperty("Key").GetValue(kv, null); var v = kt.GetProperty("Value").GetValue(kv, null); string vv = "?"; if (v != null) { var vp = v.GetType().GetProperty("Value") ?? v.GetType().GetProperties().FirstOrDefault(); if (vp != null) vv = Convert.ToString(vp.GetValue(v, null)); } conl += k + "=" + vv + " "; }
      Console.WriteLine("{0}.{1}.{2} | args: {3} | fixed: {4}", module, actionType, name, argl, conl.Trim());
    }
    foreach (var t in types) {
      IList<CustomAttributeData> ad; try { ad = t.GetCustomAttributesData(); } catch { continue; }
      if (!ad.Any(a => a.AttributeType.Name == "ActionAttribute")) continue;
      if (withSel.Contains(t.Name)) continue;
      var ins = new List<string>(); var outs = new List<string>();
      foreach (var p in t.GetProperties()) { IList<CustomAttributeData> pa; try { pa = p.GetCustomAttributesData(); } catch { continue; } foreach (var a in pa) { if (a.AttributeType.Name.StartsWith("InputArgument")) ins.Add(p.Name); else if (a.AttributeType.Name.StartsWith("OutputArgument")) outs.Add(p.Name); } }
      Console.WriteLine("{0}.{1} | args: {2} | out: {3} | (no selector)", module, t.Name, string.Join(" ", ins), string.Join(" ", outs));
    }
    return 0;
  }
  static int Ids(string dll) {
    var types = LoadTypes(dll);
    string module = Path.GetFileName(dll).Replace("Microsoft.Flow.RPA.Desktop.Modules.", "").Replace(".Actions.dll", "");
    foreach (var t in types) {
      IList<CustomAttributeData> ad; try { ad = t.GetCustomAttributesData(); } catch { continue; }
      var act = ad.FirstOrDefault(a => a.AttributeType.Name == "ActionAttribute");
      if (act == null) continue;
      var named = string.Join(" ", act.NamedArguments.Select(n => n.MemberName + "=" + Convert.ToString(n.TypedValue.Value)));
      var others = string.Join(",", ad.Where(a => a != act).Select(a => a.AttributeType.Name + "(" + string.Join(",", a.ConstructorArguments.Select(c => Convert.ToString(c.Value))) + string.Join(",", a.NamedArguments.Select(n => n.MemberName + "=" + Convert.ToString(n.TypedValue.Value))) + ")"));
      Console.WriteLine("{0}.{1} | {2} | {3}", module, t.Name, named, others);
    }
    return 0;
  }
  static int Meta(string dll) {
    var asm = Assembly.LoadFrom(dll);
    Console.WriteLine("ASM-ATTRS: " + string.Join(" | ", asm.GetCustomAttributesData().Select(a => a.AttributeType.Name + "(" + string.Join(",", a.ConstructorArguments.Select(c => Convert.ToString(c.Value))) + " " + string.Join(",", a.NamedArguments.Select(n => n.MemberName + "=" + Convert.ToString(n.TypedValue.Value))) + ")")));
    var types = LoadTypes(dll);
    foreach (var t in types) {
      if (t.IsEnum) { Console.WriteLine("ENUM " + t.Name + " : " + string.Join(",", Enum.GetNames(t))); continue; }
      IList<CustomAttributeData> ad; try { ad = t.GetCustomAttributesData(); } catch { continue; }
      var cond = ad.FirstOrDefault(a => a.AttributeType.Name == "ConditionAttribute" || a.AttributeType.Name == "ModuleAttribute" || a.AttributeType.Name.Contains("Module"));
      if (cond != null) Console.WriteLine("SPECIAL " + t.Name + " : " + string.Join(",", ad.Select(a => a.AttributeType.Name + "(" + string.Join(",", a.NamedArguments.Select(n => n.MemberName + "=" + Convert.ToString(n.TypedValue.Value))) + ")")));
    }
    return 0;
  }
  static int Dump(string dll) {
    var types = LoadTypes(dll);
    int n = 0;
    foreach (var t in types) {
      IList<CustomAttributeData> ad; try { ad = t.GetCustomAttributesData(); } catch { continue; }
      var act = ad.FirstOrDefault(a => a.AttributeType.Name.EndsWith("ActionAttribute") || a.AttributeType.Name == "Action");
      if (act == null) continue;
      var ins = new StringBuilder(); var outs = new StringBuilder();
      foreach (var p in t.GetProperties()) {
        IList<CustomAttributeData> pa; try { pa = p.GetCustomAttributesData(); } catch { continue; }
        foreach (var a in pa) {
          var an = a.AttributeType.Name;
          if (an.StartsWith("InputArgument")) { var req = AttrArg(a, "Required"); ins.Append(p.Name).Append(req == "True" ? "*" : "").Append(':').Append(p.PropertyType.Name).Append(' '); }
          else if (an.StartsWith("OutputArgument")) outs.Append(p.Name).Append(':').Append(p.PropertyType.Name).Append(' ');
        }
      }
      var ctorArgs = string.Join(",", act.ConstructorArguments.Select(c => Convert.ToString(c.Value)));
      Console.WriteLine("{0} | attr={1}({2}) | in: {3}| out: {4}", t.FullName.Replace("Microsoft.Flow.RPA.Desktop.Modules.", ""), act.AttributeType.Name, ctorArgs, ins, outs);
      n++;
    }
    Console.WriteLine("ACTIONS={0}", n);
    return 0;
  }
}
