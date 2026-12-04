namespace ExportFiles.Services;

/// <summary>Opts a top-level partial model into compile-time Excel record binding.</summary>
[AttributeUsage(AttributeTargets.Class | AttributeTargets.Struct, Inherited = false)]
public sealed class GenerateExcelRecordMapAttribute : Attribute { }

/// <summary>Selects the constructor used for generated record creation.</summary>
[AttributeUsage(AttributeTargets.Constructor, Inherited = false)]
public sealed class ExcelRecordConstructorAttribute : Attribute { }

/// <summary>Names the required projected worksheet column for a constructor argument.</summary>
[AttributeUsage(AttributeTargets.Parameter, Inherited = false)]
public sealed class ExcelMapColumnAttribute(string name) : Attribute
{
    /// <summary>Source column name used by the generated record map.</summary>
    public string Name { get; } = name;
}
