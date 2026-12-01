namespace IntNovAction.Utils.ExcelImporter.Tests.SampleClasses
{
    public class BaseWithInner
    {
        public InnerClass Inner { get; set; } = new InnerClass();
    }

    public class DerivedInner : InnerClass
    {
    }

    /// <summary>
    /// Hides <see cref="BaseWithInner.Inner"/> with a property of a different type.
    /// Type.GetProperty("Inner") throws AmbiguousMatchException for this class.
    /// </summary>
    public class DerivedWithHiddenInner : BaseWithInner
    {
        public new DerivedInner Inner
        {
            get => (DerivedInner)base.Inner;
            set => base.Inner = value;
        }

        public DerivedWithHiddenInner()
        {
            base.Inner = new DerivedInner();
        }

        public int TestInt { get; set; }
    }

    public class FieldAndReadOnlyClass
    {
        public static string Static { get; set; }

        public string Name { get; set; }

        public string Field;

        public string ReadOnly => "read only";

        public string PrivateSetter { get; private set; }

        public long UnsupportedType { get; set; }
    }

    public class ClassWithNullableInner
    {
        public InnerClass Inner { get; set; }

        public string Name { get; set; }
    }
}
