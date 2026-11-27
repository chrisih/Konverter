using Konverter.Core.Planning;

namespace Konverter.Web;

/// <summary>Geometry of the checked-in reference POTX files; replace with versioned template inspection in M06.</summary>
public static class ReferenceProfiles
{
    public static TargetProfile For(PresentationTarget target)
    {
        var layouts = Enum.GetValues<SlideKind>().ToDictionary(k => k, _ => new LayoutGeometry(null));
        if (target == PresentationTarget.Stream)
        {
            layouts[SlideKind.Gemeindelied] = new(898.78);
            layouts[SlideKind.Gebet] = new(763.0866);
            return new(target, 960, 540, layouts);
        }
        layouts[SlideKind.Titelfolie] = new(574.125);
        layouts[SlideKind.Gemeindelied] = new(710.7682);
        layouts[SlideKind.Gebet] = new(706.2857);
        return new(target, 720, 540, layouts);
    }
}
