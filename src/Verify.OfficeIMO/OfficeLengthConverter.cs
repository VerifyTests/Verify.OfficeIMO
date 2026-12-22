// OfficeLength keeps its value in a private field, so it would otherwise serialize as {}.
// Written in points, as OfficeLength formats itself.
class OfficeLengthConverter :
    WriteOnlyJsonConverter<OfficeLength>
{
    public override void Write(VerifyJsonWriter writer, OfficeLength value) =>
        writer.WriteValue(value.ToString());
}
