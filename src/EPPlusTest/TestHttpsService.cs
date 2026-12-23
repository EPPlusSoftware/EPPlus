using EPPlusTest.Properties;
using OfficeOpenXml.Interfaces.Net;

namespace EPPlusTest
{
    internal class TestHttpsService : IHttpsService
    {
        private readonly byte[] _image;

        public TestHttpsService() : this(Resources.Png2ByteArray)
        {
        }

        public TestHttpsService(byte[] image)
        {
            _image = image;
        }

        public int NumberOfCalls { get; private set; }

        public byte[] Download(string url)
        {
            NumberOfCalls++;
            return _image;
        }
    }
}
