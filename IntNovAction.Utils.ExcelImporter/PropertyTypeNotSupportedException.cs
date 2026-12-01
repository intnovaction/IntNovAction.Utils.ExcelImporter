using System;
using System.Runtime.Serialization;

namespace IntNovAction.Utils.ExcelImporter
{
    /// <summary>
    /// Thrown when a mapped property has a type the importer cannot read or write.
    /// It inherits from <see cref="NotImplementedException"/>, the exception thrown by previous versions.
    /// </summary>
    [Serializable]
    public class PropertyTypeNotSupportedException : NotImplementedException
    {
        /// <summary>Creates the exception</summary>
        public PropertyTypeNotSupportedException()
        {
        }

        /// <summary>Creates the exception</summary>
        /// <param name="message">The error message</param>
        public PropertyTypeNotSupportedException(string message) : base(message)
        {
        }

        /// <summary>Creates the exception</summary>
        /// <param name="message">The error message</param>
        /// <param name="innerException">The cause</param>
        public PropertyTypeNotSupportedException(string message, Exception innerException) : base(message, innerException)
        {
        }

        /// <summary>Serialization constructor</summary>
        /// <param name="info">Serialization info</param>
        /// <param name="context">Streaming context</param>
        protected PropertyTypeNotSupportedException(SerializationInfo info, StreamingContext context) : base(info, context)
        {
        }
    }
}