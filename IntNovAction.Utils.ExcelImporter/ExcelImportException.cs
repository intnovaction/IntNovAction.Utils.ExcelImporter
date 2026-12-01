using System;
using System.Runtime.Serialization;

namespace IntNovAction.Utils.ExcelImporter
{
    /// <summary>
    /// Thrown when the importer is not properly configured (for example, <c>Import()</c> is called without a stream)
    /// </summary>
    [Serializable]
    public class ExcelImportException : Exception
    {
        /// <summary>Creates the exception</summary>
        public ExcelImportException()
        {
        }

        /// <summary>Creates the exception</summary>
        /// <param name="message">The error message</param>
        public ExcelImportException(string message) : base(message)
        {
        }

        /// <summary>Creates the exception</summary>
        /// <param name="message">The error message</param>
        /// <param name="innerException">The cause</param>
        public ExcelImportException(string message, Exception innerException) : base(message, innerException)
        {
        }

        /// <summary>Serialization constructor</summary>
        /// <param name="info">Serialization info</param>
        /// <param name="context">Streaming context</param>
        protected ExcelImportException(SerializationInfo info, StreamingContext context) : base(info, context)
        {
        }
    }
}