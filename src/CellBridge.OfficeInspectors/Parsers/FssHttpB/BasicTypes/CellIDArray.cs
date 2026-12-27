#nullable disable
// Ported from OfficeDev/Office-Inspectors-for-Fiddler. See NOTICE.md in this project.
//-----------------------------------------------------------------------
// Copyright (c) 2013 Microsoft Corporation. All rights reserved.
// Use of this sample source code is subject to the terms of the Microsoft license
// agreement under which you licensed this sample source code and is provided AS-IS.
// If you did not accept the terms of the license agreement, you are not authorized
// to use this sample source code. For the terms of the license, please see the
// license agreement between you and Microsoft.
//-----------------------------------------------------------------------

namespace CellBridge.OfficeInspectors.Parsers
{
    using System;
    using System.Collections.Generic;
    using System.IO;
    using System.IO.Compression;
    using System.Xml.Serialization;
    using System.Xml;
    using System.Xml.Schema;
    using System.Reflection;
    using System.Linq;

    /// <summary>
    /// 2.2.1.11	Cell ID Array
    /// </summary>
    public class CellIDArray : BaseStructure
    {
        public CompactUnsigned64bitInteger Count;
        public CellID[] Content;

        /// <summary>
        /// Parse the CellIDArray structure.
        /// </summary>
        /// <param name="s">A stream containing CellIDArray structure.</param>
        protected override void ParseCore(Stream s)
        {
            this.Count = new CompactUnsigned64bitInteger();
            this.Count = this.Count.TryParse(s);
            List<CellID> tempContent = new List<CellID>();
            if (this.Count.GetUint(Count) > 0)
            {
                ulong tempCount = this.Count.GetUint(Count);
                if (tempCount > (ulong)(s.Length - s.Position) / 2)
                    throw new InvalidDataException("CellID count exceeds the remaining payload.");
                do
                {
                    CellID tempGuid = new CellID();
                    tempGuid.Parse(s);
                    tempContent.Add(tempGuid);
                    tempCount--;
                } while (tempCount > 0);
                this.Content = tempContent.ToArray();
            }
        }
    }
}
