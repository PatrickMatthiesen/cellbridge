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
    /// Section 2.2.1.4   String Item
    /// </summary>
    public class StringItem : BaseStructure
    {
        public CompactUnsigned64bitInteger Count;
        public string Content;

        /// <summary>
        /// Parse the StringItem structure.
        /// </summary>
        /// <param name="s">A stream containing StringItem structure.</param>
        protected override void ParseCore(Stream s)
        {
            this.Count = new CompactUnsigned64bitInteger();
            this.Count = this.Count.TryParse(s);
            ulong units = Count.GetUint(Count);
            if (units > int.MaxValue / 2)
                throw new InvalidDataException("String Item length exceeds the inspector limit.");
            this.Content = System.Text.Encoding.Unicode.GetString(ReadBytes((int)units * 2));
        }
    }
}
