using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Microsoft.Build.Framework;
using Microsoft.Build.Utilities;

namespace ExcelDna.AddIn.Tasks.Linux
{
    // Packs a Linux add-in into one file: the ELF host followed by the managed assemblies and the .dna, then a trailer.
    // (On Windows ExcelDnaPack embeds them as PE resources; an ELF file has none.) The host unpacks it when it starts.
    // Layout appended to the host: per file { u32 nameLength, name (UTF-8, no directory), u64 size, bytes }, then the trailer
    // { u64 payloadOffset, u64 payloadLength, "EXCELDNAPACK-LNX\0" } (all little-endian) - see Host.Linux/host_linux.cpp.
    public class PackExcelAddInLinux : Task
    {
        const string Magic = "EXCELDNAPACK-LNX";

        /// <summary>The ELF native host (built from host_linux.cpp).</summary>
        [Required]
        public string HostFileName { get; set; }

        /// <summary>The packed add-in to write.</summary>
        [Required]
        public string OutputXllFileName { get; set; }

        /// <summary>The files to append: the managed host and loader assemblies, the add-in, its .dna and the dependencies it packs.</summary>
        [Required]
        public ITaskItem[] Files { get; set; }

        public override bool Execute()
        {
            try
            {
                Pack(HostFileName, OutputXllFileName, Array.ConvertAll(Files, f => f.ItemSpec));
                Log.LogMessage(MessageImportance.High, "Packed {0}", OutputXllFileName);
                return true;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is ArgumentException)
            {
                Log.LogError("PackExcelAddInLinux: {0}", ex.Message);
                return false;
            }
        }

        public static void Pack(string hostFileName, string outputFileName, IEnumerable<string> files)
        {
            byte[] host = File.ReadAllBytes(hostFileName);
            var names = new HashSet<string>(StringComparer.Ordinal);
            using (var output = new MemoryStream())
            using (var writer = new BinaryWriter(output, Encoding.UTF8, leaveOpen: true))
            {
                writer.Write(host);
                long payloadOffset = output.Position;
                foreach (string path in files)
                {
                    string name = Path.GetFileName(path);
                    // The host looks for its .dna beside the .xll under the .xll's own name (Windows: the packed resource "__MAIN__").
                    if (string.Equals(Path.GetExtension(name), ".dna", StringComparison.OrdinalIgnoreCase))
                        name = Path.GetFileNameWithoutExtension(outputFileName) + ".dna";
                    if (!names.Add(name)) throw new ArgumentException("two files to pack are named " + name);
                    byte[] data = File.ReadAllBytes(path);
                    byte[] nameBytes = Encoding.UTF8.GetBytes(name);
                    writer.Write((uint)nameBytes.Length);
                    writer.Write(nameBytes);
                    writer.Write((ulong)data.Length);
                    writer.Write(data);
                }
                long payloadLength = output.Position - payloadOffset;
                writer.Write((ulong)payloadOffset);
                writer.Write((ulong)payloadLength);
                writer.Write(Encoding.ASCII.GetBytes(Magic));
                writer.Write((byte)0);
                writer.Flush();
                Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(outputFileName)));
                File.WriteAllBytes(outputFileName, output.ToArray());
            }
        }
    }
}
