//  exceldna-pack-linux: the Linux packing step. Appends the managed assemblies and the .dna to the ELF host so that the
//  one file is the whole add-in (on Windows ExcelDnaPack embeds them as PE resources; an ELF file has none).
//  Usage: exceldna-pack-linux <host.so> <out.xll> <file>...
//  Layout appended to the host: per file { u32 nameLength, name, u64 size, bytes }, then a trailer
//  { u64 payloadOffset, u64 payloadLength, "EXCELDNAPACK-LNX\0" }. The host unpacks it into its temp directory when it starts.
#include <stdio.h>
#include <stdint.h>
#include <string.h>
#include <string>
#include <vector>

static bool readAll(const char* path, std::vector<char>& out)
{
	FILE* f = fopen(path, "rb");
	if (!f) return false;
	char buf[65536];
	size_t n;
	while ((n = fread(buf, 1, sizeof buf, f)) > 0) out.insert(out.end(), buf, buf + n);
	fclose(f);
	return true;
}

int main(int argc, char** argv)
{
	if (argc < 4) { fprintf(stderr, "usage: exceldna-pack-linux <host.so> <out.xll> <file>...\n"); return 2; }
	std::vector<char> image;
	if (!readAll(argv[1], image)) { fprintf(stderr, "cannot read %s\n", argv[1]); return 1; }
	uint64_t payloadOffset = image.size();
	for (int i = 3; i < argc; i++)
	{
		std::vector<char> data;
		if (!readAll(argv[i], data)) { fprintf(stderr, "cannot read %s\n", argv[i]); return 1; }
		std::string path = argv[i];
		std::string name = path.substr(path.find_last_of('/') == std::string::npos ? 0 : path.find_last_of('/') + 1);
		uint32_t nameLength = (uint32_t)name.size();
		uint64_t size = data.size();
		image.insert(image.end(), (char*)&nameLength, (char*)&nameLength + 4);
		image.insert(image.end(), name.begin(), name.end());
		image.insert(image.end(), (char*)&size, (char*)&size + 8);
		image.insert(image.end(), data.begin(), data.end());
	}
	uint64_t payloadLength = image.size() - payloadOffset;
	image.insert(image.end(), (char*)&payloadOffset, (char*)&payloadOffset + 8);
	image.insert(image.end(), (char*)&payloadLength, (char*)&payloadLength + 8);
	const char magic[17] = "EXCELDNAPACK-LNX";
	image.insert(image.end(), magic, magic + 17);
	FILE* f = fopen(argv[2], "wb");
	if (!f || fwrite(image.data(), 1, image.size(), f) != image.size()) { fprintf(stderr, "cannot write %s\n", argv[2]); return 1; }
	fclose(f);
	return 0;
}
