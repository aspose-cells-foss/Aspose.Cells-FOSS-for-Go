package cells_foss_test

// Regression tests for the hardened encryption subsystem: hostile CFB
// containers, attacker-controlled derivation parameters, MS-CFB 2.6.1
// directory tree colors, large EncryptionInfo streams, the verifier salt
// domain, and SHA-1 agile dataIntegrity values.

import (
	"bytes"
	"crypto/aes"
	"crypto/cipher"
	"crypto/hmac"
	"crypto/rand"
	"crypto/sha1"
	"encoding/base64"
	"encoding/binary"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"
	"unicode/utf16"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

const (
	tCFBSector     = 512
	tCFBMiniSector = 64
	tCFBCutoff     = 4096
	tCFBHeaderSize = 512
	tCFBDirEntry   = 128
	tCFBEndOfChain = 0xFFFFFFFE
	tCFBFreeSect   = 0xFFFFFFFF
	tCFBFATSect    = 0xFFFFFFFD
)

// tCFBEntry describes one directory entry of a parsed test container.
type tCFBEntry struct {
	Offset int    // absolute file offset of the 128-byte directory entry
	Type   byte   // 5 = root storage, 2 = stream
	Color  byte   // 0 = red, 1 = black
	Start  uint32 // start sector (mini-sector index for mini-stream entries)
	Size   uint64
	Data   []byte // stream payload (type 2 entries only)
}

// parseCFBForTest is a minimal MS-CFB v3 reader for tests. It covers the
// container shapes produced by this library and by buildCFBForTest: a single
// FAT sector indexed by the header DIFAT array, one directory chain, and
// streams in either the mini-stream or regular sectors.
func parseCFBForTest(t *testing.T, data []byte) map[string]tCFBEntry {
	t.Helper()
	fail := func(format string, args ...interface{}) {
		t.Helper()
		t.Fatalf("parse CFB: "+format, args...)
	}
	if len(data) < tCFBHeaderSize {
		fail("file too short")
	}
	if !bytes.Equal(data[:8], []byte{0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1}) {
		fail("bad magic")
	}
	if s := binary.LittleEndian.Uint16(data[30:]); s != 9 {
		fail("unsupported sector shift %d", s)
	}
	if s := binary.LittleEndian.Uint16(data[32:]); s != 6 {
		fail("unsupported mini sector shift %d", s)
	}
	numFAT := binary.LittleEndian.Uint32(data[44:])
	firstDir := binary.LittleEndian.Uint32(data[48:])
	cutoff := binary.LittleEndian.Uint32(data[56:])
	if cutoff == 0 {
		cutoff = tCFBCutoff
	}
	firstMiniFAT := binary.LittleEndian.Uint32(data[60:])
	numMiniFAT := binary.LittleEndian.Uint32(data[64:])
	if numFAT == 0 || numFAT > 128 {
		fail("unsupported FAT sector count %d", numFAT)
	}
	totalSectors := (len(data) - tCFBHeaderSize) / tCFBSector
	sectorOff := func(id uint32) int {
		if int(id) >= totalSectors {
			fail("sector %d outside file", id)
		}
		return tCFBHeaderSize + int(id)*tCFBSector
	}

	var fatIDs []uint32
	for i := 0; i < 109 && uint32(len(fatIDs)) < numFAT; i++ {
		v := binary.LittleEndian.Uint32(data[76+i*4:])
		if v >= 0xFFFFFFFA {
			break
		}
		fatIDs = append(fatIDs, v)
	}
	if uint32(len(fatIDs)) != numFAT {
		fail("test parser does not follow DIFAT chains (found %d of %d FAT sectors)", len(fatIDs), numFAT)
	}
	var fat []uint32
	for _, id := range fatIDs {
		off := sectorOff(id)
		for j := 0; j < tCFBSector/4; j++ {
			fat = append(fat, binary.LittleEndian.Uint32(data[off+j*4:]))
		}
	}
	chain := func(start uint32) []uint32 {
		var out []uint32
		for s := start; s < 0xFFFFFFFA; s = fat[s] {
			if int(s) >= len(fat) {
				fail("sector %d outside FAT", s)
			}
			out = append(out, s)
			if len(out) > len(fat) {
				fail("cycle in chain at %d", start)
			}
		}
		return out
	}
	readSectors := func(sectors []uint32) []byte {
		out := make([]byte, 0, len(sectors)*tCFBSector)
		for _, sid := range sectors {
			off := sectorOff(sid)
			out = append(out, data[off:off+tCFBSector]...)
		}
		return out
	}

	// Directory entries.
	dirSectors := chain(firstDir)
	if len(dirSectors) == 0 {
		fail("empty directory chain")
	}
	dirData := readSectors(dirSectors)
	result := make(map[string]tCFBEntry)
	var root tCFBEntry
	rootFound := false
	for off := 0; off+tCFBDirEntry <= len(dirData); off += tCFBDirEntry {
		e := dirData[off : off+tCFBDirEntry]
		if e[66] == 0 {
			continue
		}
		nameSize := int(binary.LittleEndian.Uint16(e[64:]))
		charBytes := nameSize - 2
		if charBytes < 0 || charBytes > 62 {
			charBytes = 62
		}
		units := make([]uint16, 0, charBytes/2)
		for j := 0; j+1 < charBytes; j += 2 {
			units = append(units, binary.LittleEndian.Uint16(e[j:]))
		}
		entry := tCFBEntry{
			Offset: sectorOff(dirSectors[off/tCFBSector]) + off%tCFBSector,
			Type:   e[66],
			Color:  e[67],
			Start:  binary.LittleEndian.Uint32(e[116:]),
			Size:   binary.LittleEndian.Uint64(e[120:]),
		}
		name := string(utf16.Decode(units))
		result[name] = entry
		if entry.Type == 5 && !rootFound {
			root, rootFound = entry, true
		}
	}
	if !rootFound {
		fail("no root directory entry")
	}

	// Mini-stream container held by the root entry.
	var miniData []byte
	if root.Size > 0 {
		miniData = readSectors(chain(root.Start))
		if uint64(len(miniData)) < root.Size {
			fail("mini stream chain shorter than root size")
		}
		miniData = miniData[:root.Size]
	}

	// Mini-FAT.
	var miniFAT []uint32
	if numMiniFAT > 0 && firstMiniFAT < 0xFFFFFFFA {
		mfData := readSectors(chain(firstMiniFAT))
		for off := 0; off+4 <= len(mfData); off += 4 {
			miniFAT = append(miniFAT, binary.LittleEndian.Uint32(mfData[off:]))
		}
	}

	for name, entry := range result {
		if entry.Type != 2 {
			continue
		}
		if entry.Size < uint64(cutoff) {
			// Mini-stream: follow the mini-FAT chain in 64-byte units.
			out := make([]byte, 0, int(entry.Size)+tCFBMiniSector)
			for s := entry.Start; uint64(len(out)) < entry.Size && s < 0xFFFFFFFA; s = miniFAT[s] {
				if int(s) >= len(miniFAT) {
					fail("stream %q: mini sector %d outside mini FAT", name, s)
				}
				src := int(s) * tCFBMiniSector
				if src+tCFBMiniSector > len(miniData) {
					fail("stream %q: mini sector %d outside mini stream", name, s)
				}
				out = append(out, miniData[src:src+tCFBMiniSector]...)
			}
			if uint64(len(out)) < entry.Size {
				fail("stream %q: mini chain ended after %d of %d bytes", name, len(out), entry.Size)
			}
			entry.Data = out[:entry.Size]
		} else {
			out := readSectors(chain(entry.Start))
			if uint64(len(out)) < entry.Size {
				fail("stream %q: chain shorter than size", name)
			}
			entry.Data = out[:entry.Size]
		}
		result[name] = entry
	}
	return result
}

// buildCFBForTest writes an OLE/CFB v3 container holding EncryptionInfo and
// EncryptedPackage streams, mirroring the library writer: streams below the
// 4096-byte cutoff go into the mini-stream, larger ones into regular sectors.
func buildCFBForTest(t *testing.T, infoStream, pkgStream []byte) []byte {
	t.Helper()
	infoMini := len(infoStream) < tCFBCutoff
	pkgMini := len(pkgStream) < tCFBCutoff
	miniCount := func(n int, mini bool) int {
		if !mini {
			return 0
		}
		c := (n + tCFBMiniSector - 1) / tCFBMiniSector
		if c == 0 {
			c = 1
		}
		return c
	}
	nInfoMini := miniCount(len(infoStream), infoMini)
	nPkgMini := miniCount(len(pkgStream), pkgMini)
	totalMini := nInfoMini + nPkgMini
	miniBytes := totalMini * tCFBMiniSector
	miniSectors := (miniBytes + tCFBSector - 1) / tCFBSector
	miniFATSectors := 0
	if totalMini > 0 {
		miniFATSectors = (totalMini*4 + tCFBSector - 1) / tCFBSector
	}
	regularCount := func(n int, mini bool) int {
		if mini {
			return 0
		}
		return (n + tCFBSector - 1) / tCFBSector
	}
	infoSectors := regularCount(len(infoStream), infoMini)
	pkgSectors := regularCount(len(pkgStream), pkgMini)

	// Layout: FAT | directory | mini-FAT | mini-stream | info | pkg.
	total := 2 + miniFATSectors + miniSectors + infoSectors + pkgSectors
	if total > 128 {
		t.Fatalf("test container too large: %d sectors", total)
	}

	writeChain := func(f []uint32, start, count int) {
		for i := 0; i < count; i++ {
			if i < count-1 {
				f[start+i] = uint32(start + i + 1)
			} else {
				f[start+i] = tCFBEndOfChain
			}
		}
	}
	fat := make([]uint32, 128)
	for i := range fat {
		fat[i] = tCFBFreeSect
	}
	fat[0] = tCFBFATSect
	fat[1] = tCFBEndOfChain
	miniFATStart := 2
	miniStreamStart := miniFATStart + miniFATSectors
	infoStart := miniStreamStart + miniSectors
	pkgStart := infoStart + infoSectors
	writeChain(fat, miniFATStart, miniFATSectors)
	writeChain(fat, miniStreamStart, miniSectors)
	writeChain(fat, infoStart, infoSectors)
	writeChain(fat, pkgStart, pkgSectors)

	miniFAT := make([]uint32, miniFATSectors*(tCFBSector/4))
	for i := range miniFAT {
		miniFAT[i] = tCFBFreeSect
	}
	writeChain(miniFAT, 0, nInfoMini)
	writeChain(miniFAT, nInfoMini, nPkgMini)

	out := make([]byte, tCFBHeaderSize+total*tCFBSector)
	copy(out[:8], []byte{0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1})
	binary.LittleEndian.PutUint16(out[24:], 0x003E) // minor version
	binary.LittleEndian.PutUint16(out[26:], 3)      // major version
	binary.LittleEndian.PutUint16(out[28:], 0xFFFE) // byte order
	binary.LittleEndian.PutUint16(out[30:], 9)      // sector shift
	binary.LittleEndian.PutUint16(out[32:], 6)      // mini sector shift
	binary.LittleEndian.PutUint32(out[44:], 1)      // NumFATSectors
	binary.LittleEndian.PutUint32(out[48:], 1)      // FirstDirSector
	binary.LittleEndian.PutUint32(out[56:], tCFBCutoff)
	if miniFATSectors > 0 {
		binary.LittleEndian.PutUint32(out[60:], uint32(miniFATStart))
	} else {
		binary.LittleEndian.PutUint32(out[60:], tCFBEndOfChain)
	}
	binary.LittleEndian.PutUint32(out[64:], uint32(miniFATSectors))
	binary.LittleEndian.PutUint32(out[68:], tCFBEndOfChain) // FirstDIFATSector
	for i := 0; i < 109; i++ {
		binary.LittleEndian.PutUint32(out[76+i*4:], tCFBFreeSect)
	}
	binary.LittleEndian.PutUint32(out[76:], 0) // DIFAT[0] = FAT sector 0

	for j := 0; j < 128; j++ {
		binary.LittleEndian.PutUint32(out[tCFBHeaderSize+j*4:], fat[j])
	}
	if miniFATSectors > 0 {
		mfOff := tCFBHeaderSize + miniFATStart*tCFBSector
		for i, v := range miniFAT {
			binary.LittleEndian.PutUint32(out[mfOff+i*4:], v)
		}
	}
	if totalMini > 0 {
		msOff := tCFBHeaderSize + miniStreamStart*tCFBSector
		if infoMini {
			copy(out[msOff:], infoStream)
		}
		if pkgMini {
			copy(out[msOff+nInfoMini*tCFBMiniSector:], pkgStream)
		}
	}
	if !infoMini {
		copy(out[tCFBHeaderSize+infoStart*tCFBSector:], infoStream)
	}
	if !pkgMini {
		copy(out[tCFBHeaderSize+pkgStart*tCFBSector:], pkgStream)
	}

	dirOff := tCFBHeaderSize + tCFBSector // directory is sector 1
	putEntry := func(idx int, name string, etype, color byte, left, right, child, start uint32, size uint64) {
		e := dirOff + idx*tCFBDirEntry
		for i, ch := range name {
			if i*2+1 >= 64 {
				break
			}
			out[e+i*2] = byte(ch)
		}
		binary.LittleEndian.PutUint16(out[e+64:], uint16(len(name)*2+2))
		out[e+66] = etype
		out[e+67] = color
		binary.LittleEndian.PutUint32(out[e+68:], left)
		binary.LittleEndian.PutUint32(out[e+72:], right)
		binary.LittleEndian.PutUint32(out[e+76:], child)
		binary.LittleEndian.PutUint32(out[e+116:], start)
		binary.LittleEndian.PutUint64(out[e+120:], size)
	}
	rootStart, rootSize := uint32(tCFBEndOfChain), uint64(0)
	if totalMini > 0 {
		rootStart, rootSize = uint32(miniStreamStart), uint64(miniBytes)
	}
	putEntry(0, "Root Entry", 5, 1, tCFBFreeSect, tCFBFreeSect, 1, rootStart, rootSize)
	// EncryptionInfo is the black sibling-tree root; EncryptedPackage is its
	// red right child ([MS-CFB] 2.6.1).
	infoStartField := uint32(infoStart)
	if infoMini {
		infoStartField = 0
	}
	putEntry(1, "EncryptionInfo", 2, 1, tCFBFreeSect, 2, tCFBFreeSect, infoStartField, uint64(len(infoStream)))
	pkgStartField := uint32(pkgStart)
	if pkgMini {
		pkgStartField = uint32(nInfoMini)
	}
	putEntry(2, "EncryptedPackage", 2, 0, tCFBFreeSect, tCFBFreeSect, tCFBFreeSect, pkgStartField, uint64(len(pkgStream)))
	// Entry 3 stays unused: type 0 with NOSTREAM siblings.
	binary.LittleEndian.PutUint32(out[dirOff+3*tCFBDirEntry+68:], tCFBFreeSect)
	binary.LittleEndian.PutUint32(out[dirOff+3*tCFBDirEntry+72:], tCFBFreeSect)
	binary.LittleEndian.PutUint32(out[dirOff+3*tCFBDirEntry+76:], tCFBFreeSect)

	return out
}

// makeEncryptedFile saves a small password-protected workbook and returns
// the file path plus the raw container bytes.
func makeEncryptedFile(t *testing.T, password, cellVal string) (string, []byte) {
	t.Helper()
	wb := cells_foss.NewWorkbook()
	wb.Worksheets[0].Cells().Set("A1", cellVal)
	if err := wb.SetPassword(password); err != nil {
		t.Fatalf("SetPassword: %v", err)
	}
	p := filepath.Join(t.TempDir(), "enc.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	data, err := os.ReadFile(p)
	if err != nil {
		t.Fatalf("ReadFile: %v", err)
	}
	return p, data
}

// repackEncrypted rebuilds a library-produced container with a mutated
// EncryptionInfo XML (the EncryptedPackage stream is carried over verbatim)
// and writes it to a fresh file, returning the path.
func repackEncrypted(t *testing.T, orig []byte, mutate func(infoXML string) string) string {
	t.Helper()
	entries := parseCFBForTest(t, orig)
	info, ok := entries["EncryptionInfo"]
	if !ok {
		t.Fatal("container has no EncryptionInfo stream")
	}
	pkg, ok := entries["EncryptedPackage"]
	if !ok {
		t.Fatal("container has no EncryptedPackage stream")
	}
	if len(info.Data) < 8 {
		t.Fatal("EncryptionInfo stream too short")
	}
	newXML := mutate(string(info.Data[8:]))
	newInfo := make([]byte, 8+len(newXML))
	copy(newInfo[:8], info.Data[:8])
	copy(newInfo[8:], newXML)
	container := buildCFBForTest(t, newInfo, pkg.Data)
	p := filepath.Join(t.TempDir(), "mutated.xlsx")
	if err := os.WriteFile(p, container, 0o644); err != nil {
		t.Fatalf("WriteFile: %v", err)
	}
	return p
}

// loadExpectFast runs LoadWithPassword in a goroutine and fails the test if
// it does not return within the timeout — proving hostile parameters are
// rejected before any expensive key derivation instead of hanging.
func loadExpectFast(t *testing.T, path, password string, timeout time.Duration) error {
	t.Helper()
	ch := make(chan error, 1)
	go func() {
		_, err := cells_foss.LoadWithPassword(path, password)
		ch <- err
	}()
	select {
	case err := <-ch:
		return err
	case <-time.After(timeout):
		t.Fatalf("LoadWithPassword did not return within %v — parameter not rejected before derivation", timeout)
		return nil
	}
}

// utf16leBytes encodes s as little-endian UTF-16 without a terminator.
func utf16leBytes(s string) []byte {
	var b bytes.Buffer
	for _, r := range s {
		if r <= 0xFFFF {
			binary.Write(&b, binary.LittleEndian, uint16(r))
		} else {
			r -= 0x10000
			binary.Write(&b, binary.LittleEndian, uint16(0xD800|(r>>10)))
			binary.Write(&b, binary.LittleEndian, uint16(0xDC00|(r&0x3FF)))
		}
	}
	return b.Bytes()
}

// TestEncryption_HostileCFBShortInfo covers the P0 panic: a container whose
// EncryptionInfo directory entry declares a size below the 8-byte header
// (including zero) used to be indexed at offset 4 before any length check,
// crashing both LoadWithPassword and LoadFromWithPassword.
func TestEncryption_HostileCFBShortInfo(t *testing.T) {
	_, orig := makeEncryptedFile(t, "pw", "payload")
	info := parseCFBForTest(t, orig)["EncryptionInfo"]

	for _, size := range []uint64{0, 4} {
		t.Run(fmt.Sprintf("infoSize%d", size), func(t *testing.T) {
			mutated := append([]byte(nil), orig...)
			binary.LittleEndian.PutUint64(mutated[info.Offset+120:], size)
			p := filepath.Join(t.TempDir(), "hostile.xlsx")
			if err := os.WriteFile(p, mutated, 0o644); err != nil {
				t.Fatalf("WriteFile: %v", err)
			}

			if _, err := cells_foss.LoadWithPassword(p, "pw"); err == nil {
				t.Error("LoadWithPassword should fail on a truncated EncryptionInfo")
			}
			f, err := os.Open(p)
			if err != nil {
				t.Fatalf("Open: %v", err)
			}
			defer f.Close()
			if _, err := cells_foss.LoadFromWithPassword(f, "pw"); err == nil {
				t.Error("LoadFromWithPassword should fail on a truncated EncryptionInfo")
			}
			if _, err := cells_foss.LoadWorkbook(p); err == nil {
				t.Error("LoadWorkbook should fail on an encrypted container")
			}
		})
	}
}

// TestEncryption_SpinCountRejectedBeforeDerivation covers the CPU-DoS fix:
// spinCount values above the [MS-OFFCRYPTO] maximum of 10,000,000 must be
// rejected with a clear error before any key derivation runs.
func TestEncryption_SpinCountRejectedBeforeDerivation(t *testing.T) {
	_, orig := makeEncryptedFile(t, "pw", "payload")

	cases := []struct{ name, value string }{
		{"int32max", "2147483647"},
		{"limitPlusOne", "10000001"},
		{"int64scale", "9000000000000"},
	}
	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			p := repackEncrypted(t, orig, func(x string) string {
				if !strings.Contains(x, `spinCount="100000"`) {
					t.Fatal("spinCount attribute not found in EncryptionInfo")
				}
				return strings.Replace(x, `spinCount="100000"`, `spinCount="`+tc.value+`"`, 1)
			})
			err := loadExpectFast(t, p, "pw", 10*time.Second)
			if err == nil {
				t.Fatal("huge spinCount accepted; want rejection")
			}
			if !strings.Contains(err.Error(), "spinCount") {
				t.Errorf("error = %v; want mention of spinCount", err)
			}
		})
	}

	// Acceptance of spinCount values within the limit is covered by every
	// unmodified round-trip test (the library writes spinCount=100000);
	// probing the exact limit would run a multi-second real derivation.
}

// TestEncryption_KeyBitsValidation covers the allocation-DoS fix: only the
// three AES key sizes may reach key derivation.
func TestEncryption_KeyBitsValidation(t *testing.T) {
	_, orig := makeEncryptedFile(t, "pw", "payload")

	const kdPrefix = `<keyData saltSize="16" blockSize="16" keyBits="256"`
	const ekPrefix = `<p:encryptedKey saltSize="16" blockSize="16" keyBits="256"`

	cases := []struct {
		name string
		old  string
		new  string
	}{
		{"keyEncryptorHuge", ekPrefix, ekPrefix[:len(ekPrefix)-4] + `8000000000"`},
		{"keyEncryptorNonAES", ekPrefix, ekPrefix[:len(ekPrefix)-4] + `512"`},
		{"keyDataHuge", kdPrefix, kdPrefix[:len(kdPrefix)-4] + `8000000000"`},
	}
	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			p := repackEncrypted(t, orig, func(x string) string {
				if !strings.Contains(x, tc.old) {
					t.Fatalf("pattern %q not found in EncryptionInfo", tc.old)
				}
				return strings.Replace(x, tc.old, tc.new, 1)
			})
			err := loadExpectFast(t, p, "pw", 10*time.Second)
			if err == nil {
				t.Fatal("out-of-range keyBits accepted; want rejection")
			}
			if !strings.Contains(err.Error(), "keyBits") {
				t.Errorf("error = %v; want mention of keyBits", err)
			}
		})
	}
}

// TestEncryption_CFBDirectoryColors asserts the directory sibling tree the
// writer produces satisfies the [MS-CFB] 2.6.1 red-black properties for the
// two-stream layout: black EncryptionInfo root, red EncryptedPackage right
// child, and the reader still round-trips the file.
func TestEncryption_CFBDirectoryColors(t *testing.T) {
	p, data := makeEncryptedFile(t, "pw", "colors")
	entries := parseCFBForTest(t, data)

	root, ok := entries["Root Entry"]
	if !ok {
		t.Fatal("no Root Entry")
	}
	info, ok := entries["EncryptionInfo"]
	if !ok {
		t.Fatal("no EncryptionInfo entry")
	}
	pkg, ok := entries["EncryptedPackage"]
	if !ok {
		t.Fatal("no EncryptedPackage entry")
	}

	if root.Color != 1 {
		t.Errorf("root color = %d, want 1 (black)", root.Color)
	}
	if info.Color != 1 {
		t.Errorf("EncryptionInfo color = %d, want 1 (black sibling-tree root)", info.Color)
	}
	if pkg.Color != 0 {
		t.Errorf("EncryptedPackage color = %d, want 0 (red right child)", pkg.Color)
	}

	// Sibling wiring: the root's child is EncryptionInfo, whose right
	// sibling is EncryptedPackage (entry id 2); both children are leaves.
	if child := binary.LittleEndian.Uint32(data[root.Offset+76:]); child != 1 {
		t.Errorf("root ChildID = %d, want 1", child)
	}
	if right := binary.LittleEndian.Uint32(data[info.Offset+72:]); right != 2 {
		t.Errorf("EncryptionInfo RightSiblingID = %d, want 2", right)
	}
	if left := binary.LittleEndian.Uint32(data[info.Offset+68:]); left != tCFBFreeSect {
		t.Errorf("EncryptionInfo LeftSiblingID = %#x, want NOSTREAM", left)
	}
	for _, sib := range []uint32{
		binary.LittleEndian.Uint32(data[pkg.Offset+68:]),
		binary.LittleEndian.Uint32(data[pkg.Offset+72:]),
	} {
		if sib != tCFBFreeSect {
			t.Errorf("EncryptedPackage sibling = %#x, want NOSTREAM", sib)
		}
	}

	// The recolored container must still load.
	wb, err := cells_foss.LoadWithPassword(p, "pw")
	if err != nil {
		t.Fatalf("LoadWithPassword: %v", err)
	}
	c, err := wb.Worksheets[0].Cells().Get("A1")
	if err != nil || c.AsString() != "colors" {
		t.Errorf("A1 = %v (%v), want colors", c.AsString(), err)
	}
}

// TestEncryption_LargeEncryptionInfoRegularSectors covers the latent writer
// bug: an EncryptionInfo stream at or above the 4096-byte mini-stream cutoff
// must be stored in regular sectors. The writer path cannot be triggered
// through the public API today (the info XML is ~1.3 KB), so the test builds
// the container shape the fixed writer produces — large info in regular
// sectors, package in the mini-stream — and asserts it round-trips.
func TestEncryption_LargeEncryptionInfoRegularSectors(t *testing.T) {
	_, orig := makeEncryptedFile(t, "pw", "payload")
	entries := parseCFBForTest(t, orig)
	info := entries["EncryptionInfo"]
	pkg := entries["EncryptedPackage"]
	infoXML := string(info.Data[8:])

	// Pad the XML with a comment so the stream (8-byte header + XML)
	// reaches the cutoff exactly. Comments do not affect XML parsing.
	pad := tCFBCutoff - len(info.Data)
	if pad < len("<!---->") {
		t.Fatalf("info stream unexpectedly large (%d bytes)", len(info.Data))
	}
	comment := "<!--" + strings.Repeat("A", pad-len("<!---->")) + "-->"
	paddedXML := strings.Replace(infoXML, "</encryption>", comment+"</encryption>", 1)
	newInfo := make([]byte, 0, 8+len(paddedXML))
	newInfo = append(newInfo, info.Data[:8]...)
	newInfo = append(newInfo, paddedXML...)
	if len(newInfo) < tCFBCutoff {
		t.Fatalf("padded info stream is %d bytes, want >= %d", len(newInfo), tCFBCutoff)
	}

	container := buildCFBForTest(t, newInfo, pkg.Data)

	// The stream must come back byte-identical and live in regular sectors.
	rentries := parseCFBForTest(t, container)
	rinfo := rentries["EncryptionInfo"]
	if !bytes.Equal(rinfo.Data, newInfo) {
		t.Fatal("large EncryptionInfo did not round-trip through regular sectors")
	}
	if rinfo.Start < 2 {
		t.Errorf("StartSector = %d; a stream at/above the cutoff must point at regular sectors", rinfo.Start)
	}

	p := filepath.Join(t.TempDir(), "biginfo.xlsx")
	if err := os.WriteFile(p, container, 0o644); err != nil {
		t.Fatalf("WriteFile: %v", err)
	}
	if _, err := cells_foss.LoadWithPassword(p, "wrong"); err == nil {
		t.Error("wrong password should fail")
	}
	wb, err := cells_foss.LoadWithPassword(p, "pw")
	if err != nil {
		t.Fatalf("LoadWithPassword with regular-sector EncryptionInfo: %v", err)
	}
	c, err := wb.Worksheets[0].Cells().Get("A1")
	if err != nil || c.AsString() != "payload" {
		t.Errorf("A1 = %v (%v), want payload", c.AsString(), err)
	}
}

// TestEncryption_VerifierInputUsesKeyEncryptorSaltSize covers the verifier
// domain fix: the decrypted verifier input length belongs to the
// keyEncryptor (ek.SaltSize, bounded by the decrypted length), not to
// keyData's SaltSize.
func TestEncryption_VerifierInputUsesKeyEncryptorSaltSize(t *testing.T) {
	_, orig := makeEncryptedFile(t, "pw", "payload")

	t.Run("keyDataSaltSizeDiffers", func(t *testing.T) {
		// keyData's saltSize drives package IVs only; inflating it must not
		// break the password check.
		p := repackEncrypted(t, orig, func(x string) string {
			if !strings.Contains(x, `<keyData saltSize="16"`) {
				t.Fatal("keyData pattern not found")
			}
			return strings.Replace(x, `<keyData saltSize="16"`, `<keyData saltSize="32"`, 1)
		})
		wb, err := cells_foss.LoadWithPassword(p, "pw")
		if err != nil {
			t.Fatalf("correct password rejected when keyData saltSize differs: %v", err)
		}
		c, err := wb.Worksheets[0].Cells().Get("A1")
		if err != nil || c.AsString() != "payload" {
			t.Errorf("A1 = %v (%v), want payload", c.AsString(), err)
		}
		if _, err := cells_foss.LoadWithPassword(p, "nope"); err == nil {
			t.Error("wrong password accepted")
		}
	})

	t.Run("keyEncryptorSaltSizeAboveDecryptedLength", func(t *testing.T) {
		// ek.SaltSize larger than the actual verifier input must be bounded
		// by the decrypted length instead of failing the comparison.
		p := repackEncrypted(t, orig, func(x string) string {
			if !strings.Contains(x, `<p:encryptedKey saltSize="16"`) {
				t.Fatal("encryptedKey pattern not found")
			}
			return strings.Replace(x, `<p:encryptedKey saltSize="16"`, `<p:encryptedKey saltSize="32"`, 1)
		})
		if _, err := cells_foss.LoadWithPassword(p, "pw"); err != nil {
			t.Fatalf("correct password rejected when ek saltSize exceeds verifier length: %v", err)
		}
		if _, err := cells_foss.LoadWithPassword(p, "nope"); err == nil {
			t.Error("wrong password accepted")
		}
	})
}

// Agile block keys ([MS-OFFCRYPTO] 2.3.4.11–2.3.4.16), wire order.
var (
	tBlockKeyVerifierHashInput = []byte{0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79}
	tBlockKeyVerifierHashValue = []byte{0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e}
	tBlockKeyEncryptedKeyValue = []byte{0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6}
	tBlockKeyDataIntegrityKey  = []byte{0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6}
	tBlockKeyDataIntegrityVal  = []byte{0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33}
)

// buildSHA1AgileContainer produces a complete agile-encrypted container
// using SHA-1 and AES-128 — the parameter mix where the 20-byte HMAC key
// and value sit padded inside 32-byte encrypted blocks. mutatePkg (optional)
// tampers with the ciphertext after the HMAC was computed.
func buildSHA1AgileContainer(t *testing.T, plaintext []byte, password string, mutatePkg func(ciphertext []byte)) []byte {
	t.Helper()
	const (
		keyBytes = 16 // AES-128
		spin     = 50000
	)
	randBytes := func(n int) []byte {
		b := make([]byte, n)
		if _, err := io.ReadFull(rand.Reader, b); err != nil {
			t.Fatalf("rand: %v", err)
		}
		return b
	}
	sum := func(parts ...[]byte) []byte {
		h := sha1.New()
		for _, p := range parts {
			h.Write(p)
		}
		return h.Sum(nil)
	}
	// derive implements [MS-OFFCRYPTO] 2.3.4.11 for SHA-1: little-endian
	// iterator, then a final hash with the block key, truncated to keyBytes.
	derive := func(salt, blockKey []byte) []byte {
		h := sha1.New()
		h.Write(salt)
		h.Write(utf16leBytes(password))
		digest := h.Sum(nil)
		for i := 0; i < spin; i++ {
			h.Reset()
			var ib [4]byte
			binary.LittleEndian.PutUint32(ib[:], uint32(i))
			h.Write(ib[:])
			h.Write(digest)
			digest = h.Sum(nil)
		}
		return sum(digest, blockKey)[:keyBytes]
	}
	cbcEnc := func(key, iv, data []byte) []byte {
		block, err := aes.NewCipher(key)
		if err != nil {
			t.Fatalf("aes: %v", err)
		}
		if len(data)%16 != 0 {
			t.Fatalf("plaintext not block-aligned (%d)", len(data))
		}
		out := make([]byte, len(data))
		cipher.NewCBCEncrypter(block, iv).CryptBlocks(out, data)
		return out
	}
	padRand := func(data []byte) []byte {
		rem := len(data) % 16
		if rem == 0 {
			return data
		}
		out := make([]byte, len(data)+16-rem)
		copy(out, data)
		copy(out[len(data):], randBytes(16-rem))
		return out
	}
	le32 := func(i int) []byte {
		b := make([]byte, 4)
		binary.LittleEndian.PutUint32(b, uint32(i))
		return b
	}

	pkgSalt := randBytes(16)
	pwSalt := randBytes(16)
	secretKey := randBytes(keyBytes)

	verifierInput := randBytes(16)
	encVerIn := cbcEnc(derive(pwSalt, tBlockKeyVerifierHashInput), pwSalt, verifierInput)
	encVerVal := cbcEnc(derive(pwSalt, tBlockKeyVerifierHashValue), pwSalt, padRand(sum(verifierInput)))
	encKeyValue := cbcEnc(derive(pwSalt, tBlockKeyEncryptedKeyValue), pwSalt, secretKey)

	// Segment-wise package encryption ([MS-OFFCRYPTO] 2.3.4.15).
	var ciphertext []byte
	for i, off := 0, 0; off < len(plaintext) || i == 0; i++ {
		end := off + 4096
		if end > len(plaintext) {
			end = len(plaintext)
		}
		iv := sum(pkgSalt, le32(i))[:16]
		ciphertext = append(ciphertext, cbcEnc(secretKey, iv, padRand(plaintext[off:end]))...)
		if end >= len(plaintext) {
			break
		}
		off = end
	}

	// dataIntegrity ([MS-OFFCRYPTO] 2.3.4.16) with SHA-1: the 20-byte key
	// and value are padded with random bytes to 32-byte blocks.
	hmacKey := randBytes(sha1.Size)
	iv1 := sum(pkgSalt, tBlockKeyDataIntegrityKey)[:16]
	iv2 := sum(pkgSalt, tBlockKeyDataIntegrityVal)[:16]
	encHmacKey := cbcEnc(secretKey, iv1, padRand(hmacKey))
	mac := hmac.New(sha1.New, hmacKey)
	var sizeHdr [8]byte
	binary.LittleEndian.PutUint64(sizeHdr[:], uint64(len(plaintext)))
	mac.Write(sizeHdr[:])
	mac.Write(ciphertext)
	encHmacVal := cbcEnc(secretKey, iv2, padRand(mac.Sum(nil)))

	if mutatePkg != nil {
		mutatePkg(ciphertext)
	}

	b64 := base64.StdEncoding.EncodeToString
	infoXML := fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password">
  <keyData saltSize="16" blockSize="16" keyBits="128" hashSize="20" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA1" saltValue="%s"/>
  <dataIntegrity encryptedHmacKey="%s" encryptedHmacValue="%s"/>
  <keyEncryptors>
    <keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">
      <p:encryptedKey saltSize="16" blockSize="16" keyBits="128" hashSize="20" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA1" saltValue="%s" spinCount="%d" encryptedVerifierHashInput="%s" encryptedVerifierHashValue="%s" encryptedKeyValue="%s"/>
    </keyEncryptor>
  </keyEncryptors>
</encryption>
`, b64(pkgSalt), b64(encHmacKey), b64(encHmacVal), b64(pwSalt), spin,
		b64(encVerIn), b64(encVerVal), b64(encKeyValue))

	infoStream := make([]byte, 8+len(infoXML))
	binary.LittleEndian.PutUint32(infoStream[:4], 0x00040004)
	binary.LittleEndian.PutUint32(infoStream[4:8], 0x40)
	copy(infoStream[8:], infoXML)

	pkgStream := make([]byte, 8+len(ciphertext))
	binary.LittleEndian.PutUint64(pkgStream[:8], uint64(len(plaintext)))
	copy(pkgStream[8:], ciphertext)

	return buildCFBForTest(t, infoStream, pkgStream)
}

// TestEncryption_SHA1AgileDataIntegrity covers the HMAC truncation fix: a
// SHA-1 agile file stores its 20-byte HMAC key and value padded inside
// 32-byte encrypted blocks, and the padding must be dropped before the
// constant-time comparison. Such files used to always fail as tampered.
func TestEncryption_SHA1AgileDataIntegrity(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	wb.Worksheets[0].Cells().Set("A1", "sha1-payload")
	plainPath := filepath.Join(t.TempDir(), "plain.xlsx")
	if err := wb.Save(plainPath); err != nil {
		t.Fatalf("Save: %v", err)
	}
	zipBytes, err := os.ReadFile(plainPath)
	if err != nil {
		t.Fatalf("ReadFile: %v", err)
	}

	const password = "sha1pw"

	container := buildSHA1AgileContainer(t, zipBytes, password, nil)
	p := filepath.Join(t.TempDir(), "sha1.xlsx")
	if err := os.WriteFile(p, container, 0o644); err != nil {
		t.Fatalf("WriteFile: %v", err)
	}

	if _, err := cells_foss.LoadWithPassword(p, "wrong"); err == nil {
		t.Error("wrong password should fail on SHA-1 agile file")
	}
	loaded, err := cells_foss.LoadWithPassword(p, password)
	if err != nil {
		t.Fatalf("SHA-1 agile file rejected: %v", err)
	}
	c, err := loaded.Worksheets[0].Cells().Get("A1")
	if err != nil || c.AsString() != "sha1-payload" {
		t.Errorf("A1 = %v (%v), want sha1-payload", c.AsString(), err)
	}

	// A single flipped ciphertext byte must still fail the integrity check
	// (the truncation fix must not weaken tamper detection).
	tampered := buildSHA1AgileContainer(t, zipBytes, password, func(ct []byte) {
		ct[len(ct)/2] ^= 0xFF
	})
	tp := filepath.Join(t.TempDir(), "sha1-tampered.xlsx")
	if err := os.WriteFile(tp, tampered, 0o644); err != nil {
		t.Fatalf("WriteFile: %v", err)
	}
	if _, err := cells_foss.LoadWithPassword(tp, password); err == nil {
		t.Error("tampered SHA-1 file accepted; want integrity failure")
	} else if !strings.Contains(err.Error(), "integrity") && !strings.Contains(err.Error(), "HMAC") {
		t.Errorf("unexpected error for tampered file: %v", err)
	}
}
