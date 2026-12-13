// in root directory, run 'go mod init [projectname]'

package main

import (
	"bytes"
	"context"
	"crypto/ecdsa"
	"crypto/elliptic"
	"crypto/rand"
	"crypto/subtle"
	"crypto/x509"
	"crypto/x509/pkix"
	"encoding/binary"
	"encoding/hex"
	"encoding/json"
	"encoding/pem"
	"fmt"
	"hash/crc32"
	"image"
	"image/png"
	"io"
	"io/fs"
	"log"
	"math/big"
	"mime"
	"net"
	"net/http"
	"os"
	"os/exec"
	"path/filepath"
	"strconv"
	"strings"
	"syscall"
	"time"
	"unsafe"

	"golang.org/x/sys/windows"
)

// incoming JSON from add-in (code and note)
// Code: this is passed to lilypond.exe for rendering
// LyArgs: additional commandline arguments to be passed to lilypond
// TODO 20261031: LyArgs needs to be split into tokens for exec.CommandContext ...
type POSTCode struct {
	Code       string `json:"code"`
	LyArgs     string `json:"lyargs"`
	Resolution string `json:"resolution"`
}

type POSTresponse struct {
	Message string `json:"message"`
	Image   []byte `json:"img"`
}

type capWriter struct {
	buf bytes.Buffer
	max int
}

// method for writing to capWriter ...
func (c *capWriter) Write(p []byte) (int, error) {
	if c.buf.Len()+len(p) > c.max {
		return len(p), nil
	} // drop the excess
	return c.buf.Write(p)
}

const (
	addr         = "127.0.0.1:3000"                 // loopback only: unreachable from the network
	addrAlt      = "localhost:3000"                 // used for Host validation
	maxImageSize = 4096 << 10                       // maximum file size handled
	selfOrigin   = "https://localhost:3000"         // what the add-in's pages will report as their origin
	rendererEx   = ".\\lilypond\\bin\\lilypond.exe" // placeholder: your external program, sits next to this exe
	instanceMax  = 2                                // limit concurrent lilypond instances
)

/** for NtResumeProcess support; see func ResumeProcess() */
var (
	modntdll            = windows.NewLazySystemDLL("ntdll.dll")
	procNtResumeProcess = modntdll.NewProc("NtResumeProcess")
)

// values used by warmingRender(). See notes there.
var lastWarming time.Time = time.Now().Add(-warmingInterval) // initially, we want to run our warming code ...
const warmingInterval = 5 * time.Minute
const warmingCode = `% MsLily formatting for small, inline images
\version "2.26"

\paper { 
paper-height = 150 \mm
indent = 0 \mm
oddFooterMarkup =##f
oddHeaderMarkup =##f
bookTitleMarkup = ##f
scoreTitleMarkup = ##f
system-system-spacing.padding = #0
}

\layout { 
line-width = 159\mm
ragged-right = ##t
}

#(set-global-staff-size 22)
\pointAndClickOff

\score { { \relative c' { 
c1
} } }`

// count of currently-running lilypond instances ...
var instanceCount = 0

// token applied to HTML headers ... generated on each run of the server
var apiToken = ""

// explicit resolutions rather than testing for variants.
//
//	argstring := "-dcrop -fpng --png " + postData.LyArgs + " -o " + tmp + " " + inPath
var allowedUserLyFlags = map[string]bool{
	"-dcrop":                   true,
	"-fpng":                    true,
	"--png":                    true,
	"-o":                       true,
	"-dresolution=200":         true,
	"-dresolution=300":         true,
	"-dresolution=600":         true,
	"-dresolution=1200":        true,
	"-dpixmap-format=pngalpha": true,
	"-dno-point-and-click":     true,
	"-dbackend=cairo":          true,
}

// DISABLED: go:embed static
// var staticFiles embed.FS

// MARK: MAIN
// ////////
// Windows: create/place a certificate on first run, then run the server.
func main() {

	//////
	// CERTIFICATE MANAGEMENT - WINDOWS
	//////

	// Append to data dir C:\Users\X\AppData\Roaming\WordAddinServer
	// call os.UserConfigDir(). That returns dirname & error message, but we'll take just the first return (dirname). Ignore second return by setting _
	base, _ := os.UserConfigDir()               // get %AppData%\Roaming
	dir := filepath.Join(base, "MsLily2Server") // prepare subdir name
	err := os.MkdirAll(dir, 0o700)              // mkdir
	if err != nil {
		log.Fatal("failed to create data directory: ", err)
	}
	certPath := filepath.Join(dir, "cert.pem") // prepare complete path/filename
	keyPath := filepath.Join(dir, "key.pem")   // prepare complete path/filename

	// First run: make a cert and ask Windows to trust it (shows a one-time prompt).
	// This isn't a great test: it just checks to see if the file exists ... that doesn't guarantee it's valid or trusted.
	// TODO: check if the cert is valid and trusted, and if not, make a new one and add it to the store.
	if _, err := os.Stat(certPath); err != nil {
		if err := makeCert(certPath, keyPath); err != nil {
			log.Fatal("cert generation failed: ", err)
		}
		out, err := exec.Command("certutil", "-user", "-addstore", "Root", certPath).CombinedOutput()
		if err != nil {
			log.Printf("certutil failed: %v\n%s", err, out)
		}
	}

	//////
	// SERVER
	//////

	apiToken = mustRandomHex(32) // injected into taskpane.html

	mux := http.NewServeMux()                                               // create mutiplexer for routing
	mux.Handle("/", requestNoCaching(http.FileServer(http.Dir("./dist/")))) // handle root by serving local FS
	mux.Handle("/taskpane.html", requestNoCaching(http.HandlerFunc(handleTaskpaneHTML)))
	mux.HandleFunc("/api/notes", handleRequests)                                  // handle calls to /api/notes by calling handleRequests()
	mux.HandleFunc("/api/warming", func(w http.ResponseWriter, r *http.Request) { // trigger warmingRender()
		go warmingRender()
		w.WriteHeader(http.StatusAccepted)
	})

	log.Println("server is listening on", selfOrigin, "; close with Ctrl+C")
	log.Fatal(http.ListenAndServeTLS(addr, certPath, keyPath, mux))
}

/////
// MARK: Server Wraps
/////

type statusRecorder struct {
	http.ResponseWriter
	status int
	bytes  int
}

func (s *statusRecorder) WriteHeader(code int) {
	s.status = code
	s.ResponseWriter.WriteHeader(code)
}

func (s *statusRecorder) Write(b []byte) (int, error) {
	if s.status == 0 {
		s.status = http.StatusOK // Write without WriteHeader implies 200
	}
	n, err := s.ResponseWriter.Write(b)
	s.bytes += n
	return n, err
}

// TODO: provide routes to turn on/off message logging ...
func requestNoCaching(h http.Handler) http.Handler {
	return http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		/*
			rec := &statusRecorder{ResponseWriter: w}

			log.Printf("-> %s %s proto=%s range=%q inm=%q ims=%q ae=%q",
				r.Method, r.URL.RequestURI(), r.Proto,
				r.Header.Get("Range"), r.Header.Get("If-None-Match"),
				r.Header.Get("If-Modified-Since"), r.Header.Get("Accept-Encoding"))
		*/
		w.Header().Set("Cache-Control", "no-store, must-revalidate")
		w.Header().Set("Pragma", "no-cache")
		w.Header().Set("Expires", "0")
		h.ServeHTTP(w, r)

		/*
			log.Printf("<- %s %s %d %q len=%q wrote=%d ctxErr=%v",
				r.Method, r.URL.Path, rec.status,
				rec.Header().Get("Content-Type"), rec.Header().Get("Content-Length"),
				rec.bytes, r.Context().Err())
		*/
	})
}

////////
// MARK: Sanitiser
////////

func filterArgList(arglist []string, outPath string, inPath string) bool {
	// log.Printf("Count of tokens in argstring: %d", len(arglist))
	for index := 0; index < len(arglist); index++ {

		itemName := arglist[index]

		if (len(itemName) >= 2) && (itemName[:2] == "-e") {
			log.Printf("%d: WARNING: %s", index, itemName)
			return false
		}

		if !allowedUserLyFlags[itemName] {
			log.Printf("%d: bad argument: %s", index, itemName)
			return false
		} /*else {
			log.Printf("%d: pass: %s", index, itemName)
		} */

		if itemName == "-o" {
			// two items after -o should be a valid filename ...
			index++
			if !fs.ValidPath(arglist[index]) || (outPath != arglist[index]) {
				log.Printf("%d: bad target provided to -o. Expected %s, rec'd: %s", index, outPath, arglist[index])
				return false
			} /*else {
				log.Printf("%d: valid target passed to -o: %s", index, arglist[index])
			}*/

			index++
			if !fs.ValidPath(arglist[index]) || (inPath != arglist[index]) {
				log.Printf("%d: bad input filename. Expected %s, rec'd: %s", index, inPath, arglist[index])
				return false
			} /*else {
				log.Printf("%d: valid input filename provided: %s", index, arglist[index])
			}*/

		}
	}
	return true
}

func filterArgString(argstring string, outPath string, inPath string) bool {
	arglist := strings.Split(argstring, " ")
	return filterArgList(arglist, outPath, inPath)
}

//////
// MARK: Responses
//////

/** create job object for wrapping a running process. Note 10s processing timeout. */
func newJob() (windows.Handle, error) {

	// create new job object
	job, err := windows.CreateJobObject(nil, nil)
	if err != nil {
		return 0, err
	}

	// settings: kill on close, limit memory & process count
	// consider adding JOB_OBJECT_LIMIT_PROCESS_TIME (uses PerProcessUserTimeLimit)
	var info windows.JOBOBJECT_EXTENDED_LIMIT_INFORMATION
	info.BasicLimitInformation.LimitFlags =
		windows.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE |
			windows.JOB_OBJECT_LIMIT_PROCESS_MEMORY |
			windows.JOB_OBJECT_LIMIT_ACTIVE_PROCESS |
			windows.JOB_OBJECT_LIMIT_PROCESS_TIME
	info.BasicLimitInformation.ActiveProcessLimit = 4                                  // lilypond + gs + slack
	info.ProcessMemoryLimit = 1 << 30                                                  // 1 GiB
	info.BasicLimitInformation.PerProcessUserTimeLimit = int64(10 * time.Second / 100) // using 100ns units
	_, err = windows.SetInformationJobObject(job,
		windows.JobObjectExtendedLimitInformation,
		uintptr(unsafe.Pointer(&info)), uint32(unsafe.Sizeof(info)))
	if err != nil {
		return 0, err
	}

	return job, err
}

/** resume a suspended process. Used when starting lilypond in suspended state. */
func resumeProcess(pid uint32) error {

	// open suspended process ...
	handle, err := windows.OpenProcess(windows.PROCESS_SUSPEND_RESUME, false, pid)
	if err != nil {
		return fmt.Errorf("resumeProcess(): failed to open process: %w", err)
	}
	defer windows.CloseHandle(handle)

	// Invoke NtResumeProcess(ProcessHandle)
	ntStatus, _, _ := procNtResumeProcess.Call(uintptr(handle))
	if ntStatus != 0 {
		// Convert NTSTATUS error code to a standard Windows error
		return windows.NTStatus(ntStatus)
	}

	return nil
}

/** called (background) by handleTaskpaneHTML(). Rendering sets up caches; speed user's first call. */
func warmingRender() {

	// check debounce time
	if time.Since(lastWarming) < warmingInterval {
		log.Printf("warmingRender(): lastWarming < warmingInterval; skipping.")
		return
	}
	lastWarming = time.Now()

	// create tempdir
	tmpDir, err := os.MkdirTemp("", "render")
	if err != nil {
		log.Printf("warmingRender(): error creating temp directory; halting")
		return
	}
	defer os.RemoveAll(tmpDir) // we don't want to keep these files. Delete them ASAP!

	// dump a copy of our minimal ly code to temp file
	buf := []byte(warmingCode)
	minimalFile := filepath.Join(tmpDir, "warmingRender.ly")
	err = os.WriteFile(minimalFile, buf, 0644)
	if err != nil {
		log.Printf("warmingRender(): error preparing warmingRender.ly; aborting")
		return
	}

	// create job object to wrap/manage execution
	job, err := newJob()
	if err != nil {
		log.Printf("warmingRender(): could not allocate job object; aborting")
		return
	}

	// set up execution context ...
	self, err := os.Executable()
	if err != nil {
		log.Printf("warmingRender(): error getting path to running server; aborting")
		return
	}
	exe := filepath.Join(filepath.Dir(self), rendererEx)
	ctx, cancel := context.WithTimeout(context.Background(), 10*time.Second)
	defer cancel()

	// call lilypond ... use 'standard' arguments
	argstring := "-fpng --png -dno-point-and-click -dresolution=300 -o " + tmpDir + " " + minimalFile
	args := strings.Split(argstring, " ")
	cmd := exec.CommandContext(ctx, exe, args...) // get command struct for execution ...
	cmd.SysProcAttr = &syscall.SysProcAttr{       // begin process in suspended state (avoids race before allocation to job object)
		CreationFlags: windows.CREATE_SUSPENDED, // 0x00000004
	}
	cmd.Dir = tmpDir    // run lilypond in the temp dir
	cmd.Env = []string{ // give cmd a limited set of environment variables
		"SystemRoot=" + os.Getenv("SystemRoot"), // dunno if this is good or bad ... hmm ...
		"TEMP=" + tmpDir,
		"TMP=" + tmpDir,
	}
	cmd.WaitDelay = 2 * time.Second // when process finishes, force close after 2s
	cw := &capWriter{max: 64 << 10}
	cmd.Stdout, cmd.Stderr = cw, cw

	// wait up to N seconds for other lilypond instances to finish ... then abort.
	if !awaitConcurrentInstances(3) {
		log.Printf("warmingRender(): timeout awaiting other lilypond instances; aborting")
		return
	}

	instanceCount++

	err = cmd.Start() // start process (suspended)
	if err != nil {
		log.Printf("warmingRender(): renderer startup failed: %v\n%s", err, cw.buf.String())
		return
	}
	// wrap in job while suspended:
	h, _ := windows.OpenProcess(windows.PROCESS_SET_QUOTA|windows.PROCESS_TERMINATE, false, uint32(cmd.Process.Pid))
	windows.AssignProcessToJobObject(job, h)
	defer windows.CloseHandle(job)

	startTime := time.Now()
	resumeProcess(uint32(cmd.Process.Pid)) // resume!
	err = cmd.Wait()
	durTime := time.Since(startTime) // stop timer before if/test ... JIC

	if err != nil {
		log.Printf("warmingRender(): renderer exec.Command() returned errors: %v\n%s", err, cw.buf.String())
		return
	}

	instanceCount--

	log.Printf("warmingRender(): lilypond process time: real %s / user %s / sys %s", durTime, cmd.ProcessState.UserTime(), cmd.ProcessState.SystemTime())

	log.Printf("warmingRender(): ran successfully.")

}

// inject API Token into taskpane.html
func handleTaskpaneHTML(w http.ResponseWriter, r *http.Request) {
	// refresh cache ... this should make the user's first render chipper :)
	// run concurrently:
	go warmingRender()

	b, err := os.ReadFile("./dist/taskpane.html")
	if err != nil {
		http.Error(w, "handleTaskpaneHTML(): file not found", http.StatusNotFound)
		return
	}

	tokenJS, _ := json.Marshal(apiToken)
	out := bytes.Replace(b, []byte("__API_TOKEN__"), tokenJS, 1)

	w.Header().Set("Content-Type", "text/html; charset=utf-8")
	w.Write(out)
}

// create a random Hex string. Used for generating API token
func mustRandomHex(n int) string {
	b := make([]byte, n)
	if _, err := rand.Read(b); err != nil {
		panic(err)
	}
	return hex.EncodeToString(b)
}

// various security checks to ensure the incoming request is actually legit.
func validateRequest(w http.ResponseWriter, r *http.Request) bool {

	// only allow POST request
	if r.Method != http.MethodPost {
		http.Error(w, "POST only", http.StatusMethodNotAllowed)
		// log.Printf("validateOriginAndMethod(): failed POST-only check.")
		return false
	}

	// reject other origins; only allow selfOrigin (our own pages) to call this code.
	if o := r.Header.Get("Origin"); o != "" && o != selfOrigin {
		http.Error(w, "forbidden", http.StatusForbidden)
		// log.Printf("validateOriginAndMethod(): failed Origin check.")
		return false
	}

	// checking Host (DNS rebind could subvert origin check by setting "Origin is self ... ")
	if (r.Host != addr) && (r.Host != addrAlt) {
		http.Error(w, "forbidden", http.StatusForbidden)
		// log.Printf("validateOriginAndMethod(): failed Host check.")
		return false
	}

	// only allow Sec-Fetch-Site == same-origin or blank
	if s := r.Header.Get("Sec-Fetch-Site"); (s != "") && (s != "same-origin") {
		http.Error(w, "forbidden", http.StatusForbidden)
		// log.Printf("validateOriginAndMethod(): failed Sec-Fetch-Site check (%s)", s)
		return false
	}

	// require & only allow incoming data as application/json
	if mt, _, _ := mime.ParseMediaType(r.Header.Get("Content-Type")); mt != "application/json" {
		http.Error(w, "unsupported media type", http.StatusUnsupportedMediaType)
		return false
	}

	// require caller to provide matching API token.
	token := r.Header.Get("X-API-Token")
	if subtle.ConstantTimeCompare([]byte(token), []byte(apiToken)) != 1 {
		http.Error(w, "forbidden", http.StatusForbidden)
		return false
	}

	return true
}

func readAndParse(w http.ResponseWriter, r *http.Request, postData *POSTCode, resolution *int) bool {

	// Cap request size at 32kb, then read the body.
	log.Printf("readAndParse() reading input from %s", r.RemoteAddr)
	input, err := io.ReadAll(http.MaxBytesReader(w, r.Body, 1<<15))
	if err != nil {
		http.Error(w, "bad request", http.StatusBadRequest)
		return false
	}
	// log.Printf("readAndParse() read %d bytes. Parsing...", len(input))

	// 2. parse incoming request data (JSON)

	if err := json.Unmarshal([]byte(input), &postData); err != nil {
		http.Error(w, "invalid JSON", http.StatusBadRequest)
		log.Printf("readAndParse(): error reading JSON: %v", err)
		return false
	}

	*resolution, err = strconv.Atoi(postData.Resolution)
	if err != nil {
		http.Error(w, "server error", http.StatusInternalServerError)
		log.Printf("readAndParse(): failed to convert resolution string to int: %v", err)
		return false
	}
	/*log.Printf("readAndParse() parsed JSON: Code length %d, LyArgs length %d", len(postData.Code), len(postData.LyArgs))
	log.Printf("  .LyArgs = %s", postData.LyArgs)
	log.Printf("  .Resolution = %d", resolution)
	//*/

	// stringconv input text
	postData.Code, err = strconv.Unquote(postData.Code)
	if err != nil {
		log.Printf("readAndParse() failed to unquote postData.Code: %v", err)
		http.Error(w, "Code string incorrectly unquoted", http.StatusBadRequest)
		return false
	}

	postData.LyArgs, err = strconv.Unquote(postData.LyArgs)
	if err != nil {
		log.Printf("readAndParse() failed to unquote postData.LyArgs: %v", err)
		http.Error(w, "LyArgs string incorrectly unquoted", http.StatusBadRequest)
		return false
	}

	return true
}

// wait for other instances of lilypond to finish. Exit false after waiting maxDelay seconds.
func awaitConcurrentInstances(maxDelay int) bool {

	delayed := 0
	for {
		if instanceCount >= instanceMax {
			time.Sleep(1 * time.Second)
			delayed++

			if delayed >= maxDelay {
				log.Printf("awaitConcurrentInstances(): too many concurrent lilypond instances; timeout, aborting.")
				return false
			}
		} else {
			break
		}
	}

	return true
}

// create temp dir, write user data to file, check argString is valid, call lilypond
func callRender(w http.ResponseWriter, r *http.Request, postData *POSTCode) (string, bool) {
	// create private temp dir
	//if tmp, err := os.MkdirTemp("", "render"); err != nil {
	tmpDir, err := os.MkdirTemp("", "render")
	if err != nil {
		http.Error(w, "callRender(): error creating temp directory; halting", http.StatusInternalServerError)
		return "", false
	}
	// defer os.RemoveAll(tmpDir) // don't clean up here. We return tmpDir to caller - they clean up.

	// write user input to a temp file, prepare output file path
	inPath := filepath.Join(tmpDir, "score.ly")

	if err := os.WriteFile(inPath, []byte(postData.Code), 0o700); err != nil {
		http.Error(w, "callRender(): error writing user data to temp file; halting", http.StatusInternalServerError)
		return "", false
	}
	// log.Printf("callRender() made using temp dir %s", tmp)

	// create job object to wrap/manage execution
	job, err := newJob()
	if err != nil {
		log.Printf("callRender(): could not allocate job object; aborting")
		return "", false
	}

	// Locate lilypond.exe; prepare to run with 10s timeout.
	self, err := os.Executable()
	if err != nil {
		log.Printf("callRender(): error getting path to running server; halting")
		return "", false
	}
	exe := filepath.Join(filepath.Dir(self), rendererEx)
	ctx, cancel := context.WithTimeout(r.Context(), 10*time.Second)
	defer cancel()

	// 20261125: lilypond -dcrop bashes staff-spacing ... can't use it. Use our own crop algorithm instead.
	argstring := "-fpng --png -dno-point-and-click " + postData.LyArgs + " -o " + tmpDir + " " + inPath
	log.Printf("callRender() running lilypond with args: %s", argstring)

	args := strings.Split(argstring, " ")

	if !filterArgString(argstring, tmpDir, inPath) {
		log.Printf("callRender(): Halting - failed argstring filtering.")
		return "", false
	}

	// log.Printf("caller resolution = %d", resolution)

	// 4. call external executable
	cmd := exec.CommandContext(ctx, exe, args...) // get command struct for execution ...
	cmd.SysProcAttr = &syscall.SysProcAttr{       // begin process in suspended state (avoids race before allocation to job object)
		CreationFlags: windows.CREATE_SUSPENDED, // 0x00000004
	}
	cmd.Dir = tmpDir    // run lilypond in the temp dir
	cmd.Env = []string{ // give cmd a limited set of environment variables
		"SystemRoot=" + os.Getenv("SystemRoot"), // dunno if this is good or bad ... hmm ...
		"TEMP=" + tmpDir,
		"TMP=" + tmpDir,
	}
	cmd.WaitDelay = 2 * time.Second
	cw := &capWriter{max: 64 << 10}
	cmd.Stdout, cmd.Stderr = cw, cw
	// wait up to N seconds for other lilypond instances to finish ... then abort.
	if !awaitConcurrentInstances(3) {
		http.Error(w, "callRender(): timeout awaiting other lilypond instances; failed", http.StatusInternalServerError)
		return "", false
	}
	instanceCount++

	err = cmd.Start() // run it!
	if err != nil {
		log.Printf("callRender(): renderer startup failed: %v\n%s", err, cw.buf.String())
		return "", false
	}
	// wrap in job:
	h, _ := windows.OpenProcess(windows.PROCESS_SET_QUOTA|windows.PROCESS_TERMINATE, false, uint32(cmd.Process.Pid))
	windows.AssignProcessToJobObject(job, h)
	defer windows.CloseHandle(job)

	startTime := time.Now()
	resumeProcess(uint32(cmd.Process.Pid)) // resume!
	err = cmd.Wait()
	durTime := time.Since(startTime)

	instanceCount--
	if err != nil {
		log.Printf("callRender(): renderer failed: %v\n%s\n", err, cw.buf.String())
		//http.Error(w, "callRender(): renderer failed", http.StatusInternalServerError)

		_, halfMsg, _ := strings.Cut(cw.buf.String(), "score.ly:")
		msg, _, _ := strings.Cut(halfMsg, "\nInterpreting music...")
		rep := strings.ReplaceAll(tmpDir, `\`, `/`) + `/`
		msg = strings.ReplaceAll(msg, rep, "")
		log.Printf("callRender(): replaced %s", rep)
		return "score.ly:" + msg, false
	}

	log.Printf("callRender(): lilypond run time: real %s / user %s / sys %s", durTime, cmd.ProcessState.UserTime(), cmd.ProcessState.SystemTime())

	return tmpDir, true
}

// handle calls to /api/notes: read the POST body, write it to a temp file, run the external renderer, return the output.
func handleRequests(w http.ResponseWriter, r *http.Request) {

	// security & sanity chacks
	if !validateRequest(w, r) {
		log.Printf("handleRequests(): failed security validation. Ignoring request.")
		return
	}

	// read incoming code
	var postData POSTCode
	var resolution int
	if !readAndParse(w, r, &postData, &resolution) {
		return
	}

	// render (call lilypond)
	renderOutput, success := callRender(w, r, &postData)
	if !success {
		log.Printf("handleRequests(): callRender() returned an error: %s", renderOutput)
		w.Header().Set("Content-Type", "application/json")
		if err := json.NewEncoder(w).Encode(POSTresponse{Message: renderOutput}); err != nil {
			log.Printf("handleRequests(): error capturing error message from callRender(): %s", err.Error())
		}
		return
	}
	defer os.RemoveAll(renderOutput) // need to clean up on behalf of callRender()

	// crop image. lilypond -dcrop bashes staff-spacing ... can't use it.

	var croppedBuf bytes.Buffer
	outPath := filepath.Join(renderOutput, "score.png")
	if !cropImageFile(outPath, &croppedBuf, 0, resolution) {
		return
	}

	// send data back to caller :)
	w.Header().Set("Content-Type", "application/json")
	if err := json.NewEncoder(w).Encode(POSTresponse{Message: "okay", Image: croppedBuf.Bytes()}); err != nil {
		http.Error(w, "handleRequests(): JSON encoding error", http.StatusInternalServerError)
		log.Printf("handleRequests(): error encoding JSON for response")
		return
	}

	log.Printf("handleRequests() sent caller their cropped image (%d bytes). Success!", len(croppedBuf.Bytes()))

}

// MARK: Cropping

// crop img to box non-background (non-transparent, non-white) pixels, plus pad.
func getCroppedDimensions(img image.Image, pad int) image.Image {
	b := img.Bounds()
	minX, minY, maxX, maxY := b.Max.X, b.Max.Y, b.Min.X, b.Min.Y

	for y := b.Min.Y; y < b.Max.Y; y++ {
		for x := b.Min.X; x < b.Max.X; x++ {
			r, g, bl, a := img.At(x, y).RGBA() // 16-bit, alpha-premultiplied
			if a == 0 || (r > 0xf000 && g > 0xf000 && bl > 0xf000) {
				continue
			}
			if x < minX {
				minX = x
			}
			if x > maxX {
				maxX = x
			}
			if y < minY {
				minY = y
			}
			if y > maxY {
				maxY = y
			}
		}
	}
	if maxX < minX { // nothing found
		return img
	}

	rect := image.Rect(minX-pad, minY-pad, maxX+1+pad, maxY+1+pad).Intersect(b)
	return img.(interface {
		SubImage(image.Rectangle) image.Image
	}).SubImage(rect)
}

// append pHYs chunk to image ... (req'd for recipient to correctly size/display the image)
func encodeWithDPI(out *bytes.Buffer, data []byte, dpi float64) bool {

	ppm := uint32(dpi/0.0254 + 0.5) // pixels per meter
	// log.Printf("encodeWithDPI(): using %d ppm, %.2f dpi", ppm, dpi)

	body := []byte("pHYs")
	body = binary.BigEndian.AppendUint32(body, ppm) // X
	body = binary.BigEndian.AppendUint32(body, ppm) // Y
	body = append(body, 1)                          // unit: meter

	chunk := binary.BigEndian.AppendUint32(nil, 9) // data length
	chunk = append(chunk, body...)
	chunk = binary.BigEndian.AppendUint32(chunk, crc32.ChecksumIEEE(body))

	const afterIHDR = 8 + 25 // signature + IHDR chunk (4+4+13+4)
	final := make([]byte, 0, len(data)+len(chunk))
	final = append(final, data[:afterIHDR]...)
	final = append(final, chunk...)
	final = append(final, data[afterIHDR:]...)

	out.Reset()
	out.Write(final)

	return true
}

// read file 'in', crop (add pad pixels), write to buffer 'out', encode w/ resolution
func cropImageFile(in string, croppedBuf *bytes.Buffer, pad int, resolution int) bool {

	// open the source PNG file
	f, err := os.Open(in)
	if err != nil {
		log.Printf("cropImageFile(): error opening source file: %v", err)
		return false
	}
	defer f.Close()

	// read PNG data into image.Image
	img, err := png.Decode(f)
	if err != nil {
		log.Printf("cropImageFile(): error decoding source image: %v", err)
		return false
	}

	croppedImg := getCroppedDimensions(img, pad)
	// log.Printf("cropImageFile(): generated cropped image with size %d x %d", croppedImg.Bounds().Max.X, croppedImg.Bounds().Max.Y)

	// write cropped image to buffer
	var tempBuf bytes.Buffer
	err = png.Encode(&tempBuf, croppedImg)
	if err != nil {
		log.Printf("cropImageFile(): error during png.Encode(): %v", err)
		return false
	}

	// re-append pHYs chunk ... needed for image resolution
	if !encodeWithDPI(croppedBuf, tempBuf.Bytes(), float64(resolution)) {
		log.Printf("cropImage(): error in encodeWithDPI(): %v", err)
		return false
	}

	if len(croppedBuf.Bytes()) > maxImageSize {
		log.Printf("cropImage(): final image size is over limit. Not returning.")
		return false
	}

	return true

}

// MARK: makeCert

// makeCert writes a self-signed cert + key (PEM) valid for localhost / 127.0.0.1.
func makeCert(certPath, keyPath string) error {
	key, err := ecdsa.GenerateKey(elliptic.P256(), rand.Reader)
	if err != nil {
		return err
	}
	tmpl := &x509.Certificate{
		SerialNumber:          big.NewInt(time.Now().UnixNano()),
		Subject:               pkix.Name{CommonName: "localhost"},
		NotBefore:             time.Now().Add(-time.Hour),
		NotAfter:              time.Now().AddDate(2, 0, 0),
		KeyUsage:              x509.KeyUsageDigitalSignature | x509.KeyUsageCertSign,
		ExtKeyUsage:           []x509.ExtKeyUsage{x509.ExtKeyUsageServerAuth},
		BasicConstraintsValid: true,
		IsCA:                  true, // self-signed, so it acts as its own root in the trust store
		DNSNames:              []string{"localhost"},
		IPAddresses:           []net.IP{net.ParseIP("127.0.0.1")},
	}
	der, err := x509.CreateCertificate(rand.Reader, tmpl, tmpl, &key.PublicKey, key)
	if err != nil {
		return err
	}
	keyDer, err := x509.MarshalECPrivateKey(key)
	if err != nil {
		return err
	}
	certPem := pem.EncodeToMemory(&pem.Block{Type: "CERTIFICATE", Bytes: der})
	keyPem := pem.EncodeToMemory(&pem.Block{Type: "EC PRIVATE KEY", Bytes: keyDer})
	if err := os.WriteFile(keyPath, keyPem, 0o600); err != nil {
		return err
	}
	return os.WriteFile(certPath, certPem, 0o644)
}
