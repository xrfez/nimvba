## Exports that start and join their own workers from a single host call.
import std/[math, typedthreads]
import nimvba/exports

type
  RowJob = object
    source, dest: ptr seq[seq[float64]]
    first, stop: int

  RootJob = object
    value: float64
    error: string

proc doubleRows(job: ptr RowJob) {.thread.} =
  for row in job.first ..< job.stop:
    for col in 0 ..< job.source[][row].len:
      job.dest[][row][col] = job.source[][row][col] * 2

proc doubleTable(
    rows: seq[seq[float64]], workers: int32
): seq[seq[float64]] {.vbaExport.} =
  ## Doubles each cell using at most `workers` threads, with one slice of rows per worker.
  ## Raises ValueError if `workers` is less than one.
  if workers < 1:
    raise newException(ValueError, "workers must be positive")

  result = newSeq[seq[float64]](rows.len)
  for i, row in rows:
    result[i] = newSeq[float64](row.len)

  let count = min(int(workers), rows.len)
  var threads = newSeq[Thread[ptr RowJob]](count)
  var jobs = newSeq[RowJob](count)
  var first, started = 0
  try:
    for i in 0 ..< count:
      let stop = first + (rows.len - first) div (count - i)
      # The input stays read-only and each worker writes its own preallocated rows.
      jobs[i] = RowJob(source: addr rows, dest: addr result, first: first, stop: stop)
      createThread(threads[i], doubleRows, addr jobs[i])
      inc started
      first = stop
  finally:
    # Join the workers already started even if creating another thread fails.
    for i in 0 ..< started:
      joinThread(threads[i])

proc squareRoot(value: float64): float64 =
  if value < 0:
    raise newException(ValueError, "square root needs a non-negative number")
  result = sqrt(value)

proc computeRoot(job: ptr RootJob) {.thread.} =
  try:
    job.value = squareRoot(job.value)
  except ValueError as e:
    job.error = e.msg

proc sqrtOnThread(value: float64): float64 {.vbaExport.} =
  ## Computes a square root on a worker and raises any domain error on the caller's thread.
  var job = RootJob(value: value)
  var worker: Thread[ptr RootJob]
  createThread(worker, computeRoot, addr job)
  joinThread(worker)
  if job.error.len > 0:
    raise newException(ValueError, job.error)
  result = job.value

proc raiseInWorker() {.thread.} =
  discard squareRoot(-1.0)

proc uncaughtWorkerError() {.vbaExport.} =
  ## Demonstrates process exit when a worker lets an exception escape.
  var worker: Thread[void]
  createThread(worker, raiseInWorker)
  joinThread(worker)
