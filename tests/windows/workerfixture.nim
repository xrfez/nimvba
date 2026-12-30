## Start and join worker threads inside a single call.
import std/typedthreads
import nimvba

type RowJob = object
  source, dest: ptr seq[seq[float64]]
  first, stop: int
  failed: bool
  error: string

template reportTo(job, body: untyped) =
  ## Runs a worker's `body` and writes whatever it raises into `job`.
  try:
    body
  except Exception as e:
    # The last net, for bugs: an exception that leaves a worker, a Defect too, ends Office
    # with the workbook unsaved.
    job.failed = true
    job.error = e.msg

proc doubleRows(job: ptr RowJob) {.thread.} =
  reportTo job:
    for row in job.first ..< job.stop:
      for col in 0 ..< job.source[][row].len:
        job.dest[][row][col] = job.source[][row][col] * 2

proc doubleTable(
    rows: seq[seq[float64]], workers: int32
): seq[seq[float64]] {.vbaExport.} =
  ## Doubles each cell using at most `workers` threads, with one slice of rows per worker.
  ## Raises ValueError if `workers` is less than one or a worker reports an error.
  if workers < 1:
    raise newException(ValueError, "workers must be positive")

  result = newSeq[seq[float64]](rows.len)
  for i in 0 ..< rows.len:
    result[i] = newSeq[float64](rows[i].len)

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
  for job in jobs:
    if job.failed:
      raise newException(ValueError, job.error)

import std/math

type RootJob = object
  value: float64
  failed: bool
  error: string

proc computeRoot(job: ptr RootJob) {.thread.} =
  reportTo job:
    if job.value < 0:
      job.failed = true
      job.error = "square root needs a non-negative number"
    else:
      job.value = sqrt(job.value)

proc sqrtOnThread(value: float64): float64 {.vbaExport.} =
  ## Computes a square root on a worker and raises the error it reports on the caller's thread.
  var job = RootJob(value: value)
  var worker: Thread[ptr RootJob]
  createThread(worker, computeRoot, addr job)
  joinThread(worker)
  if job.failed:
    raise newException(ValueError, job.error)
  result = job.value

proc raiseInWorker() {.thread.} =
  raise newException(ValueError, "no worker caught this")

proc uncaughtWorkerError() {.vbaExport.} =
  ## Demonstrates process exit when a worker lets an exception escape.
  var worker: Thread[void]
  createThread(worker, raiseInWorker)
  joinThread(worker)
