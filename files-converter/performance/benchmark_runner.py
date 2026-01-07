"""Simple benchmark harness for report generation.
Generates a synthetic payload and runs `generate_full_report` multiple times,
printing basic statistics and optionally saving a cProfile capture.
"""
import time
import statistics
from python_excel.generators.excel.engine import generate_full_report


def make_long_text(paragraphs=5, words_per_para=200):
    """Create long lorem-like text to stress wrap/merge logic."""
    w = "word"
    paras = []
    for _ in range(paragraphs):
        paras.append(" ".join([w for _ in range(words_per_para)]))
    return "\n".join(paras)


def make_sample_data():
    data = {
        'projectName': 'Benchmark Project',
        'weatherAM': 'Sunny',
        'weatherPM': 'Cloudy',
        'tempAM': 25,
        'tempPM': 28,
        'reportDate': '2026-01-07T12:00:00',
        'activityToday': make_long_text(paragraphs=12, words_per_para=80),
        'workPlanNextDay': make_long_text(paragraphs=8, words_per_para=80),
        'managementTeam': [{'description': f'Mgr {i}', 'prev': i, 'today': i} for i in range(20)],
        'workingTeam': [{'description': f'Wrk {i}', 'prev': i, 'today': i} for i in range(20)],
        'materials': [{'description': f'Mat {i}', 'unit': 'kg', 'prev': i, 'today': i} for i in range(50)],
        'machinery': [{'description': f'Mach {i}', 'unit': 'unit', 'prev': i, 'today': i} for i in range(50)],
        'reference': []
    }
    return data


def run_benchmark(iters=30, warmup=3, profile=False):
    print(f"Running benchmark: {iters} iterations (warmup={warmup})")
    data = make_sample_data()

    # Warm-up
    for i in range(warmup):
        generate_full_report(data, mode='combined')

    times = []
    for i in range(iters):
        start = time.perf_counter()
        wb = generate_full_report(data, mode='combined')
        end = time.perf_counter()
        times.append((end - start) * 1000)
        print(f"iter {i+1}/{iters}: {(end-start)*1000:.2f}ms")

    print_summary(times)

    if profile:
        import cProfile
        print("Running cProfile for one iteration (saved to profile_output.prof)")
        cProfile.runctx('generate_full_report(data, mode=\'combined\')', globals(), locals(), filename='profile_output.prof')


def print_summary(times):
    print("\nBenchmark Summary")
    print(f"count: {len(times)}")
    print(f"mean: {statistics.mean(times):.2f}ms")
    print(f"min: {min(times):.2f}ms")
    print(f"max: {max(times):.2f}ms")
    print(f"median: {statistics.median(times):.2f}ms")
    if len(times) > 1:
        print(f"stdev: {statistics.stdev(times):.2f}ms")
    else:
        print("stdev: n/a (single sample)")


if __name__ == '__main__':
    run_benchmark(iters=30, warmup=3, profile=False)
