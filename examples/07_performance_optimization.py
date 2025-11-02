#!/usr/bin/env python3
"""
Symphra Excel 库 - 性能优化示例
演示如何优化Excel处理性能
"""

from src.symphra_excel import (
    Workbook,
    MemoryOptimizedWorkbook,
    LargeDataProcessor,
    PerformanceOptimizer,
    BatchProcessor,
    StreamingProcessor,
)
import time
import random
import string


def generate_test_data(rows, cols=5):
    """生成测试数据"""
    data = []
    for i in range(rows):
        row = []
        for j in range(cols):
            if j == 0:  # ID列
                row.append(i + 1)
            elif j == 1:  # 名称列
                row.append(f"Product_{i + 1:06d}")
            elif j == 2:  # 随机字符串
                row.append("".join(random.choices(string.ascii_letters, k=10)))
            elif j == 3:  # 价格
                row.append(round(random.uniform(10, 1000), 2))
            else:  # 数量
                row.append(random.randint(1, 100))
        data.append(row)
    return data


def performance_comparison_basic():
    """基本性能对比"""
    print("执行基本性能对比...")

    test_sizes = [100, 500, 1000, 2000]

    for size in test_sizes:
        print(f"\n测试数据量: {size} 行")

        # 生成测试数据
        test_data = generate_test_data(size)

        # 普通工作簿测试
        start_time = time.time()
        workbook = Workbook()
        sheet = workbook.create_worksheet("普通数据")

        for i, row_data in enumerate(test_data, 1):
            for j, value in enumerate(row_data, 1):
                sheet.set_cell_value(f"{chr(64 + j)}{i}", value)

        normal_time = time.time() - start_time

        # 批量操作测试
        start_time = time.time()
        batch_workbook = Workbook()
        batch_sheet = batch_workbook.create_worksheet("批量数据")

        # 批量设置数据
        batch_sheet.set_range_values("A1", test_data)

        batch_time = time.time() - start_time

        # 内存优化工作簿测试
        start_time = time.time()

        def data_generator():
            for row in test_data:
                yield row

        memory_workbook = MemoryOptimizedWorkbook()
        memory_workbook.create_sheet_with_streaming(
            "内存优化数据", data_generator(), batch_size=100
        )

        memory_time = time.time() - start_time

        print(f"  普通操作: {normal_time:.3f} 秒")
        print(f"  批量操作: {batch_time:.3f} 秒")
        print(f"  内存优化: {memory_time:.3f} 秒")

        # 计算性能提升
        if normal_time > 0:
            batch_improvement = ((normal_time - batch_time) / normal_time) * 100
            memory_improvement = ((normal_time - memory_time) / normal_time) * 100
            print(f"  批量操作性能提升: {batch_improvement:.1f}%")
            print(f"  内存优化性能提升: {memory_improvement:.1f}%")


def batch_processing_optimization():
    """批量处理优化"""
    print("\n\n批量处理优化演示...")

    # 创建批量处理器
    batch_processor = BatchProcessor()

    # 生成大数据集
    large_data = generate_test_data(5000, 10)

    # 分批处理
    start_time = time.time()

    def process_batch(batch_data):
        """处理一批数据"""
        workbook = Workbook()
        sheet = workbook.create_worksheet("批量数据")

        # 批量设置数据
        sheet.set_range_values("A1", batch_data)

        return workbook

    # 分批处理数据
    batch_size = 500
    results = batch_processor.process_in_batches(
        data=large_data, batch_size=batch_size, process_function=process_batch
    )

    batch_time = time.time() - start_time

    print("批量处理完成:")
    print(f"  - 总数据量: {len(large_data)} 行")
    print(f"  - 批次数: {len(results)}")
    print(f"  - 每批大小: {batch_size}")
    print(f"  - 处理时间: {batch_time:.3f} 秒")
    print(f"  - 处理速度: {len(large_data) / batch_time:.0f} 行/秒")


def streaming_processing_demo():
    """流式处理演示"""
    print("\n\n流式处理演示...")

    # 创建流式处理器
    streaming_processor = StreamingProcessor()

    # 生成流式数据
    def data_stream():
        """数据生成器"""
        for i in range(10000):
            yield [
                i + 1,
                f"Product_{i + 1:06d}",
                f"Category_{(i % 50) + 1}",
                round(random.uniform(10, 1000), 2),
                random.randint(1, 100),
                f"Description for product {i + 1}",
                f"2025-01-{(i % 30) + 1:02d}",
            ]

    # 流式处理
    start_time = time.time()

    result = streaming_processor.process_streaming_data(
        data_iterator=data_stream(),
        output_path="流式处理结果.xlsx",
        batch_size=1000,
        enable_compression=True,
    )

    processing_time = time.time() - start_time

    print("流式处理完成:")
    print(f"  - 总处理行数: {result['total_rows']:,}")
    print(f"  - 处理时间: {processing_time:.3f} 秒")
    print(f"  - 内存峰值: {result['peak_memory']:.2f} MB")
    print(f"  - 输出文件大小: {result['file_size']:.2f} MB")
    print(f"  - 处理速度: {result['total_rows'] / processing_time:.0f} 行/秒")


def memory_optimization_demo():
    """内存优化演示"""
    print("\n\n内存优化演示...")

    # 创建内存优化器
    optimizer = PerformanceOptimizer()

    # 测试不同内存策略
    strategies = ["normal", "streaming", "batch_processing"]

    for strategy in strategies:
        print(f"\n测试策略: {strategy}")

        start_time = time.time()
        memory_usage = optimizer.measure_memory_usage(data_size=2000, strategy=strategy)
        processing_time = time.time() - start_time

        print(f"  - 内存使用: {memory_usage['peak_memory']:.2f} MB")
        print(f"  - 处理时间: {processing_time:.3f} 秒")
        print(f"  - 内存效率: {memory_usage['efficiency']:.2f}")


def large_dataset_handling():
    """大数据集处理"""
    print("\n\n大数据集处理演示...")

    # 创建大数据处理器
    large_data_processor = LargeDataProcessor()

    # 生成大数据集
    def large_data_generator():
        """生成大数据集"""
        for i in range(50000):
            yield {
                "ID": i + 1,
                "Name": f"Product_{i + 1:06d}",
                "Category": f"Category_{(i % 100) + 1}",
                "Price": round(random.uniform(1, 10000), 2),
                "Stock": random.randint(0, 1000),
                "Description": f"Description for product {i + 1}",
                "Created_Date": f"2025-01-{(i % 365) + 1:03d}",
                "Status": "Active" if i % 10 != 0 else "Inactive",
            }

    # 处理大数据集
    start_time = time.time()

    result = large_data_processor.export_large_dataset(
        data_iterator=large_data_generator(),
        output_path="大数据集结果.xlsx",
        batch_size=5000,
        memory_strategy="streaming",
        enable_compression=True,
        max_file_size=100 * 1024 * 1024,  # 100MB
    )

    processing_time = time.time() - start_time

    print("大数据集处理完成:")
    print(f"  - 总数据量: {result['total_rows']:,} 行")
    print(f"  - 处理时间: {processing_time:.3f} 秒")
    print(f"  - 内存峰值: {result['peak_memory']:.2f} MB")
    print(f"  - 文件大小: {result['file_size']:.2f} MB")
    print(f"  - 处理速度: {result['total_rows'] / processing_time:.0f} 行/秒")


def parallel_processing_demo():
    """并行处理演示"""
    print("\n\n并行处理演示...")

    # 创建性能优化器
    optimizer = PerformanceOptimizer()

    # 生成测试数据
    test_data = generate_test_data(10000, 8)

    # 串行处理
    start_time = time.time()

    serial_result = optimizer.process_data_serial(
        data=test_data,
        process_function=lambda x: [
            item * 2 if isinstance(item, (int, float)) else item for item in x
        ],
    )

    serial_time = time.time() - start_time

    # 并行处理
    start_time = time.time()

    parallel_result = optimizer.process_data_parallel(
        data=test_data,
        process_function=lambda x: [
            item * 2 if isinstance(item, (int, float)) else item for item in x
        ],
        num_workers=4,
    )

    parallel_time = time.time() - start_time

    print("并行处理对比:")
    print(f"  - 串行处理时间: {serial_time:.3f} 秒")
    print(f"  - 并行处理时间: {parallel_time:.3f} 秒")
    print(f"  - 性能提升: {((serial_time - parallel_time) / serial_time) * 100:.1f}%")
    print(
        f"  - 数据验证: {'通过' if len(serial_result) == len(parallel_result) else '失败'}"
    )


def caching_optimization():
    """缓存优化演示"""
    print("\n\n缓存优化演示...")

    # 创建性能优化器
    optimizer = PerformanceOptimizer()

    # 测试数据
    test_data = generate_test_data(1000, 6)

    # 无缓存处理
    start_time = time.time()

    optimizer.process_with_cache(data=test_data, cache_enabled=False)

    no_cache_time = time.time() - start_time

    # 启用缓存处理
    start_time = time.time()

    optimizer.process_with_cache(data=test_data, cache_enabled=True, cache_size=100)

    cache_time = time.time() - start_time

    # 重复处理（利用缓存）
    start_time = time.time()

    optimizer.process_with_cache(data=test_data, cache_enabled=True, cache_size=100)

    cached_time = time.time() - start_time

    print("缓存优化结果:")
    print(f"  - 无缓存处理时间: {no_cache_time:.3f} 秒")
    print(f"  - 启用缓存处理时间: {cache_time:.3f} 秒")
    print(f"  - 缓存命中处理时间: {cached_time:.3f} 秒")
    print(
        f"  - 缓存效率提升: {((no_cache_time - cached_time) / no_cache_time) * 100:.1f}%"
    )


def comprehensive_performance_test():
    """综合性能测试"""
    print("\n\n综合性能测试...")

    # 创建性能优化器
    optimizer = PerformanceOptimizer()

    # 测试配置
    test_configs = [
        {"rows": 1000, "cols": 5, "description": "小规模数据"},
        {"rows": 5000, "cols": 8, "description": "中等规模数据"},
        {"rows": 10000, "cols": 10, "description": "大规模数据"},
    ]

    for config in test_configs:
        print(f"\n{config['description']} ({config['rows']}行 x {config['cols']}列)")

        # 生成测试数据
        test_data = generate_test_data(config["rows"], config["cols"])

        # 运行综合性能测试
        results = optimizer.run_performance_test(
            data=test_data, test_name=config["description"]
        )

        print(f"  - 处理时间: {results['processing_time']:.3f} 秒")
        print(f"  - 内存使用: {results['memory_usage']:.2f} MB")
        print(f"  - 处理速度: {results['processing_speed']:.0f} 行/秒")
        print(f"  - 内存效率: {results['memory_efficiency']:.2f}")
        print(f"  - 综合评分: {results['overall_score']:.2f}")


if __name__ == "__main__":
    print("开始执行性能优化示例...")

    performance_comparison_basic()
    batch_processing_optimization()
    streaming_processing_demo()
    memory_optimization_demo()
    large_dataset_handling()
    parallel_processing_demo()
    caching_optimization()
    comprehensive_performance_test()

    print("\n所有性能优化示例执行完成！")
