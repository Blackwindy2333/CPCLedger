using Xunit;

// 所有测试共享静态 AppPaths 路径覆盖，禁止并行执行！
[assembly: CollectionBehavior(DisableTestParallelization = true)]
