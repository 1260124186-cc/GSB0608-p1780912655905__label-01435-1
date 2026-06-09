/**
 * 图表工具类
 * 使用 ECharts 进行图表渲染
 */

class ChartManager {
  constructor() {
    this.charts = new Map();
    this.defaultColors = [
      '#409eff', '#67c23a', '#e6a23c', '#f56c6c', '#909399',
      '#00d4ff', '#ff9f7f', '#ffdb5c', '#9fe6b8', '#67e0e3',
      '#37a2da', '#32c5e9', '#9fe6b8', '#ffdb5c', '#ff9f7f'
    ];
  }

  /**
   * 创建或获取图表实例
   * @param {string} containerId - 容器ID
   * @returns {Object} ECharts实例
   */
  getChart(containerId) {
    if (this.charts.has(containerId)) {
      const existingChart = this.charts.get(containerId);
      // 如果已存在，先销毁再重新创建，确保尺寸正确
      existingChart.dispose();
      this.charts.delete(containerId);
    }
    
    const container = document.getElementById(containerId);
    if (!container) {
      console.error(`容器不存在: ${containerId}`);
      return null;
    }
    
    // 检查容器是否有有效尺寸
    const rect = container.getBoundingClientRect();
    if (rect.width === 0 || rect.height === 0) {
      console.warn(`容器 ${containerId} 尺寸为0，可能不可见`);
      // 强制设置最小尺寸，确保图表能渲染
      if (rect.width === 0) {
        container.style.minWidth = '300px';
      }
      if (rect.height === 0) {
        container.style.minHeight = '350px';
      }
    }
    
    const chart = echarts.init(container, null, {
      renderer: 'canvas',
      useDirtyRect: false
    });
    this.charts.set(containerId, chart);
    
    // 监听窗口大小变化（防止重复绑定）
    if (!this._resizeBindings) {
      this._resizeBindings = new Set();
    }
    if (!this._resizeBindings.has(containerId)) {
      this._resizeBindings.add(containerId);
      window.addEventListener('resize', () => {
        if (this.charts.has(containerId)) {
          this.charts.get(containerId).resize();
        }
      });
    }
    
    return chart;
  }

  /**
   * 创建柱状图
   * @param {string} containerId - 容器ID
   * @param {Object} options - 配置选项
   */
  createBarChart(containerId, options) {
    const {
      title = '',
      xAxisData = [],
      seriesData = [],
      seriesName = '数量',
      showLabel = true,
      horizontal = false,
      showPercentage = false
    } = options;
    
    const chart = this.getChart(containerId);
    if (!chart) return;
    
    // 计算总和用于百分比
    const total = seriesData.reduce((a, b) => a + b, 0);
    
    const chartOption = {
      title: {
        text: title,
        left: 'center',
        textStyle: {
          fontSize: 16,
          fontWeight: 600,
          color: '#303133'
        }
      },
      tooltip: {
        trigger: 'axis',
        axisPointer: {
          type: 'shadow'
        },
        formatter: (params) => {
          const item = params[0];
          let result = `${item.name}<br/>`;
          result += `${item.seriesName}: ${this.formatNumber(item.value)}`;
          if (showPercentage && total > 0) {
            result += ` (${((item.value / total) * 100).toFixed(2)}%)`;
          }
          return result;
        }
      },
      grid: {
        left: '3%',
        right: '4%',
        bottom: '3%',
        top: title ? 60 : 30,
        containLabel: true
      },
      xAxis: horizontal ? {
        type: 'value',
        axisLabel: {
          formatter: (value) => this.formatNumber(value, true)
        }
      } : {
        type: 'category',
        data: xAxisData,
        axisLabel: {
          interval: 0,
          rotate: xAxisData.length > 6 ? 30 : 0,
          color: '#606266'
        },
        axisTick: {
          alignWithLabel: true
        }
      },
      yAxis: horizontal ? {
        type: 'category',
        data: xAxisData,
        axisLabel: {
          color: '#606266'
        }
      } : {
        type: 'value',
        axisLabel: {
          formatter: (value) => this.formatNumber(value, true),
          color: '#606266'
        }
      },
      series: [{
        name: seriesName,
        type: 'bar',
        data: seriesData,
        barWidth: '50%',
        itemStyle: {
          color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [
            { offset: 0, color: '#409eff' },
            { offset: 1, color: '#79bbff' }
          ]),
          borderRadius: [4, 4, 0, 0]
        },
        emphasis: {
          itemStyle: {
            color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [
              { offset: 0, color: '#337ecc' },
              { offset: 1, color: '#409eff' }
            ])
          }
        },
        label: showLabel ? {
          show: true,
          position: horizontal ? 'right' : 'top',
          formatter: (params) => this.formatNumber(params.value, true),
          color: '#606266',
          fontSize: 11
        } : { show: false }
      }]
    };
    
    chart.setOption(chartOption, true);
    
    // 立即调整大小确保正确渲染
    setTimeout(() => {
      chart.resize();
    }, 0);
    return chart;
  }

  /**
   * 创建饼图
   * @param {string} containerId - 容器ID
   * @param {Object} options - 配置选项
   */
  createPieChart(containerId, options) {
    const {
      title = '',
      data = [],
      showLegend = true,
      roseType = false,
      radius = ['40%', '70%']
    } = options;
    
    const chart = this.getChart(containerId);
    if (!chart) return;
    
    const chartOption = {
      title: {
        text: title,
        left: 'center',
        textStyle: {
          fontSize: 16,
          fontWeight: 600,
          color: '#303133'
        }
      },
      tooltip: {
        trigger: 'item',
        formatter: (params) => {
          return `${params.name}<br/>
            ${this.formatNumber(params.value)} (${params.percent}%)`;
        }
      },
      legend: showLegend ? {
        type: 'scroll',
        orient: 'horizontal',
        bottom: 10,
        left: 'center',
        textStyle: {
          color: '#606266'
        }
      } : { show: false },
      color: this.defaultColors,
      series: [{
        name: title,
        type: 'pie',
        radius: radius,
        center: ['50%', showLegend ? '45%' : '50%'],
        avoidLabelOverlap: true,
        roseType: roseType ? 'radius' : false,
        itemStyle: {
          borderRadius: 6,
          borderColor: '#fff',
          borderWidth: 2
        },
        label: {
          show: true,
          formatter: '{b}: {d}%',
          color: '#606266'
        },
        emphasis: {
          label: {
            show: true,
            fontSize: 14,
            fontWeight: 'bold'
          },
          itemStyle: {
            shadowBlur: 10,
            shadowOffsetX: 0,
            shadowColor: 'rgba(0, 0, 0, 0.3)'
          }
        },
        data: data.map(item => ({
          name: item.name,
          value: item.value
        }))
      }]
    };
    
    chart.setOption(chartOption, true);
    
    // 立即调整大小确保正确渲染
    setTimeout(() => {
      chart.resize();
    }, 0);
    
    return chart;
  }

  /**
   * 创建双图表（柱状图+饼图）
   * @param {string} barContainerId - 柱状图容器ID
   * @param {string} pieContainerId - 饼图容器ID
   * @param {Object} options - 配置选项
   */
  createDualCharts(barContainerId, pieContainerId, options) {
    const {
      title = '',
      labels = [],
      values = [],
      seriesName = '数值'
    } = options;
    
    // 创建柱状图
    this.createBarChart(barContainerId, {
      title: `${title} - 柱状图`,
      xAxisData: labels,
      seriesData: values,
      seriesName: seriesName,
      showPercentage: true
    });
    
    // 创建饼图
    const pieData = labels.map((label, index) => ({
      name: label,
      value: values[index]
    }));
    
    this.createPieChart(pieContainerId, {
      title: `${title} - 占比图`,
      data: pieData
    });
  }

  /**
   * 创建多系列柱状图
   * @param {string} containerId - 容器ID
   * @param {Object} options - 配置选项
   */
  createMultiBarChart(containerId, options) {
    const {
      title = '',
      xAxisData = [],
      series = [],
      showLegend = true
    } = options;
    
    const chart = this.getChart(containerId);
    if (!chart) return;
    
    const chartOption = {
      title: {
        text: title,
        left: 'center',
        textStyle: {
          fontSize: 16,
          fontWeight: 600,
          color: '#303133'
        }
      },
      tooltip: {
        trigger: 'axis',
        axisPointer: {
          type: 'shadow'
        }
      },
      legend: showLegend ? {
        top: 30,
        textStyle: {
          color: '#606266'
        }
      } : { show: false },
      grid: {
        left: '3%',
        right: '4%',
        bottom: '3%',
        top: showLegend ? 80 : 50,
        containLabel: true
      },
      xAxis: {
        type: 'category',
        data: xAxisData,
        axisLabel: {
          interval: 0,
          rotate: xAxisData.length > 6 ? 30 : 0,
          color: '#606266'
        }
      },
      yAxis: {
        type: 'value',
        axisLabel: {
          formatter: (value) => this.formatNumber(value, true),
          color: '#606266'
        }
      },
      color: this.defaultColors,
      series: series.map((s, index) => ({
        name: s.name,
        type: 'bar',
        data: s.data,
        barGap: '10%',
        itemStyle: {
          borderRadius: [4, 4, 0, 0]
        }
      }))
    };
    
    chart.setOption(chartOption, true);
    
    // 立即调整大小确保正确渲染
    setTimeout(() => {
      chart.resize();
    }, 0);
    
    return chart;
  }

  /**
   * 创建折线图
   * @param {string} containerId - 容器ID
   * @param {Object} options - 配置选项
   */
  createLineChart(containerId, options) {
    const {
      title = '',
      xAxisData = [],
      seriesData = [],
      seriesName = '数值',
      smooth = true,
      areaStyle = false
    } = options;
    
    const chart = this.getChart(containerId);
    if (!chart) return;
    
    const chartOption = {
      title: {
        text: title,
        left: 'center',
        textStyle: {
          fontSize: 16,
          fontWeight: 600,
          color: '#303133'
        }
      },
      tooltip: {
        trigger: 'axis'
      },
      grid: {
        left: '3%',
        right: '4%',
        bottom: '3%',
        top: title ? 60 : 30,
        containLabel: true
      },
      xAxis: {
        type: 'category',
        data: xAxisData,
        boundaryGap: false,
        axisLabel: {
          color: '#606266'
        }
      },
      yAxis: {
        type: 'value',
        axisLabel: {
          formatter: (value) => this.formatNumber(value, true),
          color: '#606266'
        }
      },
      series: [{
        name: seriesName,
        type: 'line',
        data: seriesData,
        smooth: smooth,
        lineStyle: {
          width: 3,
          color: '#409eff'
        },
        itemStyle: {
          color: '#409eff'
        },
        areaStyle: areaStyle ? {
          color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [
            { offset: 0, color: 'rgba(64, 158, 255, 0.5)' },
            { offset: 1, color: 'rgba(64, 158, 255, 0.1)' }
          ])
        } : null
      }]
    };
    
    chart.setOption(chartOption, true);
    
    // 立即调整大小确保正确渲染
    setTimeout(() => {
      chart.resize();
    }, 0);
    
    return chart;
  }

  /**
   * 格式化数字
   * @param {number} num - 数字
   * @param {boolean} short - 是否使用简短格式
   * @returns {string}
   */
  formatNumber(num, short = false) {
    if (num === null || num === undefined) return '0';
    
    if (short && num >= 10000) {
      if (num >= 100000000) {
        return (num / 100000000).toFixed(2) + '亿';
      }
      if (num >= 10000) {
        return (num / 10000).toFixed(2) + '万';
      }
    }
    
    return num.toLocaleString('zh-CN', {
      minimumFractionDigits: 0,
      maximumFractionDigits: 2
    });
  }

  /**
   * 刷新所有图表
   */
  resizeAll() {
    for (const [containerId, chart] of this.charts.entries()) {
      try {
        // 检查图表实例是否有效
        if (chart && typeof chart.resize === 'function') {
          // 获取容器元素
          const container = document.getElementById(containerId);
          if (container) {
            const rect = container.getBoundingClientRect();
            // 只有容器有有效尺寸时才调整
            if (rect.width > 0 && rect.height > 0) {
              chart.resize();
            } else {
              console.warn(`图表容器 ${containerId} 尺寸无效，跳过 resize`);
            }
          }
        }
      } catch (e) {
        console.error(`调整图表 ${containerId} 大小失败:`, e);
      }
    }
  }

  /**
   * 销毁图表
   * @param {string} containerId - 容器ID
   */
  dispose(containerId) {
    if (this.charts.has(containerId)) {
      this.charts.get(containerId).dispose();
      this.charts.delete(containerId);
    }
  }

  /**
   * 销毁所有图表
   */
  disposeAll() {
    for (const chart of this.charts.values()) {
      chart.dispose();
    }
    this.charts.clear();
  }

  /**
   * 获取图表图片
   * @param {string} containerId - 容器ID
   * @returns {string} Base64图片数据
   */
  getChartImage(containerId) {
    const chart = this.charts.get(containerId);
    if (!chart) return null;
    return chart.getDataURL({
      type: 'png',
      pixelRatio: 2,
      backgroundColor: '#fff'
    });
  }
}

// 创建全局实例
window.chartManager = new ChartManager();
