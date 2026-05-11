import { describe, it, expect } from 'vitest';
import { addChart } from '../../src/slides/edit/SlideOperations';
import type { ParsedSlide, ChartShape } from '../../src/slides/types';
import type { StaticChartType } from '../../src/shared/chart/types';

function blankSlide(): ParsedSlide {
  return {
    background: { type: null, color: '#ffffff', gradient: null, image: null },
    shapes: [],
    layoutPath: '',
    textStyles: null,
    masterPath: '',
    slideSize: { cx: 9144000, cy: 5143500, ratio: 9144000 / 5143500, invRatio: 5143500 / 9144000 },
    sourceSlidePath: null,
    sourceSlideRelsPath: null,
  };
}

describe('addChart()', () => {
  it('adds a chart shape with userChart payload', () => {
    const slide = blankSlide();
    const idx = addChart(slide);

    expect(idx).toBe(0);
    expect(slide.shapes).toHaveLength(1);

    const chart = slide.shapes[0] as ChartShape;
    expect(chart.type).toBe('chart');
    expect(chart.userChart).toBeTruthy();
    expect(chart.userChart?.type).toBe('col');
    expect(chart.userChart?.categories).toEqual(['Q1', 'Q2', 'Q3', 'Q4']);
    expect(chart.chartData).toBeNull();
    expect(chart.chartRelId).toBeNull();
    expect(chart.chartTarget).toBeNull();
  });

  it('returns the correct index when appending to existing shapes', () => {
    const slide = blankSlide();
    addChart(slide, 'line');
    const idx = addChart(slide, 'pie');

    expect(idx).toBe(1);
    expect(slide.shapes).toHaveLength(2);
    expect((slide.shapes[0] as ChartShape).userChart?.type).toBe('line');
    expect((slide.shapes[1] as ChartShape).userChart?.type).toBe('pie');
  });

  it('supports each static chart type', () => {
    const slide = blankSlide();
    const types: StaticChartType[] = ['col', 'bar', 'line', 'area', 'pie', 'doughnut'];

    for (const t of types) addChart(slide, t);

    const added = slide.shapes as ChartShape[];
    expect(added.map(s => s.userChart?.type)).toEqual(types);
  });
});
