import { DocumentElement } from './DocumentElement';
import { ElementType, IStyleProperties } from '../interfaces';
import type { ChartData } from '../../spreadsheet/types';
import type { StaticUserChart } from '@/shared/chart/types';

export class ChartElement extends DocumentElement {
  /** For DOCX-imported charts (read from file). */
  public readonly chartData: ChartData | null;
  /** For user-created static charts inserted via the toolbar. */
  public userChart: StaticUserChart | null;
  /** Absolute rotation in degrees (0-359). */
  public readonly rotation: number;

  constructor(
    chartData: ChartData | null,
    style: IStyleProperties = {},
    userChart: StaticUserChart | null = null,
    rotation: number = 0,
  ) {
    super(ElementType.Chart, [], style);
    this.chartData = chartData;
    this.userChart = userChart;
    this.rotation = rotation;
  }
}
