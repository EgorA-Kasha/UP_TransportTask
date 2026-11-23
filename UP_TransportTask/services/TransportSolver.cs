using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace UP_TransportTask.services
{
    public static class TransportSolver
    {
        public static double[,] NorthWestCorner(double[] supply, double[] demand)
        {
            int m = supply.Length, n = demand.Length;
            double[,] result = new double[m, n];
            double[] s = (double[])supply.Clone();
            double[] d = (double[])demand.Clone();
            int i = 0, j = 0;
            while (i < m && j < n)
            {
                double alloc = Math.Min(s[i], d[j]);
                result[i, j] = alloc;
                s[i] -= alloc;
                d[j] -= alloc;
                bool sZero = Math.Abs(s[i]) < 1e-9;
                bool dZero = Math.Abs(d[j]) < 1e-9;
                if (sZero && dZero) { i++; j++; }
                else if (sZero) i++;
                else j++;
            }
            return result;
        }

        public static double[,] MinElement(double[] supply, double[] demand, double[,] cost)
        {
            int m = supply.Length, n = demand.Length;
            double[,] result = new double[m, n];
            double[] s = (double[])supply.Clone();
            double[] d = (double[])demand.Clone();

            while (true)
            {
                double minCost = double.MaxValue;
                int mi = -1, mj = -1;
                for (int i = 0; i < m; i++)
                {
                    for (int j = 0; j < n; j++)
                    {
                        if (s[i] > 1e-9 && d[j] > 1e-9 && cost[i, j] < minCost)
                        {
                            minCost = cost[i, j];
                            mi = i;
                            mj = j;
                        }
                    }
                }
                if (mi < 0) break;
                double alloc = Math.Min(s[mi], d[mj]);
                result[mi, mj] = alloc;
                s[mi] -= alloc;
                d[mj] -= alloc;
            }
            return result;
        }
    }
}
