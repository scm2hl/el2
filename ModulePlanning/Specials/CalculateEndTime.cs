using El2Core.Models;
using El2Core.Services;
using El2Core.Utils;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Logging;
using Prism.Ioc;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Globalization;
using System.Linq;

namespace ModulePlanning.Specials
{
    public interface IShiftPlan
    { }
    public class ShiftPlanService : IShiftPlan
    {
        private ImmutableArray<bool[]> weekPlan;
        private Dictionary<int, ImmutableArray<bool[]>> weekPlans = [];
        IContainerProvider container;
        private readonly int rid;
        private HolidayLogic holidayLogic;
        private List<Stopage> stoppages;
        private bool repeat;
        private Dictionary<int, ShiftPlan> ShiftPlans = [];
        private int kw;
        private ILogger logger;

        public ShiftPlanService(int rid, IContainerProvider container)
            : this(rid, container, null, null, false)
        {
        }

        public ShiftPlanService(int rid, IContainerProvider container, ShiftCalendar? shiftCalendar, List<Stopage> stoppages)
            : this(rid, container, shiftCalendar, stoppages, true)
        {
        }

        private ShiftPlanService(int rid, IContainerProvider container, ShiftCalendar? shiftCalendar,
            List<Stopage>? stoppages, bool usePreloadedData)
        {
            this.rid = rid;
            this.container = container;
            var factory = container.Resolve<ILoggerFactory>();
            logger = factory.CreateLogger<ShiftPlanService>();

            if (usePreloadedData)
            {
                this.stoppages = stoppages!;
                LoadShiftCalendar(shiftCalendar);
            }
            else
            {
                ReloadStoppage();
                ReloadShiftCalendar();
            }

            holidayLogic = container.Resolve<HolidayLogic>();
        }
        /// <summary>
        /// Get a manipulated week plan based on the original week plan and the start date and time, considering stoppages.
        /// </summary>
        /// <param name="weekplan"></param>
        /// <param name="start"></param>
        /// <returns></returns>
        private bool[] GetManipulateMask(bool[] weekplan, DateTime start)
        {
            var stopes = stoppages.Where(x => start < x.Endtime && (start.Date <= x.Endtime.Date && start.Date >= x.Starttime.Date));
            var ret = weekplan.ToArray();
            foreach (var stop in stopes)
            {
                int begin =0, end =0;

                begin = (stop.Starttime >= start) ? Convert.ToInt32(stop.Starttime.TimeOfDay.TotalMinutes) : 0;
                end = (stop.Endtime.Date == start.Date) ? Convert.ToInt32(stop.Endtime.TimeOfDay.TotalMinutes) : 1440;
                ret.AsSpan(begin, end - begin).Fill(false);           
            }
            
            return ret;
        }
        /// <summary>
        /// Get the end date and time based on the process length and start date and time, considering the shift plan and holidays.
        /// </summary>
        /// <param name="processLength">The length of the process in minutes.</param>
        /// <param name="start">The start date and time of the process.</param>
        /// <returns>The calculated end date and time.</returns>
        public DateTime GetEndDateTime(double processLength, DateTime start)
        {
            bool overday = false;
            if (start.Year > DateTime.Now.AddYears(2).Year) return start;
            var kw = CultureInfo.CurrentCulture.Calendar.GetWeekOfYear(start, CalendarWeekRule.FirstFourDayWeek, DayOfWeek.Monday);
            var str = string.Concat(start.Year.ToString(), kw.ToString("D2"));
                   
            int key = int.Parse(str);
            if (repeat)
            {
                var count = weekPlans.Count;
                var diff = key - weekPlans.Keys.First();
                var mod = diff % count;
                key = weekPlans.Keys.ElementAt(mod);
                weekPlan = weekPlans[key];
            }
            else if (weekPlans.TryGetValue(key, out weekPlan) == false) {start = start.AddDays(1); overday = true; }

 
            bool[] tmpWeekPlan;
            int resultMinute = 0;
            if (!overday)
            {
                TimeSpan time = start.TimeOfDay;
                var condition = ShiftPlans[key].NightshiftRule;

                if (string.IsNullOrWhiteSpace(condition))
                {
                    while (holidayLogic.IsHolyday(start)) { start = start.AddDays(1); } //move the start to => tomorrow is not holiday
                    int startDay = (int)start.DayOfWeek;
                    tmpWeekPlan = [.. weekPlan[startDay]];
                }
                else if (start.Year <= DateTime.Now.AddYears(2).Year)
                {
                    CodeSolver codeSolver = new CodeSolver();
                    var r = codeSolver.ManipulateWorkPlan(start, condition);

                    int startDay = (int)start.DayOfWeek;
                    tmpWeekPlan = [.. weekPlan[startDay]];
                    if (r != null)
                    {
                        tmpWeekPlan.AsSpan(r.Value.Item1, r.Value.Item2 - r.Value.Item1).Fill(false);
                    }
                    else if (holidayLogic.IsHolyday(start))
                    {
                        tmpWeekPlan.AsSpan(0, 1440).Fill(false);
                    }
                }
                else return start;

                tmpWeekPlan = GetManipulateMask(tmpWeekPlan, start);

                for (int j = (int)time.TotalMinutes; j < tmpWeekPlan.Length; j++)
                {
                    if (tmpWeekPlan[j]) --processLength;
                    if (processLength <= 0) { resultMinute = j; break; }
                }

                overday = false;
            }
            start = start.Date;

            if (processLength > 0)
            {
                start = GetEndDateTime(processLength, start.AddDays(1));
            }
            else
            {
                start = start.AddMinutes(resultMinute);
            }
            
            return start;
        }
        public void ReloadStoppage()
        {
            using var db = container.Resolve<DB_COS_LIEFERLISTE_SQLContext>();
            stoppages = db.Stopages.AsNoTracking().Where(x => x.Rid == rid).ToList();
        }
        /// <summary>
        /// Reloads the shift calendar from database for the specified resource ID (rid) from the database and updates the weekPlans dictionary with the corresponding shift plans.
        /// Every day have a boolean array of 1440 minutes, where true indicates that the resource is available for work and false indicates that the resource is not available for work.
        /// </summary>
        public void ReloadShiftCalendar()
        {
            using var db = container.Resolve<DB_COS_LIEFERLISTE_SQLContext>();
            var scal = db.ShiftCalendars
                .Include(x => x.ShiftCalendarShiftPlans)
                .ThenInclude(x => x.Plan)
                .SingleOrDefault(x => x.Ressources.Any(x => x.RessourceId == rid));

            LoadShiftCalendar(scal);
        }

        private void LoadShiftCalendar(ShiftCalendar? scal)
        {
            if (scal != null)
            {              
                repeat = scal.Repeat;
                weekPlans.Clear();
                ShiftPlans.Clear();
                foreach (var s in scal.ShiftCalendarShiftPlans.OrderBy(x => x.YearKw))
                {                   
                    List<bool[]> days = new List<bool[]>();
                    Byte[] bytes;
                    bool[] sbools = new bool[1440];
                    bytes = s.Plan.Sun;
                    BitArray bitArray = new BitArray(bytes);
                    bitArray.CopyTo(sbools, 0);
                    days.Add(sbools);

                    bytes = s.Plan.Mon;
                    bitArray = new BitArray(bytes);
                    bool[] mbools = new bool[1440];
                    bitArray.CopyTo(mbools, 0);
                    days.Add(mbools);

                    bytes = s.Plan.Tue;
                    bitArray = new BitArray(bytes);
                    bool[] tubools = new bool[1440];
                    bitArray.CopyTo(tubools, 0);
                    days.Add(tubools);

                    bytes = s.Plan.Wed;
                    bitArray = new BitArray(bytes);
                    bool[] wbools = new bool[1440];
                    bitArray.CopyTo(wbools, 0);
                    days.Add(wbools);

                    bytes = s.Plan.Thu;
                    bitArray = new BitArray(bytes);
                    bool[] thbools = new bool[1440];
                    bitArray.CopyTo(thbools, 0);
                    days.Add(thbools);

                    bytes = s.Plan.Fre;
                    bitArray = new BitArray(bytes);
                    bool[] fbools = new bool[1440];
                    bitArray.CopyTo(fbools, 0);
                    days.Add(fbools);

                    bytes = s.Plan.Sat;
                    bitArray = new BitArray(bytes);
                    bool[] sabools = new bool[1440];
                    bitArray.CopyTo(sabools, 0);
                    days.Add(sabools);

                    int key = int.Parse(s.YearKw);
                    weekPlans.Add(key, [.. days]);
                    ShiftPlans.Add(key, s.Plan);
                }
            }
        }
    }
}
