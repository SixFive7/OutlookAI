// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Work on another thread that is asked for again while it runs: one run goes at a time, and it does once more what was asked for
    /// meanwhile. Whether a run goes on or is over, and whether a new one has to be started, is decided under one lock. So no request
    /// falls between the two, whatever becomes of the window that made it.
    /// </summary>
    public sealed class OneRunAtATime
    {
        private readonly object _gate = new object();
        private bool _runs;
        private bool _asked;

        /// <summary>Whether a run goes.</summary>
        public bool Runs
        {
            get { lock (_gate) return _runs; }
        }

        /// <summary>Takes the turn. True when the caller has to start the run, false when one goes already.</summary>
        public bool Start()
        {
            lock (_gate)
            {
                bool start = !_runs;
                _runs = true;
                return start;
            }
        }

        /// <summary>Asks for the work. True when the caller has to start the run, false when the one that goes does it.</summary>
        public bool Ask()
        {
            lock (_gate)
            {
                _asked = true;
                return Start();
            }
        }

        /// <summary>
        /// The run asks this each time it has nothing left. True when the work was asked for since; false when it was not, and then the
        /// run is over and the next one who asks has to start another.
        /// </summary>
        public bool GoOn()
        {
            lock (_gate)
            {
                _runs = _asked;
                _asked = false;
                return _runs;
            }
        }
    }
}
