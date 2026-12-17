using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;

namespace AlphaFS.UnitTest
{
   /// <summary>Copy tests which wait for retries. A class of their own, so they run in parallel with <see cref="CopyTest"/>.</summary>
   [TestClass]
   public partial class CopyRetryTest
   {
      private static void AssertRetryWait(TimeSpan elapsed, int retry, int retryTimeoutSeconds)
      {
         var waitTime = TimeSpan.FromSeconds(retry * retryTimeoutSeconds);

         // The wait and the stopwatch use different clocks, so allow for the timer resolution.
         Assert.IsGreaterThanOrEqualTo(waitTime - TimeSpan.FromMilliseconds(100), elapsed, "The retries did not wait long enough.");

         // One wait more than requested must fail.
         Assert.IsLessThan(waitTime + TimeSpan.FromSeconds(retryTimeoutSeconds), elapsed, "The retries waited too long.");
      }
   }
}
