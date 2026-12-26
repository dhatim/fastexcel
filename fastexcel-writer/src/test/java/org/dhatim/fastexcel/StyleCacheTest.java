package org.dhatim.fastexcel;

import org.junit.jupiter.api.Test;

import java.util.ArrayList;
import java.util.HashSet;
import java.util.List;
import java.util.Set;
import java.util.concurrent.CyclicBarrier;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.Future;

import static org.assertj.core.api.Assertions.assertThat;

class StyleCacheTest {

    @Test
    void stylesAddedByDifferentThreadsGetDifferentIndexes() throws Exception {
        int numThreads = 4;
        int stylesPerThread = 2000;
        StyleCache cache = new StyleCache();
        CyclicBarrier start = new CyclicBarrier(numThreads);
        ExecutorService executor = Executors.newFixedThreadPool(numThreads);
        try {
            List<Future<List<Integer>>> futures = new ArrayList<>();
            for (int t = 0; t < numThreads; ++t) {
                String prefix = "format " + t + "-";
                futures.add(executor.submit(() -> {
                    List<Integer> indexes = new ArrayList<>();
                    start.await();
                    for (int i = 0; i < stylesPerThread; ++i) {
                        indexes.add(cache.mergeAndCacheStyle(0, prefix + i, Font.DEFAULT, Fill.NONE, Border.NONE, null, null));
                    }
                    return indexes;
                }));
            }
            Set<Integer> distinctIndexes = new HashSet<>();
            for (Future<List<Integer>> future : futures) {
                distinctIndexes.addAll(future.get());
            }
            assertThat(distinctIndexes.size()).isEqualTo(numThreads * stylesPerThread);
        } finally {
            executor.shutdownNow();
        }
    }

    @Test
    void fontIndexStaysInRangeWhenDefaultFontWasAlreadyCached() {
        Font arial = Font.build(null, null, null, "Arial", null, null, null);
        Font courier = Font.build(null, null, null, "Courier New", null, null, null);
        StyleCache cache = new StyleCache();
        cache.cacheFont(arial);
        cache.replaceDefaultFont(arial);
        // Only Arial and Courier New are left in the font list
        assertThat(cache.cacheFont(courier)).isLessThan(2);
    }
}
